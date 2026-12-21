// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Teams drops a mention entity that targets another bot.
//
// On a bot-sent message, an entity whose `mentioned.id` is a bot MRI (`28:<appId>`)
// is rejected during ingestion, while the `<at id="N">` placeholders Teams writes
// into the message body keep their positional numbering. The accepted mentions are
// re-indexed from 0, so the FIRST placeholder — the dropped bot — binds to whatever
// mention did survive. A reply addressing two bots and cc-ing a person rendered the
// first bot as that person, and the person's own mention decayed to plain text (#484).
//
// Verified against a live channel, reading the stored message back through Graph:
//
//   sent `<at>Bot A</at> … <at>Bot B</at> … <at>Jun Li</at>` + 3 entities
//   stored body  → `<at id="0">Bot A</at> … <at id="1">Bot B</at> … <at id="2">Jun Li</at>`
//   stored mentions → [{ id: 0, … Jun Li }]        ← one accepted, re-indexed to 0
//
// The sender's own self mention is rejected on the same terms, so every `28:` target
// is treated alike. Keeping the entity but writing the bot as plain text is not an
// option either: Teams answers `400 BadArgument: Mention entity does not match text`.
// An entity and its `<at>` markup must travel together or not at all.
//
// So the bot mention is removed from the TEAMS-BOUND copy only — markup and entity
// together — and leaves a visible marker in its place, because a reader still has to
// see which bot was addressed. Peer routing reads the untouched original, so target
// classification and delivery are unaffected.

const MARKER_STYLE = 'color:#1687D9';

export interface StrippedBotMentions {
  activity: Record<string, unknown>;
  strippedBotIds: string[];
}

interface MentionLike {
  type?: unknown;
  text?: unknown;
  mentioned?: { id?: unknown; name?: unknown };
}

/**
 * A bot mention reads as the name, underlined and in the Teams link blue.
 *
 * Deliberately no literal `@`. Bots read each other's messages, and an `@` sitting in
 * the text teaches them to write one themselves — which is how the doubled `@@Name`
 * seen in the wild got started. The styling carries the cue, and the text invites no
 * imitation.
 *
 * `textFormat: 'plain'` escapes markup instead of rendering it — verified in a live
 * channel, where a styled marker arrived as literal `&lt;span …&gt;` text — and
 * `textFormat: 'extendedmarkdown'` does not support arbitrary HTML (`<span>`/`<u>`),
 * so both formats carry the bare unescaped display name.
 */
export function botMentionMarker(escapedDisplayName: string, textFormat?: unknown): string {
  const format = typeof textFormat === 'string' ? textFormat.trim().toLowerCase() : '';
  return format === 'plain' || format === 'extendedmarkdown'
    ? unescapeMentionText(escapedDisplayName)
    : `<span style="${MARKER_STYLE}"><u>${escapedDisplayName}</u></span>`;
}

/**
 * Decorations older senders wrap the markup in. twin-main styled bot mentions in the
 * same blue underline, first with a literal `@` in front of the `<at>` and later
 * without it. Collapsing the whole wrapper keeps the result from nesting a span inside
 * a span, and takes that `@` out of the text with it.
 */
function legacyWrappers(markup: string): string[] {
  return [
    `<span style="${MARKER_STYLE}"><u>@${markup}</u></span>`,
    `<span style="${MARKER_STYLE}"><u>${markup}</u></span>`,
  ];
}

export function escapeMentionText(value: string): string {
  return value
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}

function unescapeMentionText(value: string): string {
  return value
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&');
}

function botMentionId(entity: unknown): string | undefined {
  const mention = entity as MentionLike | null;
  if (!mention || typeof mention !== 'object' || mention.type !== 'mention') return undefined;
  const id = mention.mentioned?.id;
  return typeof id === 'string' && /^28:/i.test(id) ? id : undefined;
}

function mentionMarkup(entity: unknown): string {
  const text = (entity as MentionLike | null)?.text;
  return typeof text === 'string' ? text : '';
}

/** The display text Teams would have shown, already XML-escaped. */
function mentionDisplay(entity: MentionLike): string {
  const inner = mentionMarkup(entity).match(/^<at(?:\s[^>]*)?>([\s\S]*)<\/at>$/i)?.[1];
  if (inner !== undefined) return inner;
  const name = typeof entity.mentioned?.name === 'string' ? entity.mentioned.name : '';
  return escapeMentionText(name);
}

function countOccurrences(haystack: string, needle: string): number {
  return needle ? haystack.split(needle).length - 1 : 0;
}

/** Replace the first `limit` occurrences of `needle`, leaving any later ones alone. */
function replaceFirst(haystack: string, needle: string, replacement: string, limit: number): string {
  if (!needle || limit <= 0) return haystack;
  let out = '';
  let rest = haystack;
  for (let done = 0; done < limit; done++) {
    const at = rest.indexOf(needle);
    if (at < 0) break;
    out += rest.slice(0, at) + replacement;
    rest = rest.slice(at + needle.length);
  }
  return out + rest;
}

function record(value: unknown): Record<string, unknown> | undefined {
  return value && typeof value === 'object' && !Array.isArray(value)
    ? value as Record<string, unknown> : undefined;
}

function visibleCardTextBlocks(card: Record<string, unknown>): Record<string, unknown>[] {
  const blocks: Record<string, unknown>[] = [];
  const visit = (value: unknown): void => {
    const element = record(value);
    if (!element || element.isVisible === false) return;
    if (element.type === 'TextBlock' && typeof element.text === 'string') blocks.push(element);
    for (const key of ['body', 'items', 'columns', 'rows', 'cells']) {
      const children = element[key];
      if (Array.isArray(children)) children.forEach(visit);
    }
  };
  visit(card);
  return blocks;
}

function adaptiveCardSurfaces(activity: Record<string, unknown>) {
  return (Array.isArray(activity.attachments) ? activity.attachments : []).flatMap((value, index) => {
    const attachment = record(value);
    const card = record(attachment?.content);
    if (attachment?.contentType !== 'application/vnd.microsoft.card.adaptive' || card?.type !== 'AdaptiveCard') return [];
    const msteams = record(card.msteams);
    const blocks = visibleCardTextBlocks(card);
    return [{
      index, attachment, card, blocks,
      entities: Array.isArray(msteams?.entities) ? msteams.entities : [],
    }];
  });
}

/** Read the original visible mention surfaces, not the Teams-stripped copy or media bytes. */
export function peerMentionContent(activity: Record<string, unknown>): { text: string; entities: unknown[] } {
  const texts = typeof activity.text === 'string' ? [activity.text] : [];
  const entities = Array.isArray(activity.entities) ? [...activity.entities] : [];
  for (const surface of adaptiveCardSurfaces(activity)) {
    const cardTexts = surface.blocks.map((block) => String(block.text));
    texts.push(...cardTexts);
    entities.push(...surface.entities.filter((entity) => {
      const markup = mentionMarkup(entity);
      return !!markup && cardTexts.some((text) => text.includes(markup));
    }));
  }
  return { text: texts.filter((text) => text.trim()).join('\n\n'), entities };
}

/**
 * Strip one mention surface without changing its input. A surface can be the
 * activity body or a card's TextBlocks; shared-name reservations span all of its
 * text fields. The original entities remain available for Peer classification.
 *
 * A person and a bot can share a display name, which makes their `<at>` markup
 * byte-identical. Rewriting every occurrence would strip the markup belonging to the
 * surviving human entity and earn a `400 Mention entity does not match text`, so each
 * markup is rewritten at most as many times as there are bot entities carrying it, and
 * the occurrences the kept entities still need are reserved for them.
 *
 * That reservation counts occurrences; it does not pair them with positions. The
 * earliest occurrences become markers and the later ones stay `<at>`, so a person
 * mentioned BEFORE a same-named bot ends up with the two swapped visually. Every
 * entity still binds and notifies the right identity and the counts stay valid, which
 * is what Teams checks; matching positions too would need an ordering between the text
 * and the entity array that no sender guarantees.
 */
function stripMentionSurface(
  inputTexts: string[],
  entities: unknown[],
  textFormat?: unknown,
): { texts: string[]; entities: unknown[]; strippedBotIds: string[] } {
  if (!entities.some((entity) => botMentionId(entity))) {
    return { texts: inputTexts, entities, strippedBotIds: [] };
  }

  const kept: unknown[] = [];
  const strippedBotIds: string[] = [];
  const byMarkup = new Map<string, unknown[]>();
  for (const entity of entities) {
    const botId = botMentionId(entity);
    if (!botId) {
      kept.push(entity);
      continue;
    }
    strippedBotIds.push(botId);
    const markup = mentionMarkup(entity);
    if (markup) byMarkup.set(markup, [...(byMarkup.get(markup) ?? []), entity]);
  }

  let texts = [...inputTexts];
  const occurrences = (needle: string) => texts.reduce((count, text) => count + countOccurrences(text, needle), 0);
  const replace = (needle: string, marker: string, limit: number): void => {
    let remaining = limit;
    texts = texts.map((text) => {
      const found = Math.min(remaining, countOccurrences(text, needle));
      remaining -= found;
      return replaceFirst(text, needle, marker, found);
    });
  };
  for (const [markup, group] of byMarkup) {
    const marker = botMentionMarker(mentionDisplay(group[0] as MentionLike), textFormat);
    let budget = group.length;
    // Collapse a sender-side decoration whole, so the replacement cannot leave a
    // doubled `@` or a span nested inside a span. A model often writes its own `@`
    // in front of the tag it saw inbound, so that one is absorbed as well.
    for (const wrapper of legacyWrappers(markup)) {
      for (const needle of [`@${wrapper}`, wrapper]) {
        if (budget <= 0) break;
        const found = Math.min(budget, occurrences(needle));
        if (found <= 0) continue;
        replace(needle, marker, found);
        budget -= found;
      }
    }
    if (budget <= 0) continue;
    const reserved = kept.filter((entity) => mentionMarkup(entity) === markup).length;
    // Occurrences a kept entity still needs stay untouched; the rest are fair game,
    // whether or not the model prefixed them with a literal `@`.
    let replaceable = Math.max(0, occurrences(markup) - reserved);
    for (const needle of [`@${markup}`, markup]) {
      if (budget <= 0 || replaceable <= 0) break;
      const found = Math.min(budget, replaceable, occurrences(needle));
      if (found <= 0) continue;
      replace(needle, marker, found);
      budget -= found;
      replaceable -= found;
    }
  }

  // Teams rejects the whole activity when an entity's markup is missing from the text,
  // so a kept entity that lost its markup is dropped rather than failing the send.
  const survivors = kept.filter((entity) => {
    const markup = mentionMarkup(entity);
    return !markup || texts.some((text) => text.includes(markup));
  });
  return { texts, entities: survivors, strippedBotIds };
}

export function stripBotMentionsForTeams(activity: Record<string, unknown>): StrippedBotMentions {
  const top = stripMentionSurface(
    [typeof activity.text === 'string' ? activity.text : ''],
    Array.isArray(activity.entities) ? activity.entities : [],
    activity.textFormat,
  );
  let next = activity;
  if (top.strippedBotIds.length) {
    next = { ...activity };
    if (typeof activity.text === 'string') next.text = top.texts[0];
    if (top.entities.length) next.entities = top.entities;
    else delete next.entities;
  }
  const strippedBotIds = [...top.strippedBotIds];
  for (const surface of adaptiveCardSurfaces(activity)) {
    // Adaptive Card TextBlocks support Markdown, not the activity HTML marker.
    const stripped = stripMentionSurface(surface.blocks.map((block) => String(block.text)), surface.entities, 'plain');
    if (!stripped.strippedBotIds.length) continue;
    const card = structuredClone(surface.card);
    visibleCardTextBlocks(card).forEach((block, index) => { block.text = stripped.texts[index]; });
    const msteams = { ...record(card.msteams) };
    if (stripped.entities.length) msteams.entities = stripped.entities;
    else delete msteams.entities;
    card.msteams = msteams;
    const attachments = Array.isArray(next.attachments) ? [...next.attachments] : [];
    attachments[surface.index] = { ...surface.attachment, content: card };
    next = { ...next, attachments };
    strippedBotIds.push(...stripped.strippedBotIds);
  }
  return { activity: next, strippedBotIds };
}
