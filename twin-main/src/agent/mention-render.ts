// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Outbound @-mention rendering.
//
// The LLM addresses someone using the SAME structure it sees inbound:
//   - `@[Name](aadOid)`        — the canonical form (a markdown-link-ish handle);
//                                 `aadOid` is the real AAD object id we surfaced
//                                 inbound and stored in conversation_members.
//   - `<at>Name:aadOid</at>`   — accepted symmetric alternative (mirrors the
//                                 Teams `<at>` markup), id optional.
//   - `<at>Name</at>`          — accepted; resolved by display name.
//   - `<at>Name:aadOid>`       — accepted malformed close, with a GUID/MRI only.
//   - `@Name:aadOid`           — accepted; the wrapper-less form the model tends
//                                 to emit after reading `<at>Name:id</at>` inbound.
//                                 Treated exactly like the `<at>Name:id</at>` form.
//   - `@Name` (bare)           — accepted as a best-effort compatibility net
//                                 (Phase 2): resolved ONLY by an UNAMBIGUOUS exact
//                                 match against cached names. Never
//                                 fuzzy/partial; a duplicate display name or an
//                                 unknown name stays plain text.
//
// Explicit handles resolve only that identity, never a different same-name
// person. Conversation records take precedence over the optional instance-wide
// cache. Plain activities prefer the conversation MRI; the global fallback uses
// a validated AAD object id, supported by both activities and Adaptive Cards.
//
// Unresolvable handles (typo / someone Twin has never observed) are rendered as
// plain `@Name` text — no mention entity — so a bad id never breaks the send.
//
// Every resolved mention is emitted as a BARE `<at>Name</at>` token — humans and
// bots alike. Wrapping it in HTML (`<span>`/`<u>`/`<strong>`) made Teams drop the
// mention's display name from the rendered message while a sibling human mention
// kept rendering, so a bot mention silently lost its name (issue #484). Decorating
// a mention is never worth corrupting it: Teams already styles mentions natively.

import { createHash } from 'node:crypto';
import type { ConversationMembersRepo } from '../repo/conversation-members.js';
import { AAD_OBJECT_ID_PATTERN, type GlobalUsersRepo } from '../repo/global-users.js';
import { Lexer, type Token, type Tokens } from 'marked';
import { normalizeSuggestedReplies } from './response-envelope.js';
import type { SuggestedActionsMode } from '../config.js';

export const SUGGESTED_ACTIONS_FOLLOWUP_TEXT = '---';

export function replySuggestedActions(
  kind: string | undefined,
  mode: SuggestedActionsMode,
  bot: { botAppId: string; displayName: string } | undefined,
  suggestions?: readonly string[],
) {
  if (!bot || mode === 'off' || !['personal', 'groupChat', 'channel'].includes(kind ?? '')) return undefined;
  const result = buildBotMentionSuggestion(bot.botAppId, bot.displayName, mode === 'ai' ? suggestions : undefined, kind !== 'personal');
  return result.actions.length ? result : undefined;
}

export interface RenderedContent {
  text: string;
  entities: { type: 'mention'; text: string; mentioned: { id: string; name: string } }[];
  unresolved: string[]; // names/handles the LLM wrote that we couldn't resolve
  suppressedBots?: string[]; // bot MRIs downgraded because allowBotMentions === false
}

export interface RenderMentionsOptions {
  preferAadOid?: boolean;
  globalUsers?: GlobalUsersRepo;
  allowBotMentions?: boolean;
  allowedBotIds?: ReadonlySet<string>;
  allowedAadOids?: ReadonlySet<string>;
}

/** Compose a user-editable draft, not an imBack/submit action or an SDK answer. */
export function buildBotMentionSuggestion(botAppId: string, displayName: string, suggestions: readonly string[] = [], includeMention = true) {
  if (!AAD_OBJECT_ID_PATTERN.test(botAppId) || !displayName.trim()) {
    throw new Error('A bot app ID and display name are required for the mention compose button');
  }
  // Teams caches draft mentions by this ID across threads; a shared "0" can retarget an older button.
  // Keep the Graph Int32 type. This bot-scoped hash reduces collisions; it cannot guarantee uniqueness.
  const mentionId = createHash('sha256').update(botAppId.toLowerCase()).digest().readUInt32BE(0) % 2147483647 + 1;
  return {
    // The relay's Agents SDK requires `to`; empty means no per-user targeting.
    to: [],
    actions: [...normalizeSuggestedReplies(suggestions), ...(includeMention ? [''] : [])].map((text) => ({
      type: 'Action.Compose',
      title: text || `@ ${displayName}`,
      value: {
        type: 'Teams.chatMessage',
        data: {
          body: {
            contentType: 'html',
            content: `${includeMention ? `<at id="${mentionId}">${escapeXml(displayName)}</at> ` : ''}${escapeXml(text)}`,
          },
          ...(includeMention ? { mentions: [{
            id: mentionId,
            mentionText: displayName,
            mentioned: {
              // Teams' Action.Compose bot-mention sample uses the bot MRI here.
              user: { id: `28:${botAppId}`, displayName },
            },
          }] } : {}),
        },
      },
    })),
  };
}

// Match the accepted source forms, in one pass, in document order:
//   1) @[Name](handle)
//   2) <at>Name:handle</at>  /  <at>Name</at>
//   3) @Display Name:<handle>  — the model routinely drops the `<at>…</at>`
//      wrapper it saw inbound and writes the bare `@Name:id` form instead
//      (e.g. `@Ada Lovelace:0a1b2c3d-…`). This is the shape that shipped as
//      plain text in the wild and failed to notify.
//      Accept it and route it through the SAME resolve()+entity path so it still
//      notifies AND the raw id is stripped, instead of leaking as plain text.
//      Anchored on a real guid/mri handle right after the colon, so an ordinary
//      `@word` (or `@name:notanid`, or an email) is never touched. The display
//      name may contain spaces / unicode; it stops at the `:` before the handle.
//   4) bare @<aad-oid-guid> or @<mri>  — a safety net for when the model drops
//      the `[Name](...)` wrapper and just writes the raw id it saw in TWIN-CTX.
//      Without this, a bare id falls through untouched and Teams shows the raw
//      guid as plain text (the exact leak we're guarding against).
const GUID = '[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}(?![A-Za-z0-9_-])';
const MRI = '(?:29|28|8):[A-Za-z0-9:_=+/.\\-]+';
const MENTION_RE = new RegExp(
  `@\\[([^\\]]+)\\]\\(([^)]+)\\)` + // 1,2  @[Name](handle)
    `|<at>([^<>:]+)(?::([^<>]+))?<\\/at>` + // 3,4  <at>Name:handle</at> / <at>Name</at>
    `|@([^\\s:@<>\\[\\]()][^:\\n<>@]*?):(${GUID}|${MRI})` + // 5,6  @Display Name:<guid|mri>
    `|@(${GUID}|${MRI})` + // 7    bare @<id>
    `|<at>([^<>:\\r\\n]+):(${GUID}|${MRI})>`, // 8,9  missing </at>, replaced by >
  'g',
);

export function mentionDisplayText(text: string): string {
  const code = protectMarkdownCode(text);
  let result = '';
  let offset = 0;
  for (const match of code.text.matchAll(MENTION_RE)) {
    result += code.text.slice(offset, match.index)
      + (match[1] ?? match[3] ?? match[5] ?? match[8] ?? match[0]);
    offset = match.index + match[0].length;
  }
  return code.restore(result + code.text.slice(offset));
}

export function renderMentions(
  text: string,
  conversationId: string,
  members: ConversationMembersRepo,
  options: RenderMentionsOptions = {},
): RenderedContent {
  const protectedCode = protectMarkdownCode(text);
  const entities: RenderedContent['entities'] = [];
  const unresolved: string[] = [];
  const suppressedBots: string[] = [];
  let roster: ReturnType<ConversationMembersRepo['listForConversation']> | undefined;
  let scopedCandidates: RosterCandidate[] | undefined;
  let globalCandidates: RosterCandidate[] | undefined;
  const getRoster = () => roster ??= members.listForConversation(conversationId);
  const getScopedCandidates = () => scopedCandidates ??= nameCandidates(getRoster());
  const getGlobalCandidates = () => globalCandidates ??= nameCandidates(
    (options.globalUsers?.list() ?? []).map((user) => ({
      displayName: user.displayName ?? '',
      aadOid: user.userId,
    })),
  );
  const resolve = (name: string, handle: string): MentionTarget | null => {
    if (handle) {
      const isOid = AAD_OBJECT_ID_PATTERN.test(handle);
      const scoped = isOid
        ? getRoster().find((member) => member.aadOid?.toLowerCase() === handle.toLowerCase())
        : members.getByMri(conversationId, handle);
      if (scoped) return scoped;
      // Never reinterpret a failed explicit identity as a display-name request.
      const user = isOid ? options.globalUsers?.getByStableId(handle) : null;
      return user?.displayName && AAD_OBJECT_ID_PATTERN.test(user.userId)
        ? { displayName: user.displayName, aadOid: user.userId }
        : null;
    }
    const key = name.toLowerCase();
    const scoped = getScopedCandidates().find((candidate) => candidate.name.toLowerCase() === key);
    const candidate = scoped ?? getGlobalCandidates().find((entry) => entry.name.toLowerCase() === key);
    return candidate && !candidate.ambiguous ? candidate.member : null;
  };

  let result = '';
  let lastEnd = 0;
  for (const m of protectedCode.text.matchAll(MENTION_RE)) {
    const name = (m[1] ?? m[3] ?? m[5] ?? m[8] ?? '').trim();
    const handle = (m[2] ?? m[4] ?? m[6] ?? m[7] ?? m[9] ?? '').trim();
    const start = m.index!;
    result += protectedCode.text.slice(lastEnd, start);
    lastEnd = start + m[0].length;

    const member = resolve(name, handle);
    const id = member && mentionId(member, options);
    if (!member || !id || !mentionAllowed(member, options)) {
      // Couldn't map to a known member. With a name, render it as plain text so
      // the reply still reads naturally (it just won't notify anyone). With ONLY
      // a bare id (model dropped the name) we have nothing readable to show, so
      // drop the token entirely rather than leak a raw guid/mri to the user.
      if (name) result += protectedCode.protect(`@${name}`);
      if (!member || !id) {
        unresolved.push(handle || name);
      } else if (options.allowBotMentions === false && member.mri?.toLowerCase().startsWith('28:')) {
        suppressedBots.push(member.mri);
      }
      continue;
    }
    const markup = `<at>${escapeXml(member.displayName)}</at>`;
    result += markup;
    entities.push({
      type: 'mention',
      text: markup,
      mentioned: { id, name: member.displayName },
    });
  }
  result += protectedCode.text.slice(lastEnd);
  // Phase 2 (additive): resolve bare `@Display Name` mentions — no `<at>` wrapper,
  // no id — that Phase 1's MENTION_RE never matched. It ONLY turns a leftover
  // plain `@Name` into a real mention on an UNAMBIGUOUS exact roster match; it
  // never touches text already inside an `<at>…</at>` span, so no Phase-1 mention
  // is disturbed. Net effect can only upgrade a previously-plain `@Name` into a
  // correct notify — never flip an already-correct mention.
  const withBareNames = resolveBareRosterNames(result, getScopedCandidates, getGlobalCandidates, entities, options);
  return {
    text: protectedCode.restore(withBareNames),
    entities,
    unresolved,
    ...(suppressedBots.length > 0 ? { suppressedBots } : {}),
  };
}

/**
 * Hide fenced and inline Markdown code from mention resolution, then restore it
 * byte-for-byte. An `@Name` shown as an example is literal code, not a request
 * to notify that conversation member; emitting an entity for it makes Teams
 * reject the entire activity because the rendered code contains no mention.
 */
function protectMarkdownCode(text: string): {
  text: string;
  protect(value: string): string;
  restore(value: string): string;
} {
  const blocks: string[] = [];
  const token = (value: string): string => {
    const index = blocks.push(value) - 1;
    return `\uE100CODE${index}\uE101`;
  };
  const protectInlineCode = (value: string): string => {
    const codeSpans: string[] = [];
    const collect = (tokens: Token[]): void => {
      for (const markdownToken of tokens) {
        if (markdownToken.type === 'codespan') {
          codeSpans.push(markdownToken.raw);
          continue;
        }
        const nested = (markdownToken as Tokens.Generic).tokens;
        if (Array.isArray(nested)) collect(nested);
      }
    };
    collect(Lexer.lexInline(value));
    let result = '';
    let lastEnd = 0;
    for (const raw of codeSpans) {
      const start = value.indexOf(raw, lastEnd);
      if (start < 0) continue;
      const end = start + raw.length;
      result += value.slice(lastEnd, start) + token(raw);
      lastEnd = end;
    }
    return result + value.slice(lastEnd);
  };

  let protectedText = '';
  let prose = '';
  let fenced = '';
  let openFence: { marker: '`' | '~'; length: number } | null = null;
  for (const line of text.match(/[^\n]*(?:\n|$)/g) ?? []) {
    if (!line) continue;
    if (openFence) {
      fenced += line;
      const closing = line.match(/^ {0,3}(`+|~+)[ \t]*(?:\r?\n|$)/);
      if (
        closing &&
        closing[1]![0] === openFence.marker &&
        closing[1]!.length >= openFence.length
      ) {
        protectedText += token(fenced);
        fenced = '';
        openFence = null;
      }
      continue;
    }
    const opening = line.match(/^ {0,3}(`{3,}|~{3,})/);
    if (opening) {
      openFence = {
        marker: opening[1]![0] as '`' | '~',
        length: opening[1]!.length,
      };
      protectedText += protectInlineCode(prose);
      prose = '';
      fenced = line;
      continue;
    }
    prose += line;
  }
  if (fenced) protectedText += token(fenced);
  else protectedText += protectInlineCode(prose);
  return {
    text: protectedText,
    protect: token,
    restore(value: string): string {
      return value.replace(/\uE100CODE(\d+)\uE101/g, (_, rawIndex: string) => {
        return blocks[Number(rawIndex)] ?? '';
      });
    },
  };
}

interface MentionTarget {
  displayName: string;
  mri?: string;
  aadOid?: string | null;
}

function mentionId(
  member: MentionTarget,
  options: RenderMentionsOptions,
): string | undefined {
  const aadOid = member.aadOid && AAD_OBJECT_ID_PATTERN.test(member.aadOid) ? member.aadOid : undefined;
  return options.preferAadOid ? aadOid ?? member.mri : member.mri ?? aadOid;
}

function mentionAllowed(member: MentionTarget, options: RenderMentionsOptions): boolean {
  if (member.mri?.toLowerCase().startsWith('28:')) {
    if (options.allowBotMentions === false) return false;
    if (options.allowedBotIds) return options.allowedBotIds.has(member.mri.slice(3).toLowerCase());
  }
  if (!options.allowedAadOids) return true;
  const aadOid = member.aadOid?.toLowerCase();
  return !!aadOid && [...options.allowedAadOids].some(id => id.toLowerCase() === aadOid);
}

// ── Phase 2: bare `@Display Name` → roster longest-match ──────────────────────
//
// Additive resolver for the wrapper-less, id-less `@Name` form. Matches the
// conversation roster first, then the optional global cache on a miss, against
// KNOWN display names with a LONGEST-match strategy and a clean right boundary —
// never a greedy regex for the name. Ambiguous names (the collision gate) and
// unknown names stay plain text. Runs on the Phase-1 output, skipping our own
// `<at>…</at>` markup so existing mentions/entities are never re-processed.

/** A clean right boundary after a matched name: end-of-string or a
 *  non-alphanumeric char. Stops `@Ada` from matching roster "Ada" in `@Adam`. */
function isNameBoundary(ch: string | undefined): boolean {
  return ch === undefined || !/[\p{L}\p{N}]/u.test(ch);
}

interface RosterCandidate {
  name: string;
  ambiguous: boolean;
  member: MentionTarget;
}

function nameCandidates(roster: MentionTarget[]): RosterCandidate[] {
  // Distinct display names, each tagged ambiguous when >1 person shares it.
  const byName = new Map<string, { name: string; ids: Set<string>; member: MentionTarget }>();
  for (const m of roster) {
    const name = (m.displayName ?? '').trim();
    if (!name) continue;
    const key = name.toLowerCase();
    const id = m.mri ?? m.aadOid?.toLowerCase() ?? '';
    const e = byName.get(key);
    if (e) e.ids.add(id);
    else byName.set(key, { name, ids: new Set([id]), member: m });
  }
  // Longest names first so `@Ada Lovelace` beats a roster "Ada".
  return [...byName.values()]
    .map((v) => ({ name: v.name, ambiguous: v.ids.size > 1, member: v.member }))
    .sort((a, b) => b.name.length - a.name.length);
}

function splitAtTags(text: string): string[] {
  const parts: string[] = [];
  let cursor = 0;
  while (cursor < text.length) {
    const open = text.indexOf('<at>', cursor);
    if (open < 0) {
      parts.push(text.slice(cursor));
      break;
    }
    const close = text.indexOf('</at>', open + 4);
    if (close < 0) {
      parts.push(text.slice(cursor));
      break;
    }
    if (open > cursor) parts.push(text.slice(cursor, open));
    parts.push(text.slice(open, close + 5));
    cursor = close + 5;
  }
  return parts;
}

function resolveBareRosterNames(
  text: string,
  getScopedCandidates: () => RosterCandidate[],
  getGlobalCandidates: () => RosterCandidate[],
  entities: RenderedContent['entities'],
  options: RenderMentionsOptions,
): string {
  if (typeof text !== 'string' || !text.includes('@')) return typeof text === 'string' ? text : '';

  // Split on OUR `<at>…</at>` markup so Phase-1 mentions are copied verbatim and
  // never re-scanned.
  const parts = splitAtTags(text);
  for (let p = 0; p < parts.length; p++) {
    const seg = parts[p]!;
    if (seg.startsWith('<at>') && seg.endsWith('</at>')) continue;
    parts[p] = scanBareNames(seg, getScopedCandidates(), getGlobalCandidates, entities, options);
  }
  return parts.join('');
}

function scanBareNames(
  seg: string,
  candidates: RosterCandidate[],
  getGlobalCandidates: () => RosterCandidate[],
  entities: RenderedContent['entities'],
  options: RenderMentionsOptions,
): string {
  if (typeof seg !== 'string') return '';
  let out = '';
  let i = 0;
  while (i < seg.length) {
    const ch = seg[i]!;
    if (ch !== '@') {
      out += ch;
      i++;
      continue;
    }
    // Left boundary: an `@` glued to a preceding letter/number is an email or
    // handle (`foo@bar`), not a mention — leave it untouched.
    const prev = i > 0 ? seg[i - 1] : undefined;
    if (prev !== undefined && /[\p{L}\p{N}]/u.test(prev)) {
      out += ch;
      i++;
      continue;
    }
    const after = seg.slice(i + 1);
    const matches = (c: RosterCandidate) =>
      after.slice(0, c.name.length).toLowerCase() === c.name.toLowerCase() &&
      isNameBoundary(after[c.name.length]);
    // A scoped collision is a match, not a miss: it must block global fallback.
    const hit = candidates.find(matches) ?? getGlobalCandidates().find(matches);
    const id = hit && !hit.ambiguous && mentionId(hit.member, options);
    const allowed = hit && !hit.ambiguous && mentionAllowed(hit.member, options);
    // A malformed explicit :handle must not become a name-only notification.
    const hasHandle = hit && /^:\S/.test(after.slice(hit.name.length));
    if (!hit || !id || !allowed || hasHandle) {
      out += ch;
      i++;
      continue;
    }
    const markup = `<at>${escapeXml(hit.member.displayName)}</at>`;
    out += markup;
    entities.push({
      type: 'mention',
      text: markup,
      mentioned: { id, name: hit.member.displayName },
    });
    i += 1 + hit.name.length; // advance past `@` + the whole matched name
  }
  return out;
}

function escapeXml(s: string): string {
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;');
}
