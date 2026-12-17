// Response-format v8 — dual XML/JSON envelope parser + dispatcher.
//
// Preferred escaping-free syntax:
//   <reply>markdown verbatim</reply>
//   <reply ref="...">markdown verbatim</reply>
//   <edit ref="...">replacement markdown</edit>
//   <edit ref="..." mode="patch"><find>old</find><replace>new</replace></edit>
//   <silent/>
// Legacy JSON remains fully supported for back-compat and structured ops.
// Recognized ops:
//   - send     { content, ref? }
//   - edit     { ref, mode:'full', content } | { ref, mode:'patch', find, replace }
//   - silent   { }
//
// `content` is one of:
//   - a string (markdown — may embed native `![alt](path-or-url)` images, which
//     the delivery layer splits into separate Teams messages; see
//     markdown-images.ts),
//   - a card object   { card: AdaptiveCard, fallbackText: string }.
//
// Backward compat: if assistant.message text contains no valid XML or JSON
// envelope, it is treated as `{ type:'send', content:<prose> }`.
//
// Multiple envelopes in one message: the model is not always well-behaved —
// it sometimes emits several XML/JSON envelopes in a single assistant.message
// instead of splitting them across separate flushes: back-to-back (e.g. a
// `send` for text immediately followed by a `send` for an image), or
// separated by a block of monologue / process prose. Rather than
// parsing (and delivering) only the first object and silently dropping the
// rest, `parseAssistantMessages` extracts every top-level XML/JSON envelope
// in source order, so every delivery
// surface (orchestrator, test chats) can dispatch each one.
//
// Monologue filter (global toggle, config.ts `monologueFilter`,
// DEFAULT ON): the LLM's raw output sometimes carries monologue /
// process narration as plain prose that never resolves into a validated
// envelope at all (as opposed to prose merely SURROUNDING a valid envelope,
// which is always dropped — independent of
// this toggle). When the filter is on, that pure-prose case
// (`parseMode === 'prose-fallback'`) is filtered out instead of delivered
// verbatim; explicit `{enabled:false}` restores the legacy prose-fallback
// delivery for compatibility/debugging. See `isFilteredByMonologueFilter`
// below — the single shared decision point for every delivery surface.
//
// ---------------------------------------------------------------------------
// Why there's no `reaction` op in THIS (LLM) envelope
// ---------------------------------------------------------------------------
// Outbound bot→user emoji reactions in Teams ARE possible for our app-only
// bot — but deliberately NOT as an LLM envelope op. They're handled as pure
// code in the inbound path (the "reaction-ack" feature), never by the model.
//
// What does NOT work (two dead ends, still true — don't retry these):
//   1. Bot Framework `ctx.sendActivity` does NOT accept outbound
//      `messageReaction` activities. Teams returns
//      `400 BadArgument: Unknown activity type` — explicitly unsupported.
//   2. Microsoft Graph's `chatMessage: addReaction` supports Delegated
//      (user) permissions only, NOT Application (app-only) — so an app-only
//      bot can't call it without impersonating a user. Wrong UX + wrong auth.
//
// What DOES work (live-verified, HTTP 200): the Bot Connector v3 REST
// reactions endpoint, called with the bot's app-only token (scope
// api.botframework.com):
//     PUT    {serviceUrl}/v3/conversations/{convId}/activities/{activityId}/reactions/{type}
//     DELETE {serviceUrl}/v3/conversations/{convId}/activities/{activityId}/reactions/{type}
// Only the RELAY holds the bot identity (its UAMI mints that token), so the
// PUT physically runs on the relay via a THIN generic `reactActivity` op
// (twin-main/src/relay/client.ts → twin-relay outbound.ts handleReaction),
// mirroring the existing send/update/delete ops. All the POLICY (mode switch,
// emoji catalog, chat-vs-channel gating, skip rules, rate-limit) lives in
// twin-main: see `twin-main/src/agent/reaction-ack.ts` (feature core) wired
// into `server.ts handleActivity`, which fires BEFORE and independent of the
// agent turn. Config: the `reactionAck` global default (mode + emoji) — flip it
// on the console Status page or via `PUT /api/twin/reaction-ack/config`;
// persisted to local-overrides.json + applied live (see config.ts / web/server.ts).
//
// Because reaction-ack is pure code that runs ahead of the model, the LLM
// never emits or reasons about reactions — hence no `reaction` op here. The
// model still uses a normal `send` for any *worded* acknowledgement.
//
// Inbound user reactions (Teams → bot) are separately detected and persisted
// (see twin-main/src/server.ts handleMessageReaction + the bot_messages
// reactions_json column). That path is unrelated and continues to work.

import { z } from 'zod';

const CardContentSchema = z.object({
  card: z.record(z.string(), z.unknown()),
  fallbackText: z.string().min(1),
});

// Image content: the LLM embeds images inline in markdown string content as
// native `![alt](path-or-https-url)`. The delivery layer (markdown-images.ts)
// splits such a message at each image into separate Teams messages, because a
// Teams activity carrying BOTH text and attachments loses its messageId. There
// is therefore no standalone image envelope — images ride inside string content.
const ContentSchema = z.union([z.string(), CardContentSchema]);

/** Invalid optional metadata must never discard an otherwise valid reply. */
export function normalizeSuggestedReplies(value: unknown): string[] {
  if (!Array.isArray(value)) return [];
  const result: string[] = [];
  for (const item of value) {
    if (typeof item !== 'string') continue;
    const text = item.trim().replace(/\s+/g, ' ');
    if (!text || text.length > 200 || result.includes(text)) continue;
    result.push(text);
    if (result.length === 2) break;
  }
  return result;
}

const SendOpSchema = z.object({
  type: z.literal('send'),
  content: ContentSchema,
  ref: z.string().min(1).optional(),
  suggestions: z.unknown().transform(normalizeSuggestedReplies).optional(),
});

const EditFullSchema = z.object({
  type: z.literal('edit'),
  ref: z.string().min(1),
  mode: z.literal('full'),
  content: ContentSchema,
});

const EditPatchSchema = z.object({
  type: z.literal('edit'),
  ref: z.string().min(1),
  mode: z.literal('patch'),
  find: z.string().min(1),
  replace: z.string(),
});

const EditOpSchema = z.union([EditFullSchema, EditPatchSchema]);

const SilentSchema = z.object({
  type: z.literal('silent'),
});

// Discriminated union on `type` for the top-level envelope. `edit` has its
// own inner mode union, so we use plain z.union for the top level instead
// of z.discriminatedUnion (which can't accept two members with the same
// discriminator value).
export const EnvelopeSchema = z.union([
  SendOpSchema,
  EditOpSchema,
  SilentSchema,
]);

export type Envelope = z.infer<typeof EnvelopeSchema>;
export type SendOp = z.infer<typeof SendOpSchema>;
export type EditFullOp = z.infer<typeof EditFullSchema>;
export type EditPatchOp = z.infer<typeof EditPatchSchema>;
export type Content = z.infer<typeof ContentSchema>;
export type CardContent = z.infer<typeof CardContentSchema>;

export interface ParseResult {
  envelope: Envelope;
  /** Optional Main bookkeeping metadata, never reply content or publication authority. */
  captureWiki?: true;
  /** How we arrived at this envelope — useful for events log + debugging. */
  parseMode: 'envelope' | 'prose-fallback' | 'repaired';
}

/**
 * Parse the LLM's assistant.message text into an Envelope.
 *
 * Strategy:
 *   1. Try exact JSON.
 *   2. Parse XML + JSON envelope tokens in source order.
 *   3. Otherwise use plain `send` prose fallback.
 *
 * This is forgiving: a model that emits prose still gets its message posted.
 * Operators see `parseMode` in the events log so they can spot drift.
 *
 * NOTE: this only ever returns the FIRST envelope it finds in `raw`. The
 * model normally emits one envelope per assistant.message,
 * but it isn't always well-behaved — see `parseAssistantMessages` below for
 * the multi-envelope-aware entry point used by the delivery surfaces
 * (orchestrator + test chats). Kept for callers that only ever expect one
 * envelope (existing tests, simple previews).
 */
export function parseAssistantMessage(raw: string): ParseResult {
  return parseAssistantMessages(raw)[0]!;
}

/**
 * Parse the LLM's assistant.message text into ONE OR MORE envelopes, in the
 * order they appear.
 *
 * The model is instructed to emit exactly one envelope per assistant.message,
 * but in practice it sometimes emits several XML/JSON envelopes in one block:
 * back-to-back with no separator (e.g. a `send` for text followed by another
 * separate assistant.message flushes), OR separated by a large block of
 * monologue / process prose (confirmed in production: an early
 * no-op envelope, then hundreds of characters of planning/checklist
 * narration, then the real reply envelope at the end of the SAME message).
 * The original single-envelope parser silently discarded every object after
 * the first — this is the fix: it scans the WHOLE text for top-level JSON
 * XML/JSON candidates, validates them independently, and keeps every
 * non-overlapping envelope in source order.
 *
 * Strategy:
 *   1. Fast path: the whole text is exactly one valid JSON envelope.
 *   2. General path: extract XML tags and top-level JSON objects, preserve
 *      source order, and suppress nested overlaps (e.g. JSON shown inside a
 *      `<reply>` remains literal reply content).
 *   3. If NO candidate validates, fall back to a single prose `send` envelope
 *      carrying the entire trimmed text (parseMode: 'prose-fallback').
 *
 * Always returns at least one ParseResult.
 */
export function parseAssistantMessages(raw: string, xmlEditing = true): ParseResult[] {
  const trimmed = raw.trim();
  if (!trimmed) {
    return [{ envelope: { type: 'silent' }, parseMode: 'envelope' }];
  }

  // Fast path: the whole text is exactly one valid envelope.
  const direct = tryParse(trimmed);
  if (direct) return [{ envelope: direct, parseMode: 'envelope' }];

  // General path: collect escaping-free XML + legacy JSON envelopes in source
  // order. Overlap filtering means JSON shown literally inside <reply> content
  // stays content, while a <reply> string inside an outer JSON object stays JSON
  // content. This also makes mixed-protocol rollout blocks lossless.
  const tokens: ParsedEnvelopeToken[] = extractXmlEnvelopeTokens(trimmed, xmlEditing);
  for (const candidate of extractJsonObjectTokens(trimmed)) {
    const envelope = tryParse(candidate.text);
    if (envelope) {
      tokens.push({
        start: candidate.start,
        end: candidate.end,
        result: { envelope, parseMode: 'repaired' },
      });
    }
  }
  tokens.sort((a, b) => a.start - b.start || b.end - a.end);
  const parsed: ParseResult[] = [];
  const orphans: ParsedEnvelopeToken[] = [];
  let coveredUntil = -1;
  for (const token of tokens) {
    if (token.start < coveredUntil) continue;
    if (token.result) parsed.push(token.result);
    else orphans.push(token);
    coveredUntil = token.end;
  }
  if (parsed.length > 0) return parsed;
  if (orphans.length > 0) {
    const trailing = trailingOrphanSuffix(trimmed, orphans);
    if (trailing.length > 0) {
      const content = trimmed.slice(0, trailing[0]!.start).trim();
      if (!content) {
        return [{ envelope: { type: 'silent' }, parseMode: 'envelope' }];
      }
      const suggestions = normalizeSuggestedReplies(
        trailing.flatMap(t => t.suggestion !== undefined ? [t.suggestion] : []),
      );
      return [{
        envelope: suggestions.length ? { type: 'send', content, suggestions } : { type: 'send', content },
        parseMode: 'prose-fallback',
      }];
    }
  }

  // Fallback: no valid JSON envelope anywhere in the text → treat the whole
  // thing as markdown prose to send.
  return [{
    envelope: { type: 'send', content: trimmed },
    parseMode: 'prose-fallback',
  }];
}

/**
 * Global "monologue filter" CANDIDATE test, shared by every delivery
 * surface (orchestrator + test chats) so the rule lives in exactly one
 * place.
 *
 * This is a two-stage filter. This function answers only the FIRST stage —
 * "is this block a monologue-filter candidate?" — i.e. a bare-prose block the
 * filter cares about. The SECOND stage (delivered-vs-filtered) is decided by
 * POSITION, at the caller: a candidate that turns out to be the turn's FINAL
 * assistant block is DELIVERED as the answer (long/plain-text answers commonly
 * arrive with no JSON envelope), while a candidate followed by another block is
 * interstitial monologue and is FILTERED. The caller buffers the candidate and
 * resolves it at the turn boundary — this predicate never decides delivery on
 * its own.
 *
 * The LLM's raw assistant.message text sometimes carries monologue /
 * process narration as plain prose — either as the ENTIRE message (no JSON
 * envelope anywhere), or as prose surrounding/between one or more valid JSON
 * envelopes. The latter case is not new and is not gated by this toggle:
 * `parseAssistantMessages` already discards any prose around a valid
 * envelope unconditionally (see module doc above) — that's just how the
 * envelope contract has always worked. This filter only ever applies to the
 * FORMER case: a block is a candidate ONLY when both hold:
 *   - the monologue filter is enabled, AND
 *   - this particular ParseResult never produced a valid JSON envelope
 *     ANYWHERE in the text (`parseMode === 'prose-fallback'`) — i.e. the
 *     entire message is monologue / process prose with no envelope.
 *
 * A message carrying one or more valid JSON envelopes (`'envelope'` or
 * `'repaired'`) is NEVER a candidate, regardless of the toggle. When the
 * toggle is disabled (explicit `{enabled:false}` override), this always
 * returns false — the legacy prose-fallback delivery behavior, kept for
 * compatibility/debugging.
 */
export function isFilteredByMonologueFilter(parseMode: ParseResult['parseMode'], monologueFilterEnabled: boolean): boolean {
  return monologueFilterEnabled && parseMode === 'prose-fallback';
}

function tryParse(s: string): Envelope | null {
  let parsed: unknown;
  try {
    parsed = JSON.parse(s);
  } catch {
    return null;
  }
  const result = EnvelopeSchema.safeParse(parsed);
  return result.success ? result.data : null;
}

// Scan code-masked text and slice bodies from raw so Markdown stays verbatim.
// Require a ref on edit openers: a bare <edit> in prose must not consume a later edit.
const XML_ENVELOPE_RE = /(<reply\b[^>]*>)([\s\S]*?)<\/reply\s*>|<silent\b[^>]*\/\s*>|<silent\b[^>]*>\s*<\/silent\s*>|(<suggested-action\b[^>]*>)([\s\S]*?)<\/suggested-action\s*>/gi;
const XML_EDIT_RE = /(<edit(?=\s)(?=[^<>]*\sref\s*=)[^<>]*?)(?:\/\s*>|>([\s\S]*?)<\/edit\s*>)/;
const XML_WITH_EDITS_RE = new RegExp(`${XML_ENVELOPE_RE.source}|${XML_EDIT_RE.source}`, 'gi');
// Cheap presence check so a message with NO envelope tag returns null fast and
// falls through to the JSON / prose paths completely unchanged.
const XML_ENVELOPE_PRESENT_RE = /<reply\b|<\/reply\s*>|<edit\b|<silent\b|<suggested-action\b/i;
// Rescue for a truncated reply: the remaining text (after the last complete
// envelope, or the whole message) STARTS with an unterminated `<reply …>` open
// tag. Anchored to the start so a `<reply>` merely mentioned inside prose is
// NOT rescued — that text is left for the prose-fallback path to preserve whole.
const XML_TRUNCATED_REPLY_RE = /^(\s*<reply\b[^>]*>)([\s\S]*)$/i;

function xmlAttributes(tag: string): Map<string, string> | undefined {
  const attrs = new Map<string, string>();
  const attr = /\s+([a-z_][\w:.-]*)\s*=\s*(?:"([^"]*)"|'([^']*)')/iy;
  attr.lastIndex = tag.search(/\s|>/);
  while (attr.lastIndex >= 0 && attr.lastIndex < tag.length) {
    const offset = attr.lastIndex;
    const match = attr.exec(tag);
    if (!match) return /^\s*>?$/.test(tag.slice(offset)) ? attrs : undefined;
    const key = match[1]!.toLowerCase();
    if (attrs.has(key)) return undefined;
    attrs.set(key, match[2] ?? match[3]!);
  }
  return attrs;
}

function parseXmlEdit(tag: string, body: string, masked: string): Envelope | undefined {
  const attrs = xmlAttributes(tag);
  const ref = attrs?.get('ref')?.trim();
  if (!attrs || !ref || /<edit\b/i.test(masked)) return;
  const mode = attrs.get('mode')?.trim().toLowerCase() ?? 'full';
  if (mode === 'full') {
    const content = body.trim();
    return content ? { type: 'edit', ref, mode, content } : { type: 'silent' };
  }
  if (mode !== 'patch') return;
  let find = attrs.get('find'), replace = attrs.get('replace');
  if (masked.trim()) {
    if (find !== undefined || replace !== undefined) return;
    // Match child boundaries on masked text, but keep exact spacing and quoted code.
    const child = /\s*(?:<(find|replace)\s*>([\s\S]*?)<\/\1\s*>|<replace\s*\/\s*>)/diy;
    while (child.lastIndex < masked.length) {
      const start = child.lastIndex;
      const match = child.exec(masked);
      if (!match) {
        if (masked.slice(start).trim()) return;
        break;
      }
      const range = match.indices?.[2];
      const value = range ? body.slice(range[0], range[1]) : '';
      if (match[1]?.toLowerCase() === 'find') {
        if (find !== undefined) return;
        find = value;
      } else {
        if (replace !== undefined) return;
        replace = value;
      }
    }
  }
  if (find && replace !== undefined) return { type: 'edit', ref, mode, find, replace };
}

interface ParsedEnvelopeToken {
  start: number;
  end: number;
  result?: ParseResult;
  suggestion?: string;
}

function trailingOrphanSuffix(raw: string, orphans: ParsedEnvelopeToken[]): ParsedEnvelopeToken[] {
  const last = orphans.at(-1);
  if (!last || raw.slice(last.end).trim()) return [];
  let startIdx = orphans.length - 1;
  while (startIdx > 0 && !raw.slice(orphans[startIdx - 1]!.end, orphans[startIdx]!.start).trim()) {
    startIdx--;
  }
  return orphans.slice(startIdx);
}

function maskNonNewlines(s: string): string {
  return s.replace(/[^\r\n]/g, '.');
}

function maskInlineCodeInParagraph(s: string): string {
  if (!s.includes('`')) return s;
  let out = '';
  let i = 0;
  while (i < s.length) {
    if (s[i] === '\\' && i + 1 < s.length) {
      out += s.slice(i, i + 2);
      i += 2;
      continue;
    }
    if (s[i] !== '`') {
      out += s[i++];
      continue;
    }
    let openEnd = i;
    while (openEnd < s.length && s[openEnd] === '`') openEnd++;
    const tickLen = openEnd - i;
    let closeStart = -1;
    let j = openEnd;
    while (j < s.length) {
      if (s[j] !== '`') { j++; continue; }
      let runEnd = j;
      while (runEnd < s.length && s[runEnd] === '`') runEnd++;
      if (runEnd - j === tickLen) {
        closeStart = j;
        break;
      }
      j = runEnd;
    }
    if (closeStart !== -1) {
      const closeEnd = closeStart + tickLen;
      out += maskNonNewlines(s.slice(i, closeEnd));
      i = closeEnd;
    } else {
      out += s.slice(i, openEnd);
      i = openEnd;
    }
  }
  return out;
}

function maskInlineCode(s: string): string {
  if (!s.includes('`')) return s;
  return s.split(/(\r?\n[ \t]*\r?\n)/).map((part, idx) =>
    idx % 2 === 0 ? maskInlineCodeInParagraph(part) : part,
  ).join('');
}

/**
 * Replace non-newline characters inside Markdown fenced code blocks and inline
 * code spans with non-whitespace placeholders (`.`), preserving exact 1-to-1
 * character offsets with `raw` without turning code spans into leading spaces.
 */
function maskMarkdownCode(raw: string): string {
  if (!raw.includes('`') && !raw.includes('~')) return raw;
  let out = '';
  let prose = '';
  let openFence: { marker: '`' | '~'; length: number } | null = null;
  for (const line of raw.match(/[^\n]*(?:\n|$)/g) ?? []) {
    if (!line) continue;
    if (openFence) {
      const closing = line.match(/^([ \t]*(?:>[ \t]*)*)(`+|~+)([ \t]*(?:\r?\n?$|<\/(?:reply|edit|find|replace)\b[\s\S]*))/i);
      if (closing && closing[2]![0] === openFence.marker && closing[2]!.length >= openFence.length) {
        const fenceEnd = closing[1]!.length + closing[2]!.length;
        out += maskNonNewlines(line.slice(0, fenceEnd)) + maskInlineCode(line.slice(fenceEnd));
        openFence = null;
        continue;
      }
      out += maskNonNewlines(line);
      continue;
    }
    const opening = line.match(/^[ \t]*(?:>[ \t]*)*(`{3,}|~{3,})([^\r\n]*)/);
    if (opening && (opening[1]![0] === '~' || !opening[2]!.includes('`'))) {
      if (prose) {
        out += maskInlineCode(prose);
        prose = '';
      }
      openFence = {
        marker: opening[1]![0] as '`' | '~',
        length: opening[1]!.length,
      };
      out += maskNonNewlines(line);
      continue;
    }
    prose += line;
  }
  if (prose) out += maskInlineCode(prose);
  return out;
}

/**
 * P3 — XML envelope parser: the escaping-free ALTERNATIVE to the JSON envelope.
 * `<reply>…</reply>` is a send whose inner text is markdown VERBATIM (no JSON
 * string escaping — the reason raw JSON leaked into user messages when long
 * markdown was stuffed into a JSON string), `<silent/>` (or `<silent></silent>`)
 * is the silent op. Multiple envelopes in one message are supported, in order,
 * exactly like the multi-`send` JSON path.
 *
 * Returns `null` when the text contains no USABLE envelope, so every non-XML
 * message (incl. bare prose carrying `<at>…</at>` mentions, and all existing
 * JSON-envelope messages) falls through to the unchanged JSON / prose paths.
 *
 * Edge cases (never lose content):
 *   - `<at>…</at>` mentions / literal `<`,`>` / code fences and inline code
 *     spans containing XML (including envelope tags like `</reply>`, `<silent/>`,
 *     `<suggested-action>`) inside a `<reply>` block are captured VERBATIM as
 *     content.
 *   - An UNTERMINATED `<reply>` at the START of the remaining text (a truncated
 *     answer) delivers its remaining text as a send rather than dropping it;
 *     a `<reply>`/`<silent>` merely MENTIONED inside prose (not at the start)
 *     leaves nothing usable → we return null and the prose-fallback path
 *     delivers the whole text unchanged.
 *   - An empty `<reply></reply>` is treated as `silent` (say nothing) rather
 *     than posting a blank message.
 *   - Text OUTSIDE the tags is discarded, mirroring how the JSON path discards
 *     prose surrounding an envelope. (An unquoted literal `</reply>` outside
 *     Markdown code spans still closes the tag — documented; the model is told
 *     not to emit one.)
 */
function extractXmlEnvelopeTokens(raw: string, xmlEditing: boolean): ParsedEnvelopeToken[] {
  if (!XML_ENVELOPE_PRESENT_RE.test(raw)) return [];
  const masked = maskMarkdownCode(raw);
  if (!XML_ENVELOPE_PRESENT_RE.test(masked)) return [];

  const replyRef = (tag: string) => xmlEditing ? xmlAttributes(tag)?.get('ref')?.trim() : undefined;
  const results: ParsedEnvelopeToken[] = [];
  let lastIndex = 0;
  for (const m of masked.matchAll(xmlEditing ? XML_WITH_EDITS_RE : XML_ENVELOPE_RE)) {
    lastIndex = m.index + m[0].length;
    const rawMatch = raw.slice(m.index, lastIndex);
    const capture = /^<(?:reply|silent)\s+capture-wiki="true"\s*\/?>/i.test(rawMatch)
      ? { captureWiki: true as const } : {};
    if (m[3] !== undefined) {
      const innerStart = m.index + m[3].length;
      const innerEnd = innerStart + m[4]!.length;
      const suggestionText = raw.slice(innerStart, innerEnd);
      const previous = results.at(-1);
      const envelope = previous?.result?.envelope;
      if (previous && envelope?.type === 'send' && !raw.slice(previous.end, m.index).trim()) {
        envelope.suggestions = normalizeSuggestedReplies([...(envelope.suggestions ?? []), suggestionText]);
        previous.end = lastIndex;
      } else {
        // Orphan metadata is neither a reply nor an executable JSON envelope.
        results.push({ start: m.index, end: lastIndex, suggestion: suggestionText });
      }
    } else if (m[1] !== undefined) {
      // <reply>…</reply> — slice inner content verbatim from `raw` (empty → silent).
      const ref = replyRef(rawMatch.slice(0, m[1].length));
      const innerStart = m.index + m[1].length;
      const innerEnd = innerStart + m[2]!.length;
      const content = raw.slice(innerStart, innerEnd).trim();
      results.push({
        start: m.index,
        end: lastIndex,
        result: content
          ? { envelope: { type: 'send', content, ...(ref ? { ref } : {}) }, parseMode: 'envelope', ...capture }
          : { envelope: { type: 'silent' }, parseMode: 'envelope', ...capture },
      });
    } else if (m[5] !== undefined) {
      const start = m[5].length + 1;
      const body = m[6] ?? '';
      const envelope = parseXmlEdit(rawMatch.slice(0, m[5].length), rawMatch.slice(start, start + body.length), body);
      if (envelope) results.push({
        start: m.index, end: lastIndex, result: { envelope, parseMode: 'envelope' },
      });
    } else {
      // <silent/> or <silent></silent>
      results.push({
        start: m.index,
        end: lastIndex,
        result: { envelope: { type: 'silent' }, parseMode: 'envelope', ...capture },
      });
    }
  }

  const tailMasked = masked.slice(lastIndex);
  if (/^\s*<suggested-action\b/i.test(tailMasked)) {
    const leadingWhitespace = tailMasked.length - tailMasked.trimStart().length;
    results.push({ start: lastIndex + leadingWhitespace, end: raw.length });
  } else {
    // Rescue a truncated `<reply>` only when the remaining text STARTS with the
    // open tag (a real cut-off answer), never when `<reply>` sits inside prose.
    const truncated = XML_TRUNCATED_REPLY_RE.exec(tailMasked);
    if (truncated && truncated[2]!.indexOf('</reply') === -1) {
      const openEnd = lastIndex + truncated[1]!.length;
      const content = raw.slice(openEnd).trim();
      if (content) {
        const leadingWhitespace = tailMasked.length - tailMasked.trimStart().length;
        const ref = replyRef(raw.slice(lastIndex + leadingWhitespace, openEnd));
        results.push({
          start: lastIndex + leadingWhitespace,
          end: raw.length,
          result: { envelope: { type: 'send', content, ...(ref ? { ref } : {}) }, parseMode: 'envelope' },
        });
      }
    }
  }

  // When no complete `<reply>` or `<silent/>` matched, rescue a leading reply
  // terminated by an unmatched `</reply>` (or a truncated `<reply>` before
  // trailing `<suggested-action>` tags) so trailing suggestion metadata never
  // converts a real answer into `{ type: 'silent', parseMode: 'envelope' }`.
  if (!results.some(t => t.result)) {
    const trailing = trailingOrphanSuffix(raw, results);
    const prefixEnd = trailing.length > 0 ? trailing[0]!.start : raw.length;
    const prefixMasked = masked.slice(0, prefixEnd);
    const suggestions = normalizeSuggestedReplies(
      trailing.flatMap(t => t.suggestion !== undefined ? [t.suggestion] : []),
    );
    const closeMatch = results.length > 0
      ? /(<\/reply\s*>)\s*$/i.exec(prefixMasked)
      : /(<\/reply\s*>)\s*(?:<suggested-action\b[\s\S]*)?$/i.exec(prefixMasked);
    if (closeMatch) {
      const content = raw.slice(0, closeMatch.index).trim();
      const envelope: Envelope = content
        ? (suggestions.length ? { type: 'send', content, suggestions } : { type: 'send', content })
        : { type: 'silent' };
      return [{
        start: 0,
        end: raw.length,
        result: { envelope, parseMode: 'envelope' },
      }];
    }
    if (trailing.length > 0) {
      const truncated = XML_TRUNCATED_REPLY_RE.exec(prefixMasked);
      if (truncated && truncated[2]!.indexOf('</reply') === -1) {
        const content = raw.slice(truncated[1]!.length, prefixEnd).trim();
        const leadingWhitespace = prefixMasked.length - prefixMasked.trimStart().length;
        const ref = replyRef(raw.slice(leadingWhitespace, truncated[1]!.length));
        const envelope: Envelope = content
          ? { type: 'send', content, ...(ref ? { ref } : {}), ...(suggestions.length ? { suggestions } : {}) }
          : { type: 'silent' };
        return [{
          start: leadingWhitespace,
          end: raw.length,
          result: { envelope, parseMode: 'envelope' },
        }];
      }
    }
  }

  return results;
}


/**
 * Best-effort extraction of EVERY top-level JSON object candidate from a
 * string, in the order they appear. Handles:
 *   - bare `{...}` objects anywhere in the text
 *   - one or more ```json ... ``` (or plain ``` ... ```) code fences —
 *     handled by the SAME scan, not a separate regex (see below)
 *   - leading/trailing/interleaved prose around each object, INCLUDING
 *     multi-hundred-character monologue narration between two valid
 *     envelopes in the same message (confirmed in production transcripts:
 *     an early no-op envelope, then a large planning/checklist prose block
 *     — sometimes itself containing echoed context tags — then a second,
 *     real envelope at the end)
 *   - several JSON objects placed back-to-back with no separator, or
 *     separated only by whitespace/newlines
 *   - nested objects inside a single top-level candidate (e.g. a card or
 *     image envelope's `content` field) — confirmed in production
 *     transcripts up to several KB, always as ONE fenced ```json block
 *     wrapping ONE top-level object with multiple nesting levels
 *
 * A single balanced-brace, quote/escape-aware scan is run directly over the
 * WHOLE raw text — there is deliberately no separate "try a fenced regex
 * first" pass. An earlier version special-cased fenced blocks with
 * `/```(?:json)?\s*(\{[\s\S]*?\})\s*```/`; that regex is fence-boundary-safe
 * for a SINGLE nested object (backtracking expands until the closing fence
 * matches), but breaks the moment a single fence wraps MORE than one
 * concatenated top-level object (the capture group would span both,
 * yielding one unparseable blob) or a message mixes a fenced envelope with a
 * bare one (the old code returned ONLY the fenced candidates, silently
 * discarding the bare one). Fence markers (` ``` `, `json`) are just inert
 * text to the balanced-brace scanner below — it finds the same top-level
 * objects whether or not they're wrapped in a fence, so one code path
 * covers bare, fenced, and mixed-in-one-message cases uniformly, with no
 * risk of the fenced path silently dropping a sibling bare candidate.
 *
 * Returns positioned candidate substrings (NOT yet validated) — the caller
 * parses and zod-validates each one, discarding any that don't come out as a valid
 * Envelope. This is deliberately permissive about what counts as a
 * "candidate" (any balanced `{...}`) — empirically, across ~2400 sampled
 * production + test-instance assistant messages, zero candidates extracted
 * this way turned out to be a false positive (e.g. a JSON snippet quoted in
 * prose purely as a documentation example rather than an actual command);
 * the zod schema validation afterward is the real backstop against
 * malformed or incidental `{...}` text.
 */
function extractJsonObjectTokens(s: string): Array<{ start: number; end: number; text: string }> {
  const results: Array<{ start: number; end: number; text: string }> = [];
  let i = 0;
  while (i < s.length) {
    if (s[i] === '{') {
      const obj = balancedObjectAt(s, i);
      if (obj) {
        results.push({ start: i, end: i + obj.length, text: obj });
        i += obj.length;
        continue;
      }
    }
    i++;
  }
  return results;
}

/** Balance braces starting at `s[start]` (must be `{`), string-aware (a `{`
 *  or `}` inside a quoted string doesn't affect depth). Returns the balanced
 *  substring (including both braces) or null if never balanced. */
function balancedObjectAt(s: string, start: number): string | null {
  let depth = 0;
  let inString = false;
  let escape = false;
  for (let i = start; i < s.length; i++) {
    const c = s[i]!;
    if (escape) { escape = false; continue; }
    if (c === '\\' && inString) { escape = true; continue; }
    if (c === '"') { inString = !inString; continue; }
    if (inString) continue;
    if (c === '{') depth++;
    else if (c === '}') {
      depth--;
      if (depth === 0) return s.slice(start, i + 1);
    }
  }
  return null;
}

/** True if `content` is a card object (not a string). */
export function isCardContent(content: Content): content is CardContent {
  return typeof content !== 'string' && 'card' in content;
}

/** True if a card content carries at least one Action.Submit or Action.Execute,
 *  per the "cards must be interactive" rule. Non-card content (a string) is n/a
 *  and returns true so the interactive-action gate never blocks it. */
export function cardHasInteractiveAction(content: Content): boolean {
  if (!isCardContent(content)) return true; // n/a — only cards need an action
  const card = content.card;
  const actions = (card as { actions?: unknown }).actions;
  if (!Array.isArray(actions)) return false;
  return actions.some((a) => {
    const t = (a as { type?: unknown }).type;
    return t === 'Action.Submit' || t === 'Action.Execute';
  });
}

export function contentToText(content: Content): string {
  if (typeof content === 'string') return content;
  return content.fallbackText;
}
