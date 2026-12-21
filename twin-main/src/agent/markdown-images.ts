// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Markdown image extraction + last-mile splitting for Teams delivery.
//
// Teams renders a HOSTED (http/s) markdown image (`![](https://…)`) inline in a
// plain text message, but canNOT render a LOCAL/data-URI one that way, and a
// single activity carrying BOTH top-level text and an ATTACHMENT loses its
// messageId (see image-attachment.ts). So when the model embeds images in a
// markdown answer, Twin decides delivery by image source (see
// planMarkdownDelivery): mixed text + all-hosted images → ONE plain markdown
// message (Teams renders each `![](url)` inline); mixed text + any local image →
// ONE Adaptive Card when the serialized card fits within MAX_MIXED_CARD_BYTES,
// otherwise falling back to `parts` so Teams does not silently strip `Image.url`
// to `null`; text-only or image-only → an ordered split where text runs
// stay text messages and each image becomes its own attachment message. This is
// the single source of truth for that decision, shared by the production
// delivery path (orchestrator) and the test-chat mirror (registry) so they
// never drift.
//
// The split is driven by `marked`'s lexer: every block token's `.raw`
// reconstructs the source exactly, and images inside fenced / inline code are
// tokenized as code (never as image tokens), so a code sample that mentions
// `![](…)` is never mis-split. We only split DIRECT image children of a
// paragraph — the common shape (an image on its own line, or inline in prose).
// Images nested in tables / lists / headings are left as literal markdown
// (rare; the prompt steers the model to put images on their own line).

import { marked } from 'marked';
import { resolveImageSource, type ImageSource } from './image-attachment.js';

export type MarkdownPart =
  | { kind: 'text'; text: string }
  | { kind: 'image'; image: ImageSource };

interface RestrictedMarkdownToken {
  type: string;
  raw?: string;
  text?: string;
  tokens?: RestrictedMarkdownToken[];
  items?: RestrictedMarkdownToken[];
  header?: RestrictedMarkdownCell[];
  rows?: RestrictedMarkdownCell[][];
}

interface RestrictedMarkdownCell {
  text: string;
  tokens?: RestrictedMarkdownToken[];
}

function escapedMarkerText(value: string): string {
  return value.replace(/\s+/g, ' ').trim().replace(/([\\`*_[\]{}()#+.!<>|-])/g, '\\$1');
}

function tokenPlainText(token: RestrictedMarkdownToken): string {
  if (token.tokens?.length) return token.tokens.map(tokenPlainText).join('');
  return token.text ?? '';
}

function restrictedTokenChildren(token: RestrictedMarkdownToken): RestrictedMarkdownToken[] {
  if (token.tokens?.length) return token.tokens;
  if (token.items?.length) return token.items;
  if (token.type === 'table') {
    return [
      ...(token.header ?? []),
      ...(token.rows ?? []).flat(),
    ].map(cell => ({ type: 'table_cell', raw: cell.text, text: cell.text, tokens: cell.tokens }));
  }
  return [];
}

function tokenContainsRestrictedMarkup(token: RestrictedMarkdownToken): boolean {
  if (token.type === 'image' || token.type === 'html') return true;
  return restrictedTokenChildren(token).some(tokenContainsRestrictedMarkup);
}

function escapeRestrictedMarkup(raw: string): string {
  return raw.replace(/\\/g, '\\\\').replace(/!/g, '\\!').replace(/</g, '&lt;');
}

function restrictedMentionSpan(
  tokens: RestrictedMarkdownToken[],
  startIndex: number,
): { raw: string; tokenCount: number } | null {
  const opening = tokens[startIndex];
  if (opening?.type !== 'html' || opening.raw !== '<at>') return null;
  let raw = opening.raw;
  for (let index = startIndex + 1; index < tokens.length; index++) {
    const token = tokens[index];
    if (!token?.raw) return null;
    if (token.type === 'html' && token.raw === '</at>') {
      return raw.length > opening.raw.length
        ? { raw: raw + token.raw, tokenCount: index - startIndex + 1 }
        : null;
    }
    if (token.type !== 'text' || /[<>\r\n]/.test(token.raw)) return null;
    raw += token.raw;
  }
  return null;
}

function rewriteRestrictedTokens(raw: string, tokens: RestrictedMarkdownToken[]): string {
  let cursor = 0;
  let result = '';
  for (let index = 0; index < tokens.length; index++) {
    const mention = restrictedMentionSpan(tokens, index);
    if (mention) {
      const start = raw.indexOf(mention.raw, cursor);
      if (start < 0) return escapeRestrictedMarkup(raw);
      result += raw.slice(cursor, start) + mention.raw;
      cursor = start + mention.raw.length;
      index += mention.tokenCount - 1;
      continue;
    }
    const token = tokens[index]!;
    const tokenRaw = token.raw;
    if (!tokenRaw) continue;
    const start = raw.indexOf(tokenRaw, cursor);
    if (start < 0) {
      return tokens.some(tokenContainsRestrictedMarkup) ? escapeRestrictedMarkup(raw) : raw;
    }
    result += raw.slice(cursor, start);
    result += rewriteRestrictedToken(token);
    cursor = start + tokenRaw.length;
  }
  return result + raw.slice(cursor);
}

function rewriteRestrictedToken(token: RestrictedMarkdownToken): string {
  if (token.type === 'image') {
    const alt = escapedMarkerText(tokenPlainText(token));
    return alt ? `[image: ${alt}]` : '[image]';
  }
  if (token.type === 'html') return escapeRestrictedMarkup(token.raw ?? token.text ?? '');
  if (token.type === 'code' || token.type === 'codespan') return token.raw ?? '';
  const raw = token.raw ?? token.text ?? '';
  const children = restrictedTokenChildren(token);
  return children.length ? rewriteRestrictedTokens(raw, children) : raw;
}

/** Preserve ordinary Markdown while making every image and raw HTML token inert.
 * Code blocks/spans stay byte-for-byte unchanged because their markup is not
 * rendered. */
export function sanitizeRestrictedMarkdown(md: string): string {
  const normalized = autoWrapSpacedImagePaths(normalizeWindowsImagePaths(md));
  const tokens = marked.lexer(normalized) as unknown as RestrictedMarkdownToken[];
  return rewriteRestrictedTokens(normalized, tokens);
}

/** Classify a markdown image destination into the {path|url} shape the Teams
 *  attachment builder consumes. http(s) → url (passed through for Teams to
 *  fetch); anything else (a local file path, incl. Windows `C:\…`) → path
 *  (read + inlined as a data URI). `<…>`-wrapped destinations are already
 *  unwrapped by the parser, so a path with spaces arrives clean, and Windows
 *  backslashes were rewritten to forward slashes by `normalizeWindowsImagePaths`
 *  upstream, so a `C:\…` path arrives as `C:/…` (which the Windows fs accepts). */
export function classifyImageSource(href: string, altText?: string): ImageSource {
  const src: ImageSource = /^https?:\/\//i.test(href) ? { url: href } : { path: href };
  const alt = altText?.trim();
  if (alt) src.altText = alt;
  return src;
}

/** Audit / text-fallback marker for an image part (mirrors the old
 *  contentToText image rendering). */
export function imageMarkerText(image: ImageSource): string {
  const alt = image.altText ? escapedMarkerText(image.altText) : '';
  return alt ? `[image: ${alt}]` : '[image]';
}

/** Windows image paths use `\` as the separator, but CommonMark treats a
 *  backslash before ASCII punctuation as an escape and DROPS it — so
 *  `![a](C:\Users\me\.copilot\x.png)` parses with href `C:\Users\me.copilot\x.png`
 *  (the `\.` collapses to `.`), the file can't be found, and the image silently
 *  fails to load. `<>`-wrapping does NOT help: backslash escapes apply inside
 *  `<>` too. Forward slashes are never escape sequences and the Windows
 *  filesystem accepts them, so before lexing we rewrite `\` → `/` inside every
 *  LOCAL (non-http) image destination — bare or `<>`-wrapped. Destinations that
 *  are http(s) URLs or contain no backslash are left byte-for-byte unchanged;
 *  fenced / inline code is skipped so a code sample showing a `![](C:\…)` path
 *  stays verbatim. Runs before `autoWrapSpacedImagePaths` so a spaced Windows
 *  path (`C:\my files\x.png`) is first forward-slashed, then `<>`-wrapped. */
function rewriteMarkdownImageLinks(
  seg: string,
  handlers: {
    onAngle?: (pre: string, dest: string, post: string) => string;
    onBare?: (pre: string, dest: string, post: string) => string;
  },
): string {
  if (!seg.includes('![')) return seg;
  let out = '';
  let i = 0;
  while (i < seg.length) {
    const start = seg.indexOf('![', i);
    if (start < 0) { out += seg.slice(i); break; }
    out += seg.slice(i, start);
    const closeBracket = seg.indexOf(']', start + 2);
    if (closeBracket < 0 || seg[closeBracket + 1] !== '(') {
      out += '![';
      i = start + 2;
      continue;
    }
    const openParen = closeBracket + 1;
    if (handlers.onAngle && seg[openParen + 1] === '<') {
      const closeAngle = seg.indexOf('>)', openParen + 2);
      if (closeAngle >= 0) {
        const dest = seg.slice(openParen + 2, closeAngle);
        if (!/[<>\n]/.test(dest)) {
          out += handlers.onAngle(seg.slice(start, openParen + 2), dest, '>)');
          i = closeAngle + 2;
          continue;
        }
      }
    }
    if (handlers.onBare) {
      const closeParen = seg.indexOf(')', openParen + 1);
      if (closeParen >= 0) {
        const dest = seg.slice(openParen + 1, closeParen);
        if (!/[<>"'()\n]/.test(dest)) {
          out += handlers.onBare(seg.slice(start, openParen + 1), dest, ')');
          i = closeParen + 1;
          continue;
        }
      }
    }
    out += '![';
    i = start + 2;
  }
  return out;
}

export function normalizeWindowsImagePaths(md: string): string {
  const fixDest = (dest: string): string =>
    dest.includes('\\') && !/^https?:\/\//i.test(dest.trim()) ? dest.replace(/\\/g, '/') : dest;
  // Split out fenced code blocks / inline code (captured → odd indices); only
  // rewrite the prose segments in between.
  return md
    .split(/(```[\s\S]*?```|`[^`\n]*`)/g)
    .map((seg, i) =>
      i % 2 === 1
        ? seg
        : rewriteMarkdownImageLinks(seg, {
            onAngle: (pre, dest, post) => `${pre}${fixDest(dest)}${post}`,
            onBare: (pre, dest, post) => `${pre}${fixDest(dest)}${post}`,
          }),
    )
    .join('');
}

/** CommonMark only allows an image destination to contain spaces when it is
 *  wrapped in angle brackets (`![a](<C:\my files\x.png>)`); an UNWRAPPED spaced
 *  destination isn't parsed as an image at all — the whole `![…](…)` stays
 *  literal text and never renders. The prompt asks the model to `<>`-wrap
 *  spaced paths, and this is the code-side safety net: before lexing we wrap
 *  any image destination that has an interior space and isn't already
 *  `<>`-wrapped or carrying a `"title"`, so a bare spaced path still renders.
 *  Fenced / inline code is skipped so a sample that shows `![](a b)` is left
 *  verbatim; a space-free destination is never altered. */
export function autoWrapSpacedImagePaths(md: string): string {
  // Split out fenced code blocks / inline code (captured → odd indices); only
  // rewrite the prose segments in between.
  return md
    .split(/(```[\s\S]*?```|`[^`\n]*`)/g)
    .map((seg, i) =>
      i % 2 === 1
        ? seg
        : rewriteMarkdownImageLinks(seg, {
            onBare: (pre, dest, post) => {
              const d = dest.trim();
              return d && /\s/.test(d) ? `${pre}<${d}>${post}` : `${pre}${dest}${post}`;
            },
          }),
    )
    .join('');
}

/** Split a markdown string into ordered text / image parts for Teams delivery.
 *  Image-free content is returned untouched as a single text part, so the
 *  overwhelmingly common (no-image) message is byte-for-byte the legacy send. */
export function splitMarkdownParts(md: string): MarkdownPart[] {
  md = normalizeWindowsImagePaths(md);
  md = autoWrapSpacedImagePaths(md);
  const tokens = marked.lexer(md);
  let hasImage = false;
  marked.walkTokens(tokens, (t) => { if (t.type === 'image') hasImage = true; });
  if (!hasImage) return [{ kind: 'text', text: md }];

  const parts: MarkdownPart[] = [];
  let buf = '';
  const flush = (): void => {
    const t = buf.trim();
    if (t) parts.push({ kind: 'text', text: t });
    buf = '';
  };

  for (const block of tokens) {
    if (
      block.type === 'paragraph' &&
      Array.isArray(block.tokens) &&
      block.tokens.some((c) => c.type === 'image')
    ) {
      for (const child of block.tokens) {
        if (child.type === 'image') {
          flush();
          parts.push({ kind: 'image', image: classifyImageSource(child.href, child.text) });
        } else {
          buf += child.raw;
        }
      }
    } else {
      buf += block.raw;
    }
  }
  flush();
  return parts;
}

// ---- Mixed text + LOCAL image → single Adaptive Card ----------------------
//
// Teams silently drops the messageId of a bare activity that carries BOTH
// top-level `text` and an attachment ("message splitting" — see
// image-attachment.ts and the teams-delivery reference), and a LOCAL/data-URI
// image can't render from plain markdown text. The officially recommended way
// to show text AND such an image in ONE message bubble is an Adaptive Card whose
// body holds TextBlock + Image elements, with NO top-level activity text. So
// when a markdown answer MIXES text with ANY local image, we wrap the whole
// thing into one card. (Mixed text where EVERY image is a hosted http(s) URL
// takes the lighter `inline` path instead — see planMarkdownDelivery — since
// Teams renders `![](url)` inline in a plain text activity.)
//
// This is pure delivery-layer logic — the model is unaware; it keeps emitting
// plain markdown with inline `![](…)` images (see agents/parts/response-format.md).

const ADAPTIVE_CARD_CONTENT_TYPE = 'application/vnd.microsoft.card.adaptive';

/** Conservative serialized Adaptive Card JSON size ceiling (28 KB, matching
 *  Microsoft Teams' documented Adaptive Card payload limit). Mixed text +
 *  local-image replies whose card exceeds this threshold fall back to
 *  `mode: 'parts'` (ordered text + standalone `image/*` attachments, which
 *  Teams supports up to `MAX_IMAGE_INLINE_BYTES` = 1 MB) so Teams' server-side
 *  validator never silently strips `Image.url` to `null`. */
export const MAX_MIXED_CARD_BYTES = 28 * 1024;

/** Build the Adaptive Card object (schema-versioned) from ordered parts: each
 *  text run becomes a wrapping TextBlock, each image an Image element (local
 *  files inlined as a data URI, http(s) passed through), preserving order.
 *  Images opt into Teams Stageview expansion without resizing the source. A
 *  per-image resolve failure degrades to a short TextBlock so the card still
 *  lands instead of throwing. */
export function buildMixedCard(parts: MarkdownPart[]): Record<string, unknown> {
  const body: Record<string, unknown>[] = [];
  for (const part of parts) {
    if (part.kind === 'image') {
      try {
        const { contentUrl } = resolveImageSource(part.image);
        const el: Record<string, unknown> = {
          type: 'Image',
          url: contentUrl,
          msTeams: { allowExpand: true },
        };
        const alt = part.image.altText?.trim();
        if (alt) el.altText = alt;
        body.push(el);
      } catch (err) {
        const reason = err instanceof Error ? err.message : String(err);
        body.push({ type: 'TextBlock', text: `⚠️ image could not be loaded (${reason})`, wrap: true });
      }
    } else {
      body.push({ type: 'TextBlock', text: part.text, wrap: true });
    }
  }
  return {
    $schema: 'http://adaptivecards.io/schemas/adaptive-card.json',
    type: 'AdaptiveCard',
    version: '1.4',
    msteams: { width: 'Full' },
    body,
  };
}

function wrapMixedCardActivity(card: Record<string, unknown>): Record<string, unknown> {
  return {
    type: 'message',
    attachments: [{ contentType: ADAPTIVE_CARD_CONTENT_TYPE, content: card }],
  };
}

/** Wrap ordered parts into a full Teams message activity carrying a single
 *  Adaptive Card attachment and NO top-level text (so Teams returns a
 *  messageId). */
export function buildMixedCardActivity(parts: MarkdownPart[]): Record<string, unknown> {
  return wrapMixedCardActivity(buildMixedCard(parts));
}

/** Flatten parts into a plain-text audit string (text runs + `[image: alt]`
 *  markers) for the botPosted event / bot_messages row. */
export function partsToAuditText(parts: MarkdownPart[]): string {
  return parts.map((p) => (p.kind === 'image' ? imageMarkerText(p.image) : p.text)).join('\n\n');
}

export interface MarkdownDeliveryPlan {
  /** `card` → one Adaptive Card activity (mixed text + local image fitting
   *  within `MAX_MIXED_CARD_BYTES`); `inline` → one plain markdown message
   *  (mixed text + hosted-URL image(s), which Teams renders inline in a text
   *  activity); `parts` → post each ordered part as its own message
   *  (text-only, image-only, or oversized mixed text + local image fallback). */
  mode: 'card' | 'inline' | 'parts';
  parts: MarkdownPart[];
  /** Present when `mode === 'card'`: the ready-to-send message activity. */
  activity?: Record<string, unknown>;
  /** Present when `mode === 'inline'`: the original markdown to send as ONE plain
   *  text activity (the hosted `![](url)` images render inline). */
  md?: string;
  /** Present when `mode === 'card'` or `mode === 'inline'`: the audit text for the
   *  botPosted event. */
  auditText?: string;
}

/** Decide how a string `send` reaches Teams. MIXED text+image where every image is
 *  a hosted http(s) URL → ONE plain markdown message (`inline`): a markdown image is
 *  text (not an attachment), so Teams accepts text+image in one text activity and
 *  renders the image inline (this also works as a channel-root/new-thread send).
 *  MIXED text+image with any LOCAL/data-URI image → one Adaptive Card (`card`) when
 *  the serialized card fits within `MAX_MIXED_CARD_BYTES`; otherwise falls back to
 *  `parts` (ordered text + standalone `image/*` attachments, up to 1 MB each) so
 *  Teams does not silently strip oversized `Image.url` data URIs. Otherwise
 *  (text-only or image-only) → the per-part path, so an image-free message is
 *  byte-for-byte the legacy single send and a lone image stays a plain attachment.
 *  Shared by the production delivery path (orchestrator.opSend) and the test-chat
 *  mirror (registry.recordDelivered) so they never drift. */
export function planMarkdownDelivery(md: string): MarkdownDeliveryPlan {
  const parts = splitMarkdownParts(md);
  const hasImage = parts.some((p) => p.kind === 'image');
  const hasText = parts.some((p) => p.kind === 'text');
  if (hasImage && hasText) {
    const allHosted = parts.every(
      (p) => p.kind !== 'image' || (!!p.image.url && /^https?:\/\//i.test(p.image.url)),
    );
    if (allHosted) {
      return { mode: 'inline', md, parts, auditText: partsToAuditText(parts) };
    }
    const card = buildMixedCard(parts);
    if (Buffer.byteLength(JSON.stringify(card), 'utf8') > MAX_MIXED_CARD_BYTES) {
      return { mode: 'parts', parts };
    }
    return { mode: 'card', parts, activity: wrapMixedCardActivity(card), auditText: partsToAuditText(parts) };
  }
  return { mode: 'parts', parts };
}
