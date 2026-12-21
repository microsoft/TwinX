// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Rich inbound Teams message parsing (issue #54).
//
// Teams encodes the interesting parts of a message NOT in `activity.text` but
// in a synthetic `text/html` "body-render" attachment that rides along on
// EVERY message, plus `activity.entities`. That body-render is the single
// richest source on the activity:
//
//   - quoted replies   → <blockquote itemtype="http://schema.skype.com/Reply"
//                          itemid="<msgId>"><strong itemprop="mri">Author</strong>
//                          …<p itemprop="preview">quoted text</p></blockquote>
//   - hyperlinks       → <a href="<real-url>" …>anchor text</a>
//                          (activity.text only has the anchor text, not the URL)
//   - images           → a parallel `image/*` attachment with a downloadable
//                          contentUrl, plus an <img> in the body-render.
//
// This module recovers all three (plus the existing text + @-mention parse)
// from a single pass so the agent sees them in TWIN-CTX. Captured wire shapes
// are documented in issue #54.

import type {
  MentionContext,
  QuotedContext,
  LinkContext,
  AttachmentContext,
} from './agent/provenance.js';

interface RawAttachment {
  contentType?: string;
  name?: string;
  contentUrl?: string;
  content?: unknown;
}

interface RawMention {
  type?: string;
  text?: string;
  mentioned?: { id?: string; name?: string; aadObjectId?: string };
}

export interface InboundActivityLike {
  text?: unknown;
  entities?: unknown;
  attachments?: unknown;
  value?: unknown;
}

export interface ParsedInbound {
  /** Message text with @-markup and the `<quoted/>` token stripped. */
  cleanText: string;
  mentions: MentionContext[];
  quoted?: QuotedContext;
  links?: LinkContext[];
  attachments?: AttachmentContext[];
  /** True when the activity carries an Action.Submit card payload. */
  hasValue: boolean;
  /** True when THIS bot was @-mentioned (a mention entity whose id === the bot's
   *  recipient.id, e.g. `28:<botAppId>`). With RSC the bot receives every channel
   *  message, so this is how the orchestrator tells "addressed" from "observed". */
  botMentioned: boolean;
}

const HTML_BODY_PREFIX = 'text/html';
const QUOTED_REPLY_ITEMTYPE = 'schema.skype.com/Reply';
const MENTION_ITEMTYPE = 'schema.skype.com/mention';
const EMOJI_ITEMTYPE = 'schema.skype.com/emoji';
const QUOTE_TOKEN_RE = /<quoted\b[^>]*\/?>(?:<\/quoted>)?/gi;
const HAS_QUOTE_TOKEN_RE = /<quoted\b[^>]*\/?>(?:<\/quoted>)?/i;
const HTML_ENTITY_RE = /&(?:#(\d+)|#x([0-9a-fA-F]+)|(amp|lt|gt|quot|apos|nbsp));/gi;
const MAX_QUOTED_CHARS = 500;
const MAX_LINKS = 12;
const MAX_ATTACHMENTS = 12;
const MAX_HTML_DEPTH = 64;

export function parseInboundMessage(
  activity: InboundActivityLike,
  botId: string | undefined,
): ParsedInbound {
  const rawText = typeof activity.text === 'string' ? activity.text : '';
  const rawAttachments = Array.isArray(activity.attachments)
    ? (activity.attachments as RawAttachment[])
    : [];
  const bodyHtml = findBodyHtml(rawAttachments);
  const htmlNodes = bodyHtml ? parseHtmlFragment(bodyHtml) : undefined;

  const { mentions, botMentioned, resolved } = analyzeMentions(activity.entities, botId);
  const quoted = parseQuotedReply(activity.entities, bodyHtml);
  const links = htmlNodes ? extractLinksFromNodes(htmlNodes) : [];
  const attachments = summarizeAttachments(rawAttachments);

  // When Teams sends HTML lists, activity.text strips <li> tags without
  // separators (turning adjacent items like 2 and 3 into "23") and flattens
  // nesting. Render the body from the text/html attachment in that case so
  // list item boundaries and hierarchy are preserved while keeping plain-text
  // messages on the existing path. (#647)
  const hasQuoteToken = HAS_QUOTE_TOKEN_RE.test(rawText);
  let cleanText: string;
  if (htmlNodes && hasBodyList(htmlNodes, hasQuoteToken)) {
    cleanText = renderHtmlBody(htmlNodes, resolved, hasQuoteToken);
  } else {
    const textWithMentions = applyMentionsToPlainText(rawText, resolved);
    // Weave hyperlinks (as markdown links) directly into the body so the agent
    // reads them in context, not just as a separate TWIN-CTX block. Image
    // placeholders are added later in the inbound handler, using the actual
    // downloaded file names so each lines up with a vision attachment. (#54)
    cleanText = inlineLinks(textWithMentions, links);
  }

  return {
    cleanText,
    mentions,
    quoted,
    links: links.length > 0 ? links : undefined,
    attachments: attachments.length > 0 ? attachments : undefined,
    hasValue: activity.value !== undefined && activity.value !== null,
    botMentioned,
  };
}

// ── text + @-mentions ───────────────────────────────────────────────────────

interface ResolvedMention {
  atMarkup: string;
  name: string;
  isBot: boolean;
  rendered?: string;
}

function analyzeMentions(
  rawEntities: unknown,
  botId: string | undefined,
): { mentions: MentionContext[]; botMentioned: boolean; resolved: ResolvedMention[] } {
  const entities = Array.isArray(rawEntities) ? (rawEntities as RawMention[]) : [];
  const mentionEntities = entities.filter(
    (e): e is RawMention => !!e && typeof e === 'object' && e.type === 'mention',
  );
  let botMentioned = false;
  const mentions: MentionContext[] = [];
  const resolved: ResolvedMention[] = [];
  for (const ent of mentionEntities) {
    const id = typeof ent.mentioned?.id === 'string' ? ent.mentioned.id : undefined;
    const name = typeof ent.mentioned?.name === 'string' ? ent.mentioned.name : '';
    const atMarkup = typeof ent.text === 'string' ? ent.text : '';
    const isBot = !!botId && id === botId;
    if (isBot) {
      botMentioned = true;
      // The bot's own mention is KEPT (not stripped) and marked `(You)` so the
      // agent can see exactly which part of the message is directed at it — this
      // matters when several bots are @-mentioned in the same message. Only the
      // entity whose id matches OUR botId gets `(You)`; other bots fall through
      // to the normal `<at>Name</at>` path below. (#54)
      const label = name ? `${name} (You)` : 'You';
      resolved.push({ atMarkup, name, isBot: true, rendered: `<at>${label}</at>` });
      continue;
    }
    // `mentioned.id` is a Teams MRI, NOT an AAD oid — surfaced as `mri`. The
    // relay resolves the MRI to a real AAD object id (`aadObjectId`) where it
    // can; surface that as `aadId` when present. (#54)
    const aadId =
      typeof ent.mentioned?.aadObjectId === 'string' && ent.mentioned.aadObjectId
        ? ent.mentioned.aadObjectId
        : undefined;
    // Pick the handle the agent will round-trip to mention this entity back:
    //   - a person → their AAD oid (stable, cross-conversation), when known;
    //   - otherwise preserve a person/bot MRI so a same-name person is never
    //     substituted when the agent echoes the mention back.
    const handle = aadId ?? (id && /^(?:28|29|8):[A-Za-z0-9:_=+/.\-]+$/.test(id) ? id : undefined);
    if (name) {
      mentions.push({ displayName: name, mri: id, aadId });
    }
    // Inline the mention in the body so the agent reads WHO was tagged in
    // context, using Teams' native `<at>Name</at>` tag — the SAME shape the
    // agent emits to mention someone back (outbound rendering maps it to the
    // MRI Teams needs to notify). Attach the handle as `<at>Name:handle</at>`
    // when we have one so the agent can echo a maximally-unambiguous tag. (#54)
    const rendered = name
      ? (handle ? `<at>${name}:${handle}</at>` : `<at>${name}</at>`)
      : undefined;
    resolved.push({ atMarkup, name, isBot: false, rendered });
  }
  return { mentions, botMentioned, resolved };
}

function applyMentionsToPlainText(rawText: string, resolved: ResolvedMention[]): string {
  let text = rawText;
  for (const m of resolved) {
    if (m.atMarkup && m.rendered) {
      text = text.split(m.atMarkup).join(m.rendered);
    }
  }
  // Drop any empty leftover `<at></at>`; non-empty `<at>` tags are already the
  // format the agent reads, so leave them intact.
  text = text.replace(/<at>\s*<\/at>/gi, '');
  // Teams injects a `<quoted messageId="…"/>` token into activity.text for a
  // reply-with-quote; strip it (the quote is surfaced separately). (#54)
  text = text.replace(QUOTE_TOKEN_RE, '');
  return text.trim();
}

// ── body-render (text/html) extraction ──────────────────────────────────────

function findBodyHtml(attachments: RawAttachment[]): string | undefined {
  const a = attachments.find((x) =>
    (x?.contentType ?? '').toLowerCase().startsWith(HTML_BODY_PREFIX),
  );
  return typeof a?.content === 'string' ? a.content : undefined;
}

function parseQuotedReply(
  rawEntities: unknown,
  bodyHtml: string | undefined,
): QuotedContext | undefined {
  // Prefer the structured `quotedReply` entity when Teams supplies one — far
  // more robust than scraping the HTML body-render. The entity shape isn't
  // modelled by the SDK (entities are passthrough), so probe the field names
  // Teams is known to use and fall back to HTML parsing when absent. (#54)
  const fromEntity = parseQuotedFromEntity(rawEntities);
  if (fromEntity) return fromEntity;
  return parseQuotedFromHtml(bodyHtml);
}

function parseQuotedFromEntity(rawEntities: unknown): QuotedContext | undefined {
  const entities = Array.isArray(rawEntities) ? (rawEntities as Record<string, unknown>[]) : [];
  const ent = entities.find((e) => e && typeof e === 'object' && e.type === 'quotedReply');
  if (!ent) return undefined;
  const ref = (ent.messageReference ?? {}) as Record<string, unknown>;
  const str = (v: unknown): string | undefined =>
    typeof v === 'string' && v.trim() ? v.trim() : undefined;
  const messageId = str(ent.id) ?? str(ent.messageId) ?? str(ref.activityId) ?? str(ref.id);
  const author = str(ent.author) ?? str((ent.from as Record<string, unknown> | undefined)?.name);
  const rawQuote = str(ent.text) ?? str(ent.preview) ?? str(ref.text) ?? str(ref.fallbackText);
  // If the entity exists but carries no usable text, let the HTML path try.
  if (!rawQuote && !messageId) return undefined;
  if (!rawQuote) return undefined;
  return {
    messageId,
    author,
    text: clamp(innerText(rawQuote) ?? rawQuote, MAX_QUOTED_CHARS),
  };
}

function parseQuotedFromHtml(bodyHtml: string | undefined): QuotedContext | undefined {
  if (!bodyHtml) return undefined;
  const block = matchBlockquote(bodyHtml);
  if (!block) return undefined;
  const messageId = firstGroup(block, /itemid="([^"]+)"/i);
  const author = innerText(firstGroup(block, /<strong\b[^>]*itemprop="mri"[^>]*>([\s\S]*?)<\/strong>/i));
  const previewRaw = firstGroup(block, /<[^>]*itemprop="preview"[^>]*>([\s\S]*?)<\/[^>]+>/i);
  const text = clamp(innerText(previewRaw) ?? innerText(stripTag(block, 'blockquote')) ?? '', MAX_QUOTED_CHARS);
  if (!text && !messageId && !author) return undefined;
  return {
    messageId: messageId || undefined,
    author: author || undefined,
    text,
  };
}

/** Match the Teams reply blockquote (best-effort; tolerant of attribute order). */
function matchBlockquote(html: string): string | undefined {
  const re = /<blockquote\b[^>]*>([\s\S]*?)<\/blockquote>/gi;
  let m: RegExpExecArray | null;
  while ((m = re.exec(html)) !== null) {
    if (m[0].includes(QUOTED_REPLY_ITEMTYPE)) return m[0];
  }
  // Fall back to the first blockquote even if the itemtype marker is absent.
  const first = /<blockquote\b[^>]*>([\s\S]*?)<\/blockquote>/i.exec(html);
  return first?.[0];
}

function extractLinksFromNodes(nodes: HtmlNode[]): LinkContext[] {
  const out: LinkContext[] = [];
  const seen = new Set<string>();
  const walk = (list: HtmlNode[]): void => {
    for (const node of list) {
      if (out.length >= MAX_LINKS) return;
      if (node.type !== 'element') continue;
      if (isIgnoredElement(node)) continue;
      // Ignore links inside quoted blockquotes — those belong to the quoted
      // message, not the new one.
      if (node.tag === 'blockquote') continue;
      if (node.tag === 'a') {
        const rawHref = node.attrs.href;
        if (rawHref) {
          const url = rawHref.trim();
          if (/^https?:\/\//i.test(url) && !seen.has(url)) {
            seen.add(url);
            const label = collapseInlineSpaces(collectVisibleText(node.children)).trim();
            out.push({ url, text: label && label !== url ? label : undefined });
          }
        }
        continue;
      }
      walk(node.children);
    }
  };
  walk(nodes);
  return out;
}

// ── minimal HTML fragment parser + list-preserving renderer (#647) ──────────

type HtmlNode = HtmlTextNode | HtmlElementNode;

interface HtmlTextNode {
  type: 'text';
  text: string;
}

interface HtmlElementNode {
  type: 'element';
  tag: string;
  attrs: Record<string, string>;
  children: HtmlNode[];
}

const VOID_TAGS = new Set([
  'area', 'base', 'br', 'col', 'embed', 'hr', 'img', 'input',
  'link', 'meta', 'param', 'source', 'track', 'wbr',
]);

const RAW_SKIP_TAGS = new Set(['script', 'style', 'noscript', 'title']);

const IGNORED_CONTAINER_TAGS = new Set([
  'script', 'style', 'noscript', 'title', 'template',
  'head', 'iframe', 'object', 'embed', 'svg', 'math',
]);

const BLOCK_TAGS = new Set([
  'p', 'div', 'ul', 'ol', 'li', 'blockquote', 'pre',
  'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'hr',
  'table', 'thead', 'tbody', 'tfoot', 'tr',
]);

const AUTO_CLOSE_P_TAGS = new Set([
  'p', 'div', 'ul', 'ol', 'li', 'blockquote', 'pre',
  'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'hr', 'table',
]);

function parseHtmlFragment(html: string): HtmlNode[] {
  const root: HtmlElementNode = { type: 'element', tag: '#root', attrs: {}, children: [] };
  const stack: HtmlElementNode[] = [root];
  const len = html.length;
  let pos = 0;

  const current = (): HtmlElementNode => stack[stack.length - 1];

  const pushText = (raw: string): void => {
    if (!raw) return;
    const decoded = decodeEntities(raw);
    if (!decoded) return;
    const children = current().children;
    const prev = children[children.length - 1];
    if (prev && prev.type === 'text') {
      prev.text += decoded;
    } else {
      children.push({ type: 'text', text: decoded });
    }
  };

  while (pos < len) {
    const lt = html.indexOf('<', pos);
    if (lt === -1) {
      pushText(html.slice(pos));
      break;
    }
    if (lt > pos) {
      pushText(html.slice(pos, lt));
    }

    // HTML comments: skip completely (unterminated comment consumes to EOF).
    if (html.startsWith('<!--', lt)) {
      const end = html.indexOf('-->', lt + 4);
      pos = end === -1 ? len : end + 3;
      continue;
    }

    // Declarations / processing instructions (<!DOCTYPE ...>, <?xml ...?>).
    const nextChar = lt + 1 < len ? html[lt + 1] : '';
    if (nextChar === '!' || nextChar === '?') {
      const end = html.indexOf('>', lt + 2);
      pos = end === -1 ? len : end + 1;
      continue;
    }

    // Closing tag: </tagName ...>
    if (nextChar === '/') {
      let i = lt + 2;
      const nameStart = i;
      while (i < len && /[a-z0-9:-]/i.test(html[i])) i++;
      const tag = html.slice(nameStart, i).toLowerCase();
      if (!tag) {
        pushText('</');
        pos = lt + 2;
        continue;
      }
      const gt = html.indexOf('>', i);
      if (gt === -1) {
        pushText(html.slice(lt));
        break;
      }
      for (let s = stack.length - 1; s >= 1; s--) {
        if (stack[s].tag === tag) {
          stack.length = s;
          break;
        }
      }
      pos = gt + 1;
      continue;
    }

    // Opening tag: must begin with an ASCII letter; otherwise treat `<` as text.
    if (!/[a-z]/i.test(nextChar)) {
      pushText('<');
      pos = lt + 1;
      continue;
    }

    let i = lt + 1;
    const nameStart = i;
    while (i < len && /[a-z0-9:-]/i.test(html[i])) i++;
    const tag = html.slice(nameStart, i).toLowerCase();
    const attrs: Record<string, string> = {};
    let selfClosing = false;
    let foundEnd = false;

    while (i < len) {
      while (i < len && /[\s]/.test(html[i])) i++;
      if (i >= len) break;
      if (html[i] === '>') {
        foundEnd = true;
        i++;
        break;
      }
      if (html[i] === '/' && html[i + 1] === '>') {
        selfClosing = true;
        foundEnd = true;
        i += 2;
        break;
      }
      if (html[i] === '/') {
        i++;
        continue;
      }
      const attrStart = i;
      while (i < len && !/[\s=/>]/.test(html[i])) i++;
      const attrName = html.slice(attrStart, i).toLowerCase();
      while (i < len && /[\s]/.test(html[i])) i++;
      let attrVal = '';
      if (i < len && html[i] === '=') {
        i++;
        while (i < len && /[\s]/.test(html[i])) i++;
        if (i < len && (html[i] === '"' || html[i] === "'")) {
          const quote = html[i++];
          const valStart = i;
          const qEnd = html.indexOf(quote, i);
          if (qEnd === -1) {
            i = len;
            break;
          }
          attrVal = decodeEntities(html.slice(valStart, qEnd));
          i = qEnd + 1;
        } else {
          const valStart = i;
          while (i < len && !/[\s>]/.test(html[i])) i++;
          attrVal = decodeEntities(html.slice(valStart, i));
        }
      }
      if (attrName) attrs[attrName] = attrVal;
    }

    if (!foundEnd) {
      // Unterminated tag or quoted attribute scanned to EOF; emit literally and stop (O(N)).
      pushText(html.slice(lt));
      break;
    }

    pos = i;

    // Raw-text tags (<script>, <style>, <noscript>, <title>): discard body verbatim.
    if (RAW_SKIP_TAGS.has(tag)) {
      if (!selfClosing) {
        let searchFrom = pos;
        let closed = false;
        while (searchFrom < len) {
          const cIdx = html.indexOf('</', searchFrom);
          if (cIdx === -1) break;
          const nameEnd = cIdx + 2 + tag.length;
          if (
            nameEnd <= len &&
            html.slice(cIdx + 2, nameEnd).toLowerCase() === tag &&
            (nameEnd === len || /[\s>/]/.test(html[nameEnd]))
          ) {
            const cGt = html.indexOf('>', nameEnd);
            pos = cGt === -1 ? len : cGt + 1;
            closed = true;
            break;
          }
          searchFrom = cIdx + 2;
        }
        if (!closed) pos = len;
      }
      continue;
    }

    // HTML5 implicit closures for <p> and sibling <li>.
    if (AUTO_CLOSE_P_TAGS.has(tag) && current().tag === 'p') {
      stack.pop();
    }
    if (tag === 'li') {
      for (let s = stack.length - 1; s >= 1; s--) {
        const ancestor = stack[s].tag;
        if (ancestor === 'li') {
          stack.length = s;
          break;
        }
        if (ancestor === 'ul' || ancestor === 'ol') break;
      }
    }

    const node: HtmlElementNode = { type: 'element', tag, attrs, children: [] };
    current().children.push(node);
    if (!selfClosing && !VOID_TAGS.has(tag) && stack.length < MAX_HTML_DEPTH) {
      stack.push(node);
    }
  }

  return root.children;
}

function isIgnoredElement(node: HtmlElementNode): boolean {
  if (IGNORED_CONTAINER_TAGS.has(node.tag)) return true;
  if ('hidden' in node.attrs) return true;
  if ((node.attrs['aria-hidden'] ?? '').trim().toLowerCase() === 'true') return true;
  if (node.attrs.style && hasHiddenStyle(node.attrs.style)) return true;
  return false;
}

function hasHiddenStyle(style: string): boolean {
  // Strip CSS /* ... */ comments linearly before parsing declarations.
  let cleaned = '';
  let i = 0;
  while (i < style.length) {
    const start = style.indexOf('/*', i);
    if (start === -1) {
      cleaned += style.slice(i);
      break;
    }
    cleaned += style.slice(i, start);
    const end = style.indexOf('*/', start + 2);
    if (end === -1) break;
    i = end + 2;
  }
  for (const decl of cleaned.split(';')) {
    const colon = decl.indexOf(':');
    if (colon === -1) continue;
    const prop = decl.slice(0, colon).trim().toLowerCase();
    const rawVal = decl.slice(colon + 1).trim();
    const val = rawVal.replace(/!important\s*$/i, '').trim().toLowerCase();
    if (!val) continue;
    if (prop === 'display' && val === 'none') return true;
    if (prop === 'visibility' && (val === 'hidden' || val === 'collapse')) return true;
    if (prop === 'opacity') {
      const n = Number(val);
      if (Number.isFinite(n) && n === 0) return true;
    }
    if (prop === 'font-size') {
      const m = /^([0-9]*\.?[0-9]+)\s*(?:px|pt|em|rem|ex|ch|vw|vh|vmin|vmax|%|cm|mm|in|pc)?$/i.exec(val);
      if (m && Number(m[1]) === 0) return true;
    }
  }
  return false;
}

function isReplyBlockquote(node: HtmlElementNode): boolean {
  if (node.tag !== 'blockquote') return false;
  return (node.attrs.itemtype ?? '').toLowerCase().includes(QUOTED_REPLY_ITEMTYPE.toLowerCase());
}

function hasExplicitReplyBlockquote(nodes: HtmlNode[]): boolean {
  for (const node of nodes) {
    if (node.type !== 'element') continue;
    if (isReplyBlockquote(node)) return true;
    if (!isIgnoredElement(node) && hasExplicitReplyBlockquote(node.children)) return true;
  }
  return false;
}

/** True when the message body itself (excluding quoted replies and raw-text/hidden containers) contains a list element. */
function hasBodyList(nodes: HtmlNode[], hasQuoteToken: boolean): boolean {
  let skipFirstFallbackBq = hasQuoteToken && !hasExplicitReplyBlockquote(nodes);
  const walk = (list: HtmlNode[]): boolean => {
    for (const node of list) {
      if (node.type !== 'element') continue;
      if (isReplyBlockquote(node)) continue;
      if (node.tag === 'blockquote' && skipFirstFallbackBq) {
        skipFirstFallbackBq = false;
        continue;
      }
      if (IGNORED_CONTAINER_TAGS.has(node.tag)) continue;
      if (node.tag === 'ul' || node.tag === 'ol' || node.tag === 'li') return true;
      if (walk(node.children)) return true;
    }
    return false;
  };
  return walk(nodes);
}

interface HtmlRenderCtx {
  mentions: ResolvedMention[];
  skipFirstFallbackBq: boolean;
}

interface RenderedBlock {
  kind: 'blank' | 'tight' | 'list';
  text: string;
}

function renderHtmlBody(
  nodes: HtmlNode[],
  mentions: ResolvedMention[],
  hasQuoteToken: boolean,
): string {
  const ctx: HtmlRenderCtx = {
    mentions,
    skipFirstFallbackBq: hasQuoteToken && !hasExplicitReplyBlockquote(nodes),
  };
  const blocks = renderContainerBlocks(nodes, ctx, '', false);
  return joinRenderedBlocks(blocks).trim();
}

function renderContainerBlocks(
  nodes: HtmlNode[],
  ctx: HtmlRenderCtx,
  indent: string,
  insideListItem: boolean,
): RenderedBlock[] {
  const blocks: RenderedBlock[] = [];
  let inlineBuf: HtmlNode[] = [];

  const flushInline = (kind: 'blank' | 'tight'): void => {
    if (inlineBuf.length === 0) return;
    const text = formatInlineLines(renderInlineNodes(inlineBuf, ctx), indent);
    inlineBuf = [];
    if (text) blocks.push({ kind, text });
  };

  for (const node of nodes) {
    if (node.type === 'text') {
      inlineBuf.push(node);
      continue;
    }
    if (isIgnoredElement(node)) continue;

    if (node.tag === 'blockquote') {
      if (isReplyBlockquote(node)) continue;
      if (ctx.skipFirstFallbackBq) {
        ctx.skipFirstFallbackBq = false;
        continue;
      }
      flushInline('tight');
      const inner = joinRenderedBlocks(renderContainerBlocks(node.children, ctx, '', false)).trim();
      if (inner) {
        const quoted = inner
          .split('\n')
          .map((line) => (line ? `${indent}> ${line}` : `${indent}>`))
          .join('\n');
        blocks.push({ kind: 'blank', text: quoted });
      }
      continue;
    }

    if (!BLOCK_TAGS.has(node.tag)) {
      inlineBuf.push(node);
      continue;
    }

    flushInline('tight');

    if (node.tag === 'ul' || node.tag === 'ol') {
      const listText = renderList(node, ctx, indent);
      if (listText) {
        blocks.push({ kind: insideListItem ? 'list' : 'blank', text: listText });
      }
      continue;
    }

    if (node.tag === 'li') {
      const itemText = renderListItem(node, '- ', ctx, indent);
      if (itemText) {
        blocks.push({ kind: insideListItem ? 'list' : 'tight', text: itemText });
      }
      continue;
    }

    if (node.tag === 'pre') {
      const preText = renderPreformatted(node, indent);
      if (preText) blocks.push({ kind: 'blank', text: preText });
      continue;
    }

    if (node.tag === 'hr') {
      blocks.push({ kind: 'blank', text: `${indent}---` });
      continue;
    }

    if (node.tag === 'table' || node.tag === 'thead' || node.tag === 'tbody' || node.tag === 'tfoot') {
      blocks.push(...renderContainerBlocks(node.children, ctx, indent, insideListItem));
      continue;
    }

    if (node.tag === 'tr') {
      const cells: string[] = [];
      for (const child of node.children) {
        if (child.type === 'element' && !isIgnoredElement(child) && (child.tag === 'td' || child.tag === 'th')) {
          const cellText = collapseInlineSpaces(renderInlineNodes(child.children, ctx)).trim();
          cells.push(cellText);
        }
      }
      const row = cells.join(' | ').trim();
      if (row) blocks.push({ kind: 'tight', text: `${indent}${row}` });
      continue;
    }

    if (node.tag === 'div') {
      const childBlocks = renderContainerBlocks(node.children, ctx, indent, insideListItem);
      blocks.push(...childBlocks);
      continue;
    }

    // <p>, <h1>–<h6>
    const childBlocks = renderContainerBlocks(node.children, ctx, indent, insideListItem);
    const joined = joinRenderedBlocks(childBlocks);
    if (joined) blocks.push({ kind: 'blank', text: joined });
  }

  flushInline('tight');
  return blocks;
}

function renderList(listNode: HtmlElementNode, ctx: HtmlRenderCtx, indent: string): string {
  const ordered = listNode.tag === 'ol';
  const startRaw = ordered && listNode.attrs.start ? parseInt(listNode.attrs.start, 10) : NaN;
  let index = Number.isFinite(startRaw) ? startRaw : 1;
  const parts: string[] = [];

  for (const child of listNode.children) {
    if (child.type === 'text') {
      const stray = collapseInlineSpaces(child.text).trim();
      if (stray) parts.push(`${indent}${stray}`);
      continue;
    }
    if (isIgnoredElement(child)) continue;

    if (child.tag === 'li') {
      const marker = ordered ? `${index}. ` : '- ';
      const itemText = renderListItem(child, marker, ctx, indent);
      if (itemText) {
        parts.push(itemText);
        index++;
      }
      continue;
    }

    // Some rich-text editors emit a nested <ul>/<ol> directly inside <ul>/<ol>
    // as a sibling of <li> rather than inside it. Preserve nesting depth.
    if (child.tag === 'ul' || child.tag === 'ol') {
      const nested = renderList(child, ctx, indent + '  ');
      if (nested) parts.push(nested);
      continue;
    }

    const fallback = joinRenderedBlocks(renderContainerBlocks([child], ctx, indent, true));
    if (fallback) parts.push(fallback);
  }

  return parts.join('\n');
}

function renderListItem(
  liNode: HtmlElementNode,
  marker: string,
  ctx: HtmlRenderCtx,
  indent: string,
): string {
  const childIndent = indent + ' '.repeat(marker.length);
  const blocks = renderContainerBlocks(liNode.children, ctx, childIndent, true);
  if (blocks.length === 0) return '';

  // Attach the list marker to the first non-list block's opening line so
  // `<li><p>Item</p></li>` renders `- Item` rather than `-\n  Item`.
  const first = blocks[0];
  if (first.kind !== 'list') {
    const lines = first.text.split('\n');
    if (lines[0].startsWith(childIndent)) {
      lines[0] = `${indent}${marker}${lines[0].slice(childIndent.length)}`;
    } else {
      lines[0] = `${indent}${marker}${lines[0].trimStart()}`;
    }
    blocks[0] = { ...first, text: lines.join('\n') };
  }

  return joinRenderedBlocks(blocks);
}

function joinRenderedBlocks(blocks: RenderedBlock[]): string {
  let out = '';
  let prevKind: RenderedBlock['kind'] | undefined;
  for (const block of blocks) {
    if (!block.text) continue;
    if (!out) {
      out = block.text;
    } else if (block.kind === 'list') {
      out += `\n${block.text}`;
    } else if (prevKind === 'blank' || block.kind === 'blank') {
      out += `\n\n${block.text}`;
    } else {
      out += `\n${block.text}`;
    }
    prevKind = block.kind;
  }
  return out;
}

function renderInlineNodes(nodes: HtmlNode[], ctx: HtmlRenderCtx): string {
  let out = '';
  for (const node of nodes) {
    if (node.type === 'text') {
      out += node.text.replace(/[\r\n\t\f\u00a0]+/g, ' ');
      continue;
    }
    if (isIgnoredElement(node)) continue;

    if (node.tag === 'br') {
      out += '\n';
      continue;
    }

    if (node.tag === 'img') {
      const itemtype = (node.attrs.itemtype ?? '').toLowerCase();
      if (itemtype.includes(EMOJI_ITEMTYPE) && node.attrs.alt) {
        out += node.attrs.alt;
      }
      continue;
    }

    if (isMentionElement(node)) {
      const resolved = resolveHtmlMention(node, ctx.mentions);
      if (resolved?.rendered) {
        out += resolved.rendered;
      } else {
        out += renderInlineNodes(node.children, ctx);
      }
      continue;
    }

    if (node.tag === 'a') {
      const url = (node.attrs.href ?? '').trim();
      const label = collapseInlineSpaces(renderInlineNodes(node.children, ctx)).trim();
      if (/^https?:\/\//i.test(url)) {
        out += label && label !== url ? `[${escapeMdLinkText(label)}](${url})` : `<${url}>`;
      } else {
        out += label;
      }
      continue;
    }

    out += renderInlineNodes(node.children, ctx);
  }
  return out;
}

function isMentionElement(node: HtmlElementNode): boolean {
  if (node.tag === 'at') return true;
  if (node.tag === 'span') {
    return (node.attrs.itemtype ?? '').toLowerCase().includes(MENTION_ITEMTYPE);
  }
  return false;
}

function resolveHtmlMention(
  node: HtmlElementNode,
  mentions: ResolvedMention[],
): ResolvedMention | undefined {
  const idAttr = node.attrs.itemid ?? node.attrs.id;
  if (idAttr !== undefined && /^\d+$/.test(idAttr.trim())) {
    const idx = parseInt(idAttr.trim(), 10);
    if (idx >= 0 && idx < mentions.length) return mentions[idx];
  }
  const inner = collapseInlineSpaces(collectVisibleText(node.children)).trim();
  if (!inner) return undefined;
  const matches = mentions.filter((m) => {
    if (m.name && m.name === inner) return true;
    if (m.atMarkup) {
      const stripped = m.atMarkup.replace(/^<at\b[^>]*>|<\/at>$/gi, '').trim();
      if (stripped && stripped === inner) return true;
    }
    return false;
  });
  // Fail closed when multiple distinct entities share the same display name
  // and no explicit itemid/id disambiguates them.
  if (matches.length > 0 && matches.every((m) => m.rendered === matches[0].rendered)) {
    return matches[0];
  }
  return undefined;
}

function formatInlineLines(raw: string, indent: string): string {
  const lines = raw.split('\n').map((line) => collapseInlineSpaces(line).trim());
  while (lines.length > 0 && !lines[0]) lines.shift();
  while (lines.length > 0 && !lines[lines.length - 1]) lines.pop();
  if (lines.length === 0) return '';
  return lines.map((line) => (line ? `${indent}${line}` : '')).join('\n');
}

function renderPreformatted(node: HtmlElementNode, indent: string): string {
  const collect = (list: HtmlNode[]): string => {
    let out = '';
    for (const child of list) {
      if (child.type === 'text') {
        out += child.text.replace(/\r\n?/g, '\n').replace(/\u00a0/g, ' ');
      } else if (!isIgnoredElement(child)) {
        out += child.tag === 'br' ? '\n' : collect(child.children);
      }
    }
    return out;
  };
  const raw = collect(node.children).replace(/^\n+|\n+$/g, '');
  if (!raw.trim()) return '';
  return raw
    .split('\n')
    .map((line) => (line ? `${indent}${line}` : ''))
    .join('\n');
}

function collectVisibleText(nodes: HtmlNode[]): string {
  let out = '';
  for (const node of nodes) {
    if (node.type === 'text') {
      out += node.text;
    } else if (!isIgnoredElement(node)) {
      out += node.tag === 'br' ? ' ' : collectVisibleText(node.children);
    }
  }
  return out;
}

function collapseInlineSpaces(s: string): string {
  return s.replace(/[\u00a0\s]+/g, ' ');
}

function summarizeAttachments(attachments: RawAttachment[]): AttachmentContext[] {
  const out: AttachmentContext[] = [];
  for (const a of attachments) {
    const contentType = (a?.contentType ?? '').trim();
    if (!contentType) continue;
    // Exclude the synthetic body-render — it rides on EVERY message and is not
    // a user-sent attachment. (#54)
    if (contentType.toLowerCase().startsWith(HTML_BODY_PREFIX)) continue;
    out.push({
      contentType,
      name: typeof a.name === 'string' && a.name ? a.name : undefined,
      url: typeof a.contentUrl === 'string' && a.contentUrl ? a.contentUrl : undefined,
    });
    if (out.length >= MAX_ATTACHMENTS) break;
  }
  return out;
}

// ── body inlining (links as markdown) ────────────────────────────────────────

/**
 * Weave extracted hyperlinks into the message body so the agent reads them in
 * context instead of only in a separate TWIN-CTX block. Links replace their
 * anchor text in place when it's found in the body (so the URL appears exactly
 * where the user wrote it); otherwise they're appended.
 *
 * Image placeholders are NOT added here — they're appended by the inbound
 * handler after download, using the real downloaded file names so each `[image:
 * <name>]` line matches a vision attachment the model receives. (#54)
 */
function inlineLinks(text: string, links: LinkContext[]): string {
  let out = text;
  const appended: string[] = [];
  for (const l of links) {
    const hasAnchor = !!l.text && l.text !== l.url;
    const md = hasAnchor ? `[${escapeMdLinkText(l.text!)}](${l.url})` : `<${l.url}>`;
    if (hasAnchor && out.includes(l.text!)) {
      // Function replacement avoids `$&`/`$1` being interpreted in the URL.
      out = out.replace(l.text!, () => md);
    } else {
      appended.push(md);
    }
  }
  if (appended.length > 0) {
    out = out ? `${out}\n${appended.join('\n')}` : appended.join('\n');
  }
  return out.trim();
}

/** Max image placeholder lines we append to a body (defense against a flood). */
export const MAX_INLINE_IMAGES = 12;

/**
 * Append `[image: <name>]` lines to a body, one per image, capped at
 * MAX_INLINE_IMAGES. `names` should be the actual downloaded file names so each
 * line maps to a vision attachment; pass `undefined` entries for images we
 * couldn't download (rendered as a bare `[image]`). Returns the body unchanged
 * when there are no images. (#54)
 */
export function appendImagePlaceholders(body: string, names: (string | undefined)[]): string {
  if (names.length === 0) return body;
  const lines = names
    .slice(0, MAX_INLINE_IMAGES)
    .map((n) => (n ? `[image: ${n}]` : '[image]'));
  return (body ? `${body}\n${lines.join('\n')}` : lines.join('\n')).trim();
}

/** Escape characters that would break a markdown link's `[text]` segment. */
function escapeMdLinkText(s: string): string {
  return s.replace(/\\/g, '\\\\').replace(/\[/g, '\\[').replace(/\]/g, '\\]');
}

function firstGroup(s: string, re: RegExp): string | undefined {
  const m = re.exec(s);
  return m?.[1];
}

function stripTag(html: string, tag: string): string {
  return html
    .replace(new RegExp(`^<${tag}\\b[^>]*>`, 'i'), '')
    .replace(new RegExp(`</${tag}>$`, 'i'), '');
}

/** Strip tags + decode entities + collapse whitespace → plain text. */
function innerText(html: string | undefined): string | undefined {
  if (html === undefined) return undefined;
  const text = decodeEntities(html.replace(/<[^>]+>/g, ' ')).replace(/\s+/g, ' ').trim();
  return text;
}

const NAMED_ENTITIES: Record<string, string> = {
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
  nbsp: ' ',
};

function decodeEntities(s: string): string {
  return s.replace(HTML_ENTITY_RE, (full, dec, hex, named) => {
    if (dec !== undefined) return safeFromCodePoint(parseInt(dec, 10));
    if (hex !== undefined) return safeFromCodePoint(parseInt(hex, 16));
    if (named !== undefined) return NAMED_ENTITIES[named.toLowerCase()] ?? full;
    return full;
  });
}

function safeFromCodePoint(code: number): string {
  try {
    return Number.isFinite(code) ? String.fromCodePoint(code) : '';
  } catch {
    return '';
  }
}

function clamp(s: string, max: number): string {
  return s.length > max ? s.slice(0, max) + '…' : s;
}
