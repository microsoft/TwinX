// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { marked, type Token } from 'marked';

// Teams/GFM markdown rendering fixups applied to every outbound bot message.
//
// Teams DOES render GFM tables in a bot message's `text` field — but only when
// the table's header row is preceded by a blank line. Sub-agents frequently
// emit a bold label directly above a table with a single newline:
//
//     **QoS**
//     | Service | QoS | Status |
//     |---|---|---|
//
// With only one `\n` between the label and the header row, Teams renders the
// whole block as a raw paragraph with literal pipes. Inserting a blank line
// before the header row makes Teams parse it as a table.
//
// Additionally, Teams iOS strips/hides legacy HTML `<table>` elements produced
// by Teams' default `markdown` mode. Microsoft Learn documents
// `textFormat: 'extendedmarkdown'` for cross-platform GFM tables (Desktop, Web,
// iOS, Android), with the caveat that `extendedmarkdown` does not support
// arbitrary HTML (only `<at>` mentions). `prepareTeamsMarkdown` scopes
// `textFormat: 'extendedmarkdown'` to messages containing a GFM table and
// normalizes common raw HTML (`<br>`, `<hr>`, simple inline formatting tags)
// outside Markdown code boundaries (fenced code blocks, indented code blocks,
// list/blockquote-nested code blocks, and single/multiline code spans) so
// non-table messages keep exact legacy behavior.
//
// `prepareTeamsMarkdown` is applied at the single `buildActivity` choke point
// so it covers send + edit(full) + edit(patch), and only touches string
// (markdown) content — never Adaptive Cards.

export interface PreparedTeamsMarkdown {
  text: string;
  textFormat?: 'extendedmarkdown';
}

type MarkdownToken = Token & {
  raw?: string;
  text?: string;
  tokens?: MarkdownToken[];
  items?: MarkdownToken[];
};

// A GFM table delimiter row: pipes, dashes, optional alignment colons, spaces.
// Requires at least one run of dashes. e.g. `|---|---|`, `| :--- | ---: |`.
function isTableDelimiterRow(line: string): boolean {
  const trimmed = line.trim();
  if (!trimmed || !trimmed.includes('-')) return false;
  const withoutLeading = trimmed.startsWith('|') ? trimmed.slice(1) : trimmed;
  const body = withoutLeading.endsWith('|') ? withoutLeading.slice(0, -1) : withoutLeading;
  if (!body) return false;
  return body.split('|').every((cell) => /^:?-+:?$/.test(cell.trim()));
}

function tokenHasTable(tokens: readonly MarkdownToken[] | undefined): boolean {
  if (!tokens?.length) return false;
  for (const token of tokens) {
    if (token.type === 'table') return true;
    if (tokenHasTable(token.tokens) || tokenHasTable(token.items)) return true;
  }
  return false;
}

/**
 * Return true when `text` contains at least one real GFM table outside fenced
 * or indented code blocks and inline code spans.
 */
export function hasGfmTable(text: string): boolean {
  if (typeof text !== 'string' || !text.includes('|') || !text.includes('-')) return false;
  return tokenHasTable(marked.lexer(text, { gfm: true }) as MarkdownToken[]);
}

/**
 * Insert the blank line GFM/Teams needs before a table header row when a
 * non-blank, non-table line sits directly above it. Idempotent: a table that
 * already has its blank line is left untouched. Code blocks (fenced or
 * indented, including inside lists/blockquotes) and code spans are never
 * modified.
 */
export function normalizeTeamsMarkdown(text: string): string {
  if (typeof text !== 'string') return '';
  return normalizeTableSpacing(normalizeBoldPunctuation(text));
}

/**
 * Normalize outbound Teams markdown and opt into `textFormat: 'extendedmarkdown'`
 * only when the message contains a GFM table (so Teams iOS renders the table
 * without regressing legacy HTML, `$...$` prose, or blue-underlined Peer bot
 * mentions on non-table messages).
 */
export function prepareTeamsMarkdown(text: string): PreparedTeamsMarkdown {
  const normalized = normalizeTeamsMarkdown(text);
  if (!hasGfmTable(normalized)) return { text: normalized };
  const htmlNormalized = normalizeBoldPunctuation(normalizeExtendedMarkdownHtml(normalized));
  return {
    text: escapeExtendedMarkdownLessThan(htmlNormalized),
    textFormat: 'extendedmarkdown',
  };
}

// CommonMark only closes `**` when it is right-flanking: a closer preceded by
// punctuation must be followed by whitespace or punctuation. CJK prose such as
// `**原因：**页面` therefore renders literal asterisks in Teams. Moving the
// trailing punctuation outside the strong span (`**原因**：页面`) renders bold.
const BOLD_TRAILING_PUNCT_RE =
  /\*\*([^*\n]*?[^\s*\p{P}\p{S}])([\p{P}\p{S}]+)\*\*(?=[^\s\p{P}\p{S}])/gu;
const TRAILING_HTML_ENTITY_STEM_RE =
  /&(?:#[0-9]{1,7}|#[xX][0-9a-fA-F]{1,6}|[A-Za-z][A-Za-z0-9]{1,31})$/;

function moveTrailingBoldPunctuation(text: string): string {
  return text.replace(BOLD_TRAILING_PUNCT_RE, (match, inner: string, punct: string) => {
    if (punct.startsWith(';') && TRAILING_HTML_ENTITY_STEM_RE.test(inner)) {
      const restPunct = punct.slice(1);
      return restPunct ? `**${inner};**${restPunct}` : match;
    }
    return `**${inner}**${punct}`;
  });
}

type InlineSegment = { kind: 'text' | 'code'; value: string };

function isHorizSpace(ch: string | undefined): boolean {
  return ch === ' ' || ch === '\t';
}

function isAsciiLetter(ch: string | undefined, lower: string, upper: string): boolean {
  return ch === lower || ch === upper;
}

function splitTrailingNewlines(text: string): { body: string; trailing: string } {
  let end = text.length;
  while (end > 0 && text[end - 1] === '\n') end--;
  return { body: text.slice(0, end), trailing: text.slice(end) };
}

/** Collect every inline `codespan` raw slice in document order from a token subtree. */
function collectCodeSpans(tokens: readonly MarkdownToken[] | undefined, out: string[]): void {
  if (!tokens?.length) return;
  for (const token of tokens) {
    if (token.type === 'codespan' && typeof token.raw === 'string') {
      out.push(token.raw);
      continue;
    }
    collectCodeSpans(token.tokens, out);
  }
}

/**
 * Split a block token's raw text around `marked`'s exact `codespan` tokens
 * (including multiline code spans). Returns null if spans cannot be aligned,
 * signaling callers to leave the block untouched.
 */
function splitByMarkedCodeSpans(
  raw: string,
  tokens: readonly MarkdownToken[] | undefined,
): InlineSegment[] | null {
  const spans: string[] = [];
  collectCodeSpans(tokens, spans);
  if (!spans.length) return [{ kind: 'text', value: raw }];
  const segments: InlineSegment[] = [];
  let cursor = 0;
  for (const span of spans) {
    const start = raw.indexOf(span, cursor);
    if (start < 0) return null;
    if (start > cursor) segments.push({ kind: 'text', value: raw.slice(cursor, start) });
    segments.push({ kind: 'code', value: span });
    cursor = start + span.length;
  }
  if (cursor < raw.length) segments.push({ kind: 'text', value: raw.slice(cursor) });
  return segments;
}

/** Single-line inline code splitter for table rows and raw HTML blocks where marked does not emit inline tokens. */
function splitInlineCode(line: string): InlineSegment[] {
  if (!line.includes('`')) return [{ kind: 'text', value: line }];
  const segments: InlineSegment[] = [];
  let i = 0;
  let plainStart = 0;
  while (i < line.length) {
    if (line[i] !== '`') {
      i++;
      continue;
    }
    if (isEscaped(line, i)) {
      i++;
      continue;
    }
    let ticks = 1;
    while (i + ticks < line.length && line[i + ticks] === '`') ticks++;
    const delimiter = '`'.repeat(ticks);
    let closeIdx = line.indexOf(delimiter, i + ticks);
    while (closeIdx !== -1) {
      let run = ticks;
      while (closeIdx + run < line.length && line[closeIdx + run] === '`') run++;
      if (run === ticks) break;
      closeIdx = line.indexOf(delimiter, closeIdx + run);
    }
    if (closeIdx === -1) {
      i += ticks;
      continue;
    }
    if (i > plainStart) segments.push({ kind: 'text', value: line.slice(plainStart, i) });
    segments.push({ kind: 'code', value: line.slice(i, closeIdx + ticks) });
    i = closeIdx + ticks;
    plainStart = i;
  }
  if (plainStart < line.length) segments.push({ kind: 'text', value: line.slice(plainStart) });
  return segments;
}

function mapOutsideInlineCode(line: string, transform: (segment: string) => string): string {
  if (!line.includes('`')) return transform(line);
  return splitInlineCode(line)
    .map((seg) => (seg.kind === 'code' ? seg.value : transform(seg.value)))
    .join('');
}

function stripBlockquoteMarker(line: string): { prefix: string; body: string } {
  let i = 0;
  while (i < line.length && i < 3 && line[i] === ' ') i++;
  if (i < line.length && line[i] === '>') {
    i++;
    if (i < line.length && line[i] === ' ') i++;
    return { prefix: line.slice(0, i), body: line.slice(i) };
  }
  return { prefix: '', body: line };
}

function parseListItemFirstLine(line: string): { firstPrefix: string; contIndent: number; body: string } | null {
  let i = 0;
  while (i < line.length && i < 3 && line[i] === ' ') i++;
  if (i >= line.length) return null;
  let markerEnd = i;
  const ch = line[i]!;
  if (ch === '-' || ch === '*' || ch === '+') {
    markerEnd = i + 1;
  } else if (ch >= '0' && ch <= '9') {
    let digits = 0;
    while (markerEnd < line.length && line[markerEnd]! >= '0' && line[markerEnd]! <= '9' && digits < 9) {
      markerEnd++;
      digits++;
    }
    if (digits === 0 || markerEnd >= line.length) return null;
    if (line[markerEnd] !== '.' && line[markerEnd] !== ')') return null;
    markerEnd++;
  } else {
    return null;
  }
  if (markerEnd === line.length) {
    return { firstPrefix: line, contIndent: markerEnd + 1, body: '' };
  }
  if (!isHorizSpace(line[markerEnd])) return null;
  let spaceEnd = markerEnd;
  while (spaceEnd < line.length && line[spaceEnd] === ' ') spaceEnd++;
  if (spaceEnd === line.length) {
    return { firstPrefix: line, contIndent: markerEnd + 1, body: '' };
  }
  // Per CommonMark, >= 5 spaces after the bullet starts an indented code block:
  // only 1 space belongs to the list marker; the remaining spaces stay in the body.
  const spacesAfter = spaceEnd - markerEnd;
  const consumed = spacesAfter >= 5 ? markerEnd + 1 : spaceEnd;
  return {
    firstPrefix: line.slice(0, consumed),
    contIndent: consumed,
    body: line.slice(consumed),
  };
}

function stripLeadingIndent(line: string, maxSpaces: number): string {
  let i = 0;
  while (i < line.length && i < maxSpaces && line[i] === ' ') i++;
  return line.slice(i);
}

interface TokenRewriter {
  shouldInspect(text: string): boolean;
  insertSpaceBeforeTable?: boolean;
  rewriteTable(raw: string): string;
  rewriteHtmlBlock(raw: string): string;
  rewriteInlineBlock(raw: string, tokens: readonly MarkdownToken[] | undefined): string;
  rewriteDef?(raw: string): string;
}

function rewriteTokenList(
  raw: string,
  tokens: readonly MarkdownToken[],
  rewriter: TokenRewriter,
): string | null {
  let cursor = 0;
  let out = '';
  let prevType: string | undefined;

  for (const token of tokens) {
    const tokenRaw = token.raw;
    if (!tokenRaw) {
      prevType = token.type;
      continue;
    }
    const start = raw.indexOf(tokenRaw, cursor);
    if (start < 0) return null;
    const gap = raw.slice(cursor, start);
    out += gap;
    if (
      rewriter.insertSpaceBeforeTable &&
      token.type === 'table' &&
      prevType !== undefined &&
      prevType !== 'space' &&
      !out.endsWith('\n\n')
    ) {
      out += out.endsWith('\n') ? '\n' : '\n\n';
    }
    out += rewriteBlockToken(token, rewriter);
    cursor = start + tokenRaw.length;
    prevType = token.type;
  }

  return out + raw.slice(cursor);
}

function rewriteBlockquoteToken(token: MarkdownToken, rewriter: TokenRewriter): string {
  const raw = token.raw ?? '';
  if (!token.tokens?.length || !rewriter.shouldInspect(raw)) return raw;
  const { body, trailing } = splitTrailingNewlines(raw);
  const lines = body.split('\n');
  let defaultPrefix = '> ';
  const innerLines: string[] = [];
  for (const line of lines) {
    const parts = stripBlockquoteMarker(line);
    if (parts.prefix.includes('>') && defaultPrefix === '> ' && parts.prefix.trimEnd().endsWith('>')) {
      defaultPrefix = parts.prefix.endsWith(' ') ? parts.prefix : `${parts.prefix} `;
    }
    innerLines.push(parts.body);
  }
  const inner = innerLines.join('\n');
  const rewritten = rewriteTokenList(inner, token.tokens, rewriter);
  if (rewritten === null || rewritten === inner) return raw;
  const emptyPrefix = defaultPrefix.trimEnd();
  const rewrapped = rewritten
    .split('\n')
    .map((line) => (line.length === 0 ? emptyPrefix : `${defaultPrefix}${line}`))
    .join('\n');
  return rewrapped + trailing;
}

function rewriteListItemToken(token: MarkdownToken, rewriter: TokenRewriter): string {
  const raw = token.raw ?? '';
  if (!token.tokens?.length || !rewriter.shouldInspect(raw)) return raw;
  const { body, trailing } = splitTrailingNewlines(raw);
  const lines = body.split('\n');
  const first = parseListItemFirstLine(lines[0] ?? '');
  if (!first) return raw;
  let contIndent = first.contIndent;
  if (first.body === '' && lines.length > 1) {
    const firstNonBlank = lines.slice(1).find((line) => line.trim().length > 0);
    if (firstNonBlank) {
      let spaces = 0;
      while (spaces < firstNonBlank.length && firstNonBlank[spaces] === ' ') spaces++;
      if (spaces > 0) contIndent = spaces;
    }
  }
  const innerLines = [first.body, ...lines.slice(1).map((line) => stripLeadingIndent(line, contIndent))];
  const inner = innerLines.join('\n');
  const rewritten = rewriteTokenList(inner, token.tokens, rewriter);
  if (rewritten === null || rewritten === inner) return raw;
  const contPrefix = ' '.repeat(contIndent);
  const outLines = rewritten.split('\n');
  const rewrapped = outLines
    .map((line, index) => {
      if (index === 0) return `${first.firstPrefix}${line}`;
      return line.length === 0 ? '' : `${contPrefix}${line}`;
    })
    .join('\n');
  return rewrapped + trailing;
}

function rewriteBlockToken(token: MarkdownToken, rewriter: TokenRewriter): string {
  const raw = token.raw ?? '';
  if (!raw || token.type === 'code' || token.type === 'codespan' || token.type === 'space' || token.type === 'hr' || token.type === 'checkbox') {
    return raw;
  }
  if (!rewriter.shouldInspect(raw)) return raw;
  if (token.type === 'def') return rewriter.rewriteDef ? rewriter.rewriteDef(raw) : raw;
  if (token.type === 'table') return rewriter.rewriteTable(raw);
  if (token.type === 'blockquote') return rewriteBlockquoteToken(token, rewriter);
  if (token.type === 'list') {
    if (!token.items?.length) return raw;
    return rewriteTokenList(raw, token.items, rewriter) ?? raw;
  }
  if (token.type === 'list_item') return rewriteListItemToken(token, rewriter);
  if (token.type === 'html') return rewriter.rewriteHtmlBlock(raw);
  if (token.type === 'paragraph' || token.type === 'text' || token.type === 'heading') {
    return rewriter.rewriteInlineBlock(raw, token.tokens);
  }
  return raw;
}

function rewriteMarkdownDocument(text: string, rewriter: TokenRewriter): string {
  if (!text || !rewriter.shouldInspect(text)) return text;
  const normalizedInput = text.includes('\r') ? text.replace(/\r\n?/g, '\n') : text;
  const tokens = marked.lexer(normalizedInput, { gfm: true }) as MarkdownToken[];
  const rewritten = rewriteTokenList(normalizedInput, tokens, rewriter);
  if (rewritten === null || rewritten === normalizedInput) return text;
  return rewritten;
}

const BOLD_PUNCTUATION_REWRITER: TokenRewriter = {
  shouldInspect: (text) => text.includes('**'),
  rewriteTable: (raw) =>
    raw
      .split('\n')
      .map((line) =>
        isTableDelimiterRow(line) || !line.includes('**')
          ? line
          : mapOutsideInlineCode(line, moveTrailingBoldPunctuation),
      )
      .join('\n'),
  rewriteHtmlBlock: (raw) => raw,
  rewriteInlineBlock: (raw, tokens) => {
    const segments = splitByMarkedCodeSpans(raw, tokens);
    if (!segments) return raw;
    return segments
      .map((seg) =>
        seg.kind === 'code' || !seg.value.includes('**')
          ? seg.value
          : moveTrailingBoldPunctuation(seg.value),
      )
      .join('');
  },
};

function normalizeBoldPunctuation(text: string): string {
  return rewriteMarkdownDocument(text, BOLD_PUNCTUATION_REWRITER);
}

function insertBlankLineBeforeGluedTableInHtmlBlock(raw: string): string {
  // Never split inside raw preformatted/script/style HTML blocks.
  const trimmedStart = raw.trimStart();
  if (trimmedStart[0] === '<') {
    const tagHead = trimmedStart.slice(1, 8).toLowerCase();
    if (
      /^(?:pre|script|style)(?:[\s>/]|$)/.test(tagHead)
    ) {
      return raw;
    }
  }
  const lines = raw.split('\n');
  const out: string[] = [];
  let changed = false;
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i]!;
    const next = lines[i + 1];
    if (
      line.includes('|') &&
      next !== undefined &&
      next.includes('|') &&
      isTableDelimiterRow(next)
    ) {
      const prevEmitted = out.length > 0 ? out[out.length - 1]! : undefined;
      if (
        prevEmitted !== undefined &&
        prevEmitted.trim() !== '' &&
        !prevEmitted.includes('|')
      ) {
        out.push('');
        changed = true;
      }
    }
    out.push(line);
  }
  return changed ? out.join('\n') : raw;
}

const TABLE_SPACING_REWRITER: TokenRewriter = {
  shouldInspect: (text) => text.includes('|') && text.includes('-'),
  insertSpaceBeforeTable: true,
  rewriteTable: (raw) => raw,
  rewriteHtmlBlock: insertBlankLineBeforeGluedTableInHtmlBlock,
  rewriteInlineBlock: (raw) => raw,
};

function normalizeTableSpacing(text: string): string {
  if (typeof text !== 'string') return '';
  return rewriteMarkdownDocument(text, TABLE_SPACING_REWRITER);
}

function wrapInlineMarkdown(inner: string, marker: string): string | null {
  const trimmed = inner.trim();
  if (!trimmed) return null;
  const leading = inner.slice(0, inner.length - inner.trimStart().length);
  const trailing = inner.slice(inner.trimEnd().length);
  return `${leading}${marker}${trimmed}${marker}${trailing}`;
}

function normalizeSimpleInlineHtml(segment: string): string {
  if (!segment.includes('<')) return segment;
  return segment
    .replace(/<(?:b|strong)>([^<>*\n]+)<\/(?:b|strong)>/gi, (m, inner: string) => wrapInlineMarkdown(inner, '**') ?? m)
    .replace(/<(?:i|em)>([^<>*\n]+)<\/(?:i|em)>/gi, (m, inner: string) => wrapInlineMarkdown(inner, '*') ?? m)
    .replace(/<(?:s|del)>([^<>~\n]+)<\/(?:s|del)>/gi, (m, inner: string) => wrapInlineMarkdown(inner, '~~') ?? m)
    .replace(/<code>([^<>`\n]+)<\/code>/gi, (m, inner: string) => (inner.length > 0 ? `\`${inner}\`` : m));
}

function splitTableCells(body: string): string[] {
  const cells: string[] = [];
  let current = '';
  for (const seg of splitInlineCode(body)) {
    if (seg.kind === 'code') {
      current += seg.value;
      continue;
    }
    const text = seg.value;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i]!;
      if (ch === '\\' && i + 1 < text.length && text[i + 1] === '|') {
        current += '\\|';
        i++;
        continue;
      }
      if (ch === '|') {
        cells.push(current);
        current = '';
        continue;
      }
      current += ch;
    }
  }
  cells.push(current);
  return cells;
}

interface BrRun {
  start: number;
  end: number;
  count: number;
  hadLeadingSpace: boolean;
  hadTrailingSpace: boolean;
}

/**
 * Linear-time scanner for `<br>` / `<br/>` / `<br />` runs separated only by
 * horizontal whitespace. Matches ASCII tag letters directly on `text` without
 * case-folding the whole string so Unicode characters whose lowercase expands
 * in UTF-16 length (such as `İ`, U+0130) never shift slice offsets.
 */
function findBrRuns(text: string): BrRun[] {
  const runs: BrRun[] = [];
  let i = 0;
  while (i < text.length) {
    const tagStart = text.indexOf('<', i);
    if (tagStart === -1) break;
    if (
      !isAsciiLetter(text[tagStart + 1], 'b', 'B') ||
      !isAsciiLetter(text[tagStart + 2], 'r', 'R')
    ) {
      i = tagStart + 1;
      continue;
    }
    let p = tagStart + 3;
    while (p < text.length && isHorizSpace(text[p])) p++;
    if (text[p] === '/') p++;
    if (text[p] !== '>') {
      i = tagStart + 3;
      continue;
    }
    const tagEnd = p + 1;
    let start = tagStart;
    while (start > 0 && isHorizSpace(text[start - 1])) start--;
    let end = tagEnd;
    while (end < text.length && isHorizSpace(text[end])) end++;
    const prev = runs[runs.length - 1];
    if (prev && start <= prev.end) {
      prev.end = end;
      prev.count += 1;
      prev.hadTrailingSpace = end > tagEnd;
    } else {
      runs.push({
        start,
        end,
        count: 1,
        hadLeadingSpace: start < tagStart,
        hadTrailingSpace: end > tagEnd,
      });
    }
    i = tagEnd;
  }
  return runs;
}

function isStandaloneHr(body: string): boolean {
  const trimmed = body.trim();
  if (trimmed.length < 4 || trimmed[0] !== '<' || trimmed[trimmed.length - 1] !== '>') return false;
  if (!isAsciiLetter(trimmed[1], 'h', 'H') || !isAsciiLetter(trimmed[2], 'r', 'R')) return false;
  let inner = trimmed.slice(3, -1).trim();
  if (inner.endsWith('/')) inner = inner.slice(0, -1).trim();
  return inner.length === 0;
}

function normalizeTableCellHtml(cell: string): string {
  if (!cell.includes('<')) return cell;
  const formatted = mapOutsideInlineCode(cell, normalizeSimpleInlineHtml);
  const segments = splitInlineCode(formatted);
  let out = '';
  for (let s = 0; s < segments.length; s++) {
    const seg = segments[s]!;
    if (seg.kind === 'code') {
      out += seg.value;
      continue;
    }
    const runs = findBrRuns(seg.value);
    if (!runs.length) {
      out += seg.value;
      continue;
    }
    const afterSegments = segments.slice(s + 1).map((item) => item.value).join('');
    let cursor = 0;
    for (const run of runs) {
      out += seg.value.slice(cursor, run.start);
      const remaining = seg.value.slice(run.end) + afterSegments;
      const hasBefore = out.trim().length > 0;
      const hasAfter = remaining.trim().length > 0;
      if (hasBefore && hasAfter) {
        const lastChar = out.trimEnd().slice(-1);
        if (/[；，。！？：·]/.test(lastChar)) {
          // CJK punctuation already separates phrases cleanly.
        } else if (/[;,!?.:]/.test(lastChar)) {
          out += ' ';
        } else {
          out += '; ';
        }
      } else if (!hasBefore && hasAfter && run.hadLeadingSpace) {
        out += ' ';
      } else if (hasBefore && !hasAfter && run.hadTrailingSpace) {
        out += ' ';
      } else if (!hasBefore && !hasAfter && (run.hadLeadingSpace || run.hadTrailingSpace)) {
        out += ' ';
      }
      cursor = run.end;
    }
    out += seg.value.slice(cursor);
  }
  return out;
}

function normalizeProseSegments(segments: readonly InlineSegment[], hasFollowingLine: boolean): string {
  let out = '';
  for (let s = 0; s < segments.length; s++) {
    const seg = segments[s]!;
    if (seg.kind === 'code') {
      out += seg.value;
      continue;
    }
    const formatted = normalizeSimpleInlineHtml(seg.value);
    const lines = formatted.split('\n');
    const nextSegStartsOnSameLine =
      s + 1 < segments.length && !segments[s + 1]!.value.startsWith('\n');

    for (let li = 0; li < lines.length; li++) {
      if (li > 0) out += '\n';
      const line = lines[li]!;
      const runs = findBrRuns(line);
      if (!runs.length) {
        out += line;
        continue;
      }
      const isLastLineInSegment = li === lines.length - 1;
      const isLastLineInBlock = isLastLineInSegment && s === segments.length - 1 && !hasFollowingLine;
      const trailingSameLineCode = isLastLineInSegment && nextSegStartsOnSameLine;
      let cursor = 0;
      for (const run of runs) {
        out += line.slice(cursor, run.start);
        const remaining = line.slice(run.end);
        const hasAfterOnSameLine = remaining.trim().length > 0 || trailingSameLineCode;
        if (!hasAfterOnSameLine) {
          if (!isLastLineInBlock) {
            out += run.count >= 2 ? '\n' : '  ';
          }
        } else if (run.count >= 2) {
          out += '\n\n';
        } else {
          out += '  \n';
        }
        cursor = run.end;
      }
      out += line.slice(cursor);
    }
  }
  return out;
}

const STANDALONE_HR_REWRITER: TokenRewriter = {
  shouldInspect: (text) => text.includes('<'),
  rewriteTable: (raw) => raw,
  rewriteHtmlBlock: (raw) => {
    const { body, trailing } = splitTrailingNewlines(raw);
    const lines = body.split('\n');
    let changed = false;
    const out = lines.map((line) => {
      if (!isStandaloneHr(line)) return line;
      changed = true;
      const indentLen = line.length - line.trimStart().length;
      // Use `***` rather than `---` so a thematic break immediately after prose
      // is never parsed as a Setext heading underline.
      return `${line.slice(0, indentLen)}***`;
    });
    return changed ? out.join('\n') + trailing : raw;
  },
  rewriteInlineBlock: (raw) => raw,
};

const EXTENDED_MARKDOWN_HTML_REWRITER: TokenRewriter = {
  shouldInspect: (text) => text.includes('<'),
  rewriteTable: (raw) =>
    raw
      .split('\n')
      .map((line) =>
        isTableDelimiterRow(line) || !line.includes('<')
          ? line
          : splitTableCells(line).map(normalizeTableCellHtml).join('|'),
      )
      .join('\n'),
  rewriteHtmlBlock: (raw) => {
    const { body, trailing } = splitTrailingNewlines(raw);
    const lines = body.split('\n');
    const out = lines.map((line, idx) =>
      normalizeProseSegments(splitInlineCode(line), idx < lines.length - 1 || trailing.length > 0),
    );
    return out.join('\n') + trailing;
  },
  rewriteInlineBlock: (raw, tokens) => {
    const { body, trailing } = splitTrailingNewlines(raw);
    const segments = splitByMarkedCodeSpans(body, tokens);
    if (!segments) return raw;
    return normalizeProseSegments(segments, trailing.length > 0) + trailing;
  },
};

/**
 * Normalize common raw HTML tags that legacy Teams `markdown` rendered but
 * `extendedmarkdown` rejects or displays literally (`<br>`, `<hr>`, simple
 * inline `<b>`/`<strong>`/`<i>`/`<em>`/`<s>`/`<del>`/`<code>`). Uses `marked`'s
 * GFM lexer so fenced code blocks, indented code blocks, list/blockquote-nested
 * code blocks, multiline code spans, and `<at>` mentions are never modified.
 */
function normalizeExtendedMarkdownHtml(text: string): string {
  // Replace standalone `<hr>` first so lines immediately following `<hr>` (which
  // CommonMark otherwise absorbs into a Type-6 HTML block until the next blank
  // line) re-lex as their true Markdown blocks (blockquotes, code, tables, etc.).
  const withHr = rewriteMarkdownDocument(text, STANDALONE_HR_REWRITER);
  return rewriteMarkdownDocument(withHr, EXTENDED_MARKDOWN_HTML_REWRITER);
}

// Keep aligned with mention-render.ts MENTION_RE branch 8/9 (`<at>Name:GUID|MRI>`).
const MALFORMED_AT_HANDLE_RE =
  /^(?:[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}|(?:29|28|8):[A-Za-z0-9:_=+/.\\-]+)$/;

function isEscaped(text: string, index: number): boolean {
  let backslashes = 0;
  for (let p = index - 1; p >= 0 && text[p] === '\\'; p--) backslashes++;
  return (backslashes & 1) === 1;
}

function isAsciiDigit(ch: string | undefined): boolean {
  return ch !== undefined && ch >= '0' && ch <= '9';
}

function isAsciiAlphaNum(ch: string): boolean {
  return (
    (ch >= 'a' && ch <= 'z') ||
    (ch >= 'A' && ch <= 'Z') ||
    (ch >= '0' && ch <= '9')
  );
}

function isMathSpace(ch: string | undefined): boolean {
  return ch === ' ' || ch === '\t' || ch === '\n' || ch === '\r';
}

function findClosingDoubleDollar(text: string, start: number): number {
  let i = start;
  while (i + 1 < text.length) {
    const idx = text.indexOf('$$', i);
    if (idx === -1) return -1;
    if (!isEscaped(text, idx)) return idx;
    i = idx + 1;
  }
  return -1;
}

/**
 * Find the closing `$` for a KaTeX/Pandoc inline math span starting at `start`
 * (immediately after the opening `$`). Stops at newlines or any invalid
 * unescaped `$` so currency pairs like `$5 < $10` or `$100 to $200` never
 * swallow surrounding prose.
 */
function findClosingInlineDollar(text: string, start: number): number {
  for (let j = start; j < text.length; j++) {
    const ch = text[j]!;
    if (ch === '\n' || ch === '\r') return -1;
    if (ch !== '$' || isEscaped(text, j)) continue;
    if (
      j > start &&
      !isMathSpace(text[j - 1]) &&
      text[j + 1] !== '$' &&
      !isAsciiDigit(text[j + 1])
    ) {
      return j;
    }
    return -1;
  }
  return -1;
}

/**
 * Match a legitimate `<at>...</at>` mention (or the malformed-close
 * `<at>Name:GUID|MRI>` form accepted by `renderMentions`) starting at `start`.
 * Returns the exclusive end index, or `-1` when no valid mention starts there.
 */
function matchAtMentionEnd(text: string, start: number): number {
  if (!text.startsWith('<at>', start)) return -1;
  const contentStart = start + 4;
  for (let p = contentStart; p < text.length; p++) {
    const ch = text[p]!;
    if (ch === '\n' || ch === '\r') return -1;
    if (ch === '<') {
      if (p > contentStart && text.startsWith('</at>', p)) return p + 5;
      return -1;
    }
    if (ch === '>') {
      const inner = text.slice(contentStart, p);
      const colon = inner.indexOf(':');
      if (colon > 0 && MALFORMED_AT_HANDLE_RE.test(inner.slice(colon + 1))) {
        return p + 1;
      }
      return -1;
    }
  }
  return -1;
}

function encodeLinkDestination(dest: string): string {
  let out = '';
  for (let i = 0; i < dest.length; i++) {
    const ch = dest[i]!;
    if (ch === ' ') out += '%20';
    else if (ch === '\t') out += '%09';
    else if (ch === '(') out += '%28';
    else if (ch === ')') out += '%29';
    else if (ch === '<') out += '%3C';
    else if (ch === '>') out += '%3E';
    else out += ch;
  }
  return out;
}

function escapeMarkdownLinkLabel(label: string): string {
  let out = '';
  for (let i = 0; i < label.length; i++) {
    const ch = label[i]!;
    if (ch === '[' || ch === ']' || ch === '*' || ch === '`' || ch === '~' || ch === '\\') {
      out += `\\${ch}`;
    } else {
      out += ch;
    }
  }
  return out;
}

function isEmailLocalChar(ch: string): boolean {
  return (
    isAsciiAlphaNum(ch) ||
    ".!#$%&'*+/=?^_`{|}~-".includes(ch)
  );
}

function isAutolinkEmail(inner: string): boolean {
  const at = inner.indexOf('@');
  if (at <= 0 || at === inner.length - 1 || inner.indexOf('@', at + 1) !== -1) return false;
  for (let i = 0; i < at; i++) {
    if (!isEmailLocalChar(inner[i]!)) return false;
  }
  const labels = inner.slice(at + 1).split('.');
  if (labels.length < 2) return false;
  for (const label of labels) {
    if (label.length === 0 || label.length > 63) return false;
    if (!isAsciiAlphaNum(label[0]!) || !isAsciiAlphaNum(label[label.length - 1]!)) return false;
    for (let i = 1; i < label.length - 1; i++) {
      const ch = label[i]!;
      if (!isAsciiAlphaNum(ch) && ch !== '-') return false;
    }
  }
  return true;
}

function isAutolinkMailtoRest(rest: string): boolean {
  if (!rest) return false;
  const q = rest.indexOf('?');
  const addrPart = q === -1 ? rest : rest.slice(0, q);
  const queryPart = q === -1 ? undefined : rest.slice(q + 1);
  if (addrPart.length > 0) {
    if (!addrPart.split(',').every((addr) => isAutolinkEmail(addr))) return false;
  } else if (!queryPart) {
    return false;
  }
  return true;
}

function isAutolinkUrl(inner: string): boolean {
  const colon = inner.indexOf(':');
  if (colon <= 0) return false;
  let scheme = '';
  for (let i = 0; i < colon; i++) {
    const code = inner.charCodeAt(i);
    if (code >= 65 && code <= 90) scheme += String.fromCharCode(code + 32);
    else if (code >= 97 && code <= 122) scheme += inner[i]!;
    else return false;
  }
  const rest = inner.slice(colon + 1);
  if (scheme === 'http' || scheme === 'https' || scheme === 'ftp' || scheme === 'ftps') {
    return rest.startsWith('//') && rest.length > 2;
  }
  if (scheme === 'mailto') {
    return isAutolinkMailtoRest(rest);
  }
  return false;
}

/**
 * Rewrite CommonMark URL/email autolinks (`<https://...>`, `<user@example.com>`)
 * into equivalent Markdown links without `<...>` so Teams' HTML stripper
 * never mistakes them for invalid XML tag names.
 */
function matchAutolink(text: string, ltIndex: number): { end: number; replacement: string } | null {
  let gt = -1;
  for (let p = ltIndex + 1; p < text.length; p++) {
    const ch = text[p]!;
    if (ch === '>') {
      gt = p;
      break;
    }
    const code = ch.charCodeAt(0);
    if (ch === '<' || code <= 0x20 || code === 0x7f) return null;
  }
  if (gt <= ltIndex + 1) return null;
  const inner = text.slice(ltIndex + 1, gt);
  if (isAutolinkUrl(inner)) {
    return {
      end: gt + 1,
      replacement: `[${escapeMarkdownLinkLabel(inner)}](${encodeLinkDestination(inner)})`,
    };
  }
  if (isAutolinkEmail(inner)) {
    return {
      end: gt + 1,
      replacement: `[${inner}](mailto:${inner})`,
    };
  }
  return null;
}

/**
 * Skip CommonMark link whitespace (spaces, tabs, and at most one line ending —
 * never a blank line). Returns `-1` if a blank line is encountered.
 */
function skipLinkWhitespace(text: string, start: number): number {
  let i = start;
  let sawNewline = false;
  while (i < text.length) {
    const ch = text[i]!;
    if (ch === ' ' || ch === '\t') {
      i++;
      continue;
    }
    if (ch === '\n' || ch === '\r') {
      if (sawNewline) return -1;
      sawNewline = true;
      if (ch === '\r' && text[i + 1] === '\n') i += 2;
      else i++;
      continue;
    }
    break;
  }
  return i;
}

/**
 * Scan a CommonMark link title (`"..."`, `'...'`, or `(...)`) starting at
 * `start`, allowing backslash escapes and single line breaks while rejecting
 * blank lines and unescaped `(` inside parenthesized titles.
 */
function skipLinkTitle(text: string, start: number): number {
  const open = text[start];
  if (open !== '"' && open !== "'" && open !== '(') return -1;
  const close = open === '(' ? ')' : open;
  let p = start + 1;
  while (p < text.length) {
    const ch = text[p]!;
    if (ch === '\\' && p + 1 < text.length && text[p + 1] !== '\n' && text[p + 1] !== '\r') {
      p += 2;
      continue;
    }
    if (ch === close) return p + 1;
    if (open === '(' && ch === '(') return -1;
    if (ch === '\n' || ch === '\r') {
      let next = ch === '\r' && text[p + 1] === '\n' ? p + 2 : p + 1;
      while (next < text.length && isHorizSpace(text[next])) next++;
      if (text[next] === '\n' || text[next] === '\r') return -1;
      p = next;
      continue;
    }
    p++;
  }
  return -1;
}

/**
 * Unwrap an angle-bracketed inline link destination `](<dest>...)` starting at
 * `ltIndex` (the `<` after `](` and optional legal CommonMark link whitespace),
 * percent-encoding spaces and parentheses so the link stays valid without `<`.
 */
function matchAngleLinkDest(text: string, ltIndex: number): { end: number; encoded: string } | null {
  let gt = -1;
  for (let p = ltIndex + 1; p < text.length; p++) {
    const ch = text[p]!;
    if (ch === '\n' || ch === '\r') return null;
    if (ch === '\\' && p + 1 < text.length) {
      p++;
      continue;
    }
    if (ch === '<') return null;
    if (ch === '>') {
      gt = p;
      break;
    }
  }
  if (gt === -1) return null;
  const after = skipLinkWhitespace(text, gt + 1);
  if (after === -1) return null;
  if (text[after] !== ')') {
    if (after === gt + 1) return null;
    const titleEnd = skipLinkTitle(text, after);
    if (titleEnd === -1) return null;
    const closePos = skipLinkWhitespace(text, titleEnd);
    if (closePos === -1 || text[closePos] !== ')') return null;
  }
  return {
    end: gt + 1,
    encoded: encodeLinkDestination(text.slice(ltIndex + 1, gt)),
  };
}

/**
 * Escape non-`<at>` bare `<` characters to `&lt;` (and rewrite CommonMark
 * autolinks / angle-bracketed link destinations) inside a non-code Markdown
 * segment while keeping `$...$` and `$$...$$` math regions intact.
 *
 * Mitigates Teams `ExtendedMarkdownHtmlStripper` throwing `XPathException`
 * on unescaped `<` and leaking `PROTECTED_0..N` placeholders.
 */
function escapePlainMarkdownLessThan(text: string): string {
  if (!text.includes('<')) return text;
  let out = '';
  let i = 0;
  while (i < text.length) {
    const ch = text[i]!;

    if (ch === '$' && !isEscaped(text, i)) {
      if (text[i + 1] === '$') {
        const close = findClosingDoubleDollar(text, i + 2);
        if (close !== -1) {
          out += text.slice(i, close + 2);
          i = close + 2;
          continue;
        }
        out += '$$';
        i += 2;
        continue;
      }
      if (i + 1 < text.length && !isMathSpace(text[i + 1])) {
        const close = findClosingInlineDollar(text, i + 1);
        if (close !== -1) {
          out += text.slice(i, close + 1);
          i = close + 1;
          continue;
        }
      }
      out += ch;
      i++;
      continue;
    }

    if (ch === ']' && text[i + 1] === '(' && !isEscaped(text, i)) {
      const destStart = skipLinkWhitespace(text, i + 2);
      if (destStart !== -1 && text[destStart] === '<') {
        const dest = matchAngleLinkDest(text, destStart);
        if (dest) {
          out += `${text.slice(i, destStart)}${dest.encoded}`;
          i = dest.end;
          continue;
        }
      }
    }

    if (ch === '<') {
      if (isEscaped(text, i)) {
        // CommonMark treats `\&` as literal `&`, so drop the backslash that
        // escaped `<` and emit `&lt;` instead of `\&lt;`.
        out = out.slice(0, -1) + '&lt;';
        i++;
        continue;
      }
      const atEnd = matchAtMentionEnd(text, i);
      if (atEnd !== -1) {
        out += text.slice(i, atEnd);
        i = atEnd;
        continue;
      }
      const autolink = matchAutolink(text, i);
      if (autolink) {
        out += autolink.replacement;
        i = autolink.end;
        continue;
      }
      out += '&lt;';
      i++;
      continue;
    }

    out += ch;
    i++;
  }
  return out;
}

function escapeSegmentsLessThan(segments: readonly InlineSegment[]): string {
  return segments
    .map((seg) => (seg.kind === 'code' ? seg.value : escapePlainMarkdownLessThan(seg.value)))
    .join('');
}

function rewriteLinkDefLessThan(raw: string): string {
  if (!raw.includes('<')) return raw;
  // Find the unescaped `]:` terminating the link label.
  let colonIdx = -1;
  for (let i = 0; i + 1 < raw.length; i++) {
    if (raw[i] === '\\') {
      i++;
      continue;
    }
    if (raw[i] === ']' && raw[i + 1] === ':') {
      colonIdx = i + 1;
      break;
    }
  }
  if (colonIdx === -1) return escapePlainMarkdownLessThan(raw);

  const labelPart = escapePlainMarkdownLessThan(raw.slice(0, colonIdx + 1));
  let p = colonIdx + 1;
  while (p < raw.length && isHorizSpace(raw[p])) p++;
  if (raw[p] === '\n') {
    p++;
    while (p < raw.length && isHorizSpace(raw[p])) p++;
  }
  const ws = raw.slice(colonIdx + 1, p);
  if (raw[p] === '<') {
    let gt = -1;
    for (let q = p + 1; q < raw.length; q++) {
      const ch = raw[q]!;
      if (ch === '\n' || ch === '\r') break;
      if (ch === '\\' && q + 1 < raw.length) {
        q++;
        continue;
      }
      if (ch === '<') break;
      if (ch === '>') {
        gt = q;
        break;
      }
    }
    if (gt !== -1) {
      const encoded = encodeLinkDestination(raw.slice(p + 1, gt));
      return labelPart + ws + encoded + escapePlainMarkdownLessThan(raw.slice(gt + 1));
    }
  }
  return labelPart + ws + escapePlainMarkdownLessThan(raw.slice(p));
}

const ESCAPE_EXTENDED_MARKDOWN_LT_REWRITER: TokenRewriter = {
  shouldInspect: (text) => text.includes('<'),
  rewriteTable: (raw) =>
    raw
      .split('\n')
      .map((line) =>
        isTableDelimiterRow(line) || !line.includes('<')
          ? line
          : splitTableCells(line)
              .map((cell) => (cell.includes('<') ? escapeSegmentsLessThan(splitInlineCode(cell)) : cell))
              .join('|'),
      )
      .join('\n'),
  rewriteHtmlBlock: (raw) => {
    const { body, trailing } = splitTrailingNewlines(raw);
    return escapeSegmentsLessThan(splitInlineCode(body)) + trailing;
  },
  rewriteInlineBlock: (raw, tokens) => {
    const { body, trailing } = splitTrailingNewlines(raw);
    const segments = splitByMarkedCodeSpans(body, tokens) ?? splitInlineCode(body);
    return escapeSegmentsLessThan(segments) + trailing;
  },
  rewriteDef: rewriteLinkDefLessThan,
};

/**
 * Defensively escape bare `<` characters outside code blocks, inline code spans,
 * LaTeX math regions (`$...$` / `$$...$$`), and `<at>` mentions in
 * `extendedmarkdown` table replies so Teams' HTML stripper does not throw
 * `XPathException` and leak `PROTECTED_0..N` placeholders.
 */
function escapeExtendedMarkdownLessThan(text: string): string {
  return rewriteMarkdownDocument(text, ESCAPE_EXTENDED_MARKDOWN_LT_REWRITER);
}
