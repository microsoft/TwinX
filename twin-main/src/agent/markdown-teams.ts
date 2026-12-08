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
// `normalizeTeamsMarkdown` is applied at the single `buildActivity` choke point
// so it covers send + edit(full) + edit(patch), and only touches string
// (markdown) content — never Adaptive Cards.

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

function looksLikeTableRow(line: string): boolean {
  return line.includes('|');
}

/**
 * Insert the blank line GFM/Teams needs before a table header row when a
 * non-blank, non-table line sits directly above it. Idempotent: a table that
 * already has its blank line is left untouched. Lines inside fenced code blocks
 * (``` / ~~~) are never modified.
 */
export function normalizeTeamsMarkdown(text: string): string {
  if (typeof text !== 'string') return '';
  return normalizeTableSpacing(normalizeBoldPunctuation(text));
}

// CommonMark only closes `**` when it is right-flanking: a closer preceded by
// punctuation must be followed by whitespace or punctuation. CJK prose such as
// `**原因：**页面` therefore renders literal asterisks in Teams. Moving the
// trailing punctuation outside the strong span (`**原因**：页面`) renders bold.
const BOLD_TRAILING_PUNCT_RE =
  /\*\*([^*\n]*?[^\s*\p{P}\p{S}])([\p{P}\p{S}]+)\*\*(?=[^\s\p{P}\p{S}])/gu;

function normalizeBoldPunctuation(text: string): string {
  if (!text.includes('**')) return text;
  let inFence = false;
  return text
    .split('\n')
    .map((line) => {
      if (/^\s*(```|~~~)/.test(line)) {
        inFence = !inFence;
        return line;
      }
      if (inFence || !line.includes('**')) return line;
      // Leave inline code spans untouched.
      return line
        .split(/(`+[^`]*`+)/)
        .map((part, i) => (i % 2 === 1 ? part : part.replace(BOLD_TRAILING_PUNCT_RE, '**$1**$2')))
        .join('');
    })
    .join('\n');
}

function normalizeTableSpacing(text: string): string {
  if (typeof text !== 'string') return '';
  // Fast path: a table requires a delimiter row, which always contains a pipe.
  if (!text.includes('|')) return text;

  const lines = text.split('\n');
  const out: string[] = [];
  let inFence = false;

  for (let i = 0; i < lines.length; i++) {
    const line = lines[i]!;
    const isFenceToggle = /^\s*(```|~~~)/.test(line);
    if (isFenceToggle) inFence = !inFence;

    // Candidate header row: this line has a pipe AND the next line is a table
    // delimiter row. If the previously emitted line is non-blank and not itself
    // a table row, the table is "glued" to preceding prose — insert a blank.
    if (!inFence && !isFenceToggle && looksLikeTableRow(line)) {
      const next = lines[i + 1];
      if (next !== undefined && looksLikeTableRow(next) && isTableDelimiterRow(next)) {
        const prevEmitted = out.length > 0 ? out[out.length - 1]! : undefined;
        if (
          prevEmitted !== undefined &&
          prevEmitted.trim() !== '' &&
          !looksLikeTableRow(prevEmitted)
        ) {
          out.push('');
        }
      }
    }

    out.push(line);
  }

  return out.join('\n');
}
