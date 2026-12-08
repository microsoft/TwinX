// P3 — XML response-envelope tests. `<reply>…</reply>` / `<silent/>` is the new
// escaping-free ALTERNATIVE to the JSON envelope; the JSON path stays fully
// working (back-compat). Covers the edge cases the owner flagged: <at> mentions,
// literal angle brackets / code fences, unterminated tags (no content loss),
// multiple envelopes, and precedence vs the JSON + prose-fallback paths.
//
// Dependency-free: Node's built-in runner against compiled dist/.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { parseAssistantMessages, parseAssistantMessage } from '../dist/agent/response-envelope.js';

const only = (raw) => { const r = parseAssistantMessages(raw); assert.equal(r.length, 1, `expected 1 envelope, got ${r.length}`); return r[0]; };

// ── XML envelope basics ──────────────────────────────────────────────────────

test('<reply>…</reply> parses to a send with verbatim markdown content', () => {
  const r = only('<reply>Hello **world** — here is a list:\n- a\n- b</reply>');
  assert.equal(r.envelope.type, 'send');
  assert.equal(r.envelope.content, 'Hello **world** — here is a list:\n- a\n- b');
  assert.equal(r.parseMode, 'envelope'); // NOT prose-fallback → never monologue-filtered
});

test('<silent/> and <silent></silent> parse to silent', () => {
  assert.equal(only('<silent/>').envelope.type, 'silent');
  assert.equal(only('<silent />').envelope.type, 'silent');
  assert.equal(only('<silent></silent>').envelope.type, 'silent');
});

test('capture metadata belongs only to a complete top-level envelope and never changes visible content', () => {
  const selected = only('<reply capture-wiki="true">A scoped decision.</reply><suggested-action>Next</suggested-action>');
  assert.equal(selected.captureWiki, true);
  assert.deepEqual(selected.envelope, { type: 'send', content: 'A scoped decision.', suggestions: ['Next'] });
  assert.equal(only('<silent capture-wiki="true"/>').captureWiki, true);
  for (const raw of [
    '<reply capture-wiki="false">Answer</reply>',
    '<reply>Literal <silent capture-wiki="true"/> example.</reply>',
    '<reply capture-wiki="true">truncated',
    '{"type":"send","content":"<silent capture-wiki=\\"true\\"/>"}',
    '<reply ref=\'capture-wiki="true"\'>Answer</reply>',
  ]) assert.equal(only(raw).captureWiki, undefined, raw);
});

test('empty <reply></reply> is treated as silent (no blank message)', () => {
  assert.equal(only('<reply></reply>').envelope.type, 'silent');
  assert.equal(only('<reply>   </reply>').envelope.type, 'silent');
});

test('multiple <reply> envelopes parse in order', () => {
  const r = parseAssistantMessages('<reply>first</reply>\n<reply>second</reply>');
  assert.equal(r.length, 2);
  assert.deepEqual(r.map((x) => x.envelope.content), ['first', 'second']);
});

test('mixed XML + JSON envelopes parse together in source order during rollout', () => {
  const r = parseAssistantMessages(
    '<reply>xml first</reply>{"type":"send","content":"json second"}<silent/>',
  );
  assert.deepEqual(
    r.map((x) => x.envelope.type === 'send' ? x.envelope.content : 'silent'),
    ['xml first', 'json second', 'silent'],
  );
});

test('JSON-looking content inside <reply> stays literal content, not a sibling envelope', () => {
  const content = 'Example: {"type":"send","content":"do not dispatch this"}';
  const r = only(`<reply>${content}</reply>`);
  assert.equal(r.envelope.content, content);
});

// ── back-compat: JSON envelope still works ───────────────────────────────────

test('JSON envelope still parses (fast path) — back-compat preserved', () => {
  const r = only('{"type":"send","content":"json still works"}');
  assert.equal(r.envelope.type, 'send');
  assert.equal(r.envelope.content, 'json still works');
});

test('multiple JSON envelopes still parse in order (back-compat)', () => {
  const r = parseAssistantMessages('{"type":"send","content":"a"}{"type":"send","content":"b"}');
  assert.equal(r.length, 2);
  assert.deepEqual(r.map((x) => x.envelope.content), ['a', 'b']);
});

test('JSON silent still parses (back-compat)', () => {
  assert.equal(only('{"type":"silent"}').envelope.type, 'silent');
});

// ── edge: <at> mentions must survive intact ──────────────────────────────────

test('<at>…</at> mentions inside <reply> are preserved verbatim', () => {
  const r = only('<reply>@<at>29:1FMEWnMC4x</at> thanks for the heads up</reply>');
  assert.equal(r.envelope.content, '@<at>29:1FMEWnMC4x</at> thanks for the heads up');
});

test('a bare-prose message that is ONLY an <at> mention is untouched (falls through to prose)', () => {
  const r = only('hey <at>29:1abc</at> please check this');
  assert.equal(r.envelope.type, 'send');
  assert.equal(r.envelope.content, 'hey <at>29:1abc</at> please check this');
  assert.equal(r.parseMode, 'prose-fallback'); // no envelope tag → unchanged behavior
});

// ── edge: literal angle brackets / code fences inside content ────────────────

test('literal < > and generics inside <reply> survive', () => {
  const r = only('<reply>Use `Array<T>` and note a < b when x > y.</reply>');
  assert.equal(r.envelope.content, 'Use `Array<T>` and note a < b when x > y.');
});

test('a code fence containing XML inside <reply> is captured whole', () => {
  const inner = 'Here is XML:\n```xml\n<foo bar="1"><baz/></foo>\n```\nDone.';
  const r = only(`<reply>${inner}</reply>`);
  assert.equal(r.envelope.content, inner);
});

// ── edge: unterminated / truncated tags never lose content ───────────────────

test('a truncated <reply> (no closing tag) still delivers its content', () => {
  const r = only('<reply>partial answer that got cut off mid-stream');
  assert.equal(r.envelope.type, 'send');
  assert.equal(r.envelope.content, 'partial answer that got cut off mid-stream');
});

test('a complete <reply> followed by a truncated one rescues both', () => {
  const r = parseAssistantMessages('<reply>done A</reply>\n<reply>then B got cut');
  assert.equal(r.length, 2);
  assert.deepEqual(r.map((x) => x.envelope.content), ['done A', 'then B got cut']);
});

test('prose that merely MENTIONS <reply> is preserved whole (not parsed as an envelope)', () => {
  const raw = 'You can use the <reply> tag to wrap your answer.';
  const r = only(raw);
  assert.equal(r.envelope.type, 'send');
  assert.equal(r.envelope.content, raw, 'full text preserved — no content loss');
  assert.equal(r.parseMode, 'prose-fallback');
});

// ── precedence + prose-fallback unchanged ────────────────────────────────────

test('bare prose with no tags → prose-fallback (unchanged)', () => {
  const r = only('just a normal plain-text answer');
  assert.equal(r.envelope.type, 'send');
  assert.equal(r.parseMode, 'prose-fallback');
});

test('empty input → silent (unchanged)', () => {
  assert.equal(only('   ').envelope.type, 'silent');
});

test('parseAssistantMessage (singular) returns the first XML envelope', () => {
  const r = parseAssistantMessage('<reply>one</reply><reply>two</reply>');
  assert.equal(r.envelope.content, 'one');
});

test('whitespace around a single <reply> is tolerated', () => {
  const r = only('\n\n  <reply>trimmed</reply>  \n');
  assert.equal(r.envelope.content, 'trimmed');
});

// ── edge: envelope tags inside Markdown code spans & fences (#1535) ──────────

test('inline code spans quoting </reply>, <silent/>, and <suggested-action> do not split or drop content', () => {
  const inner = [
    '1. Sample: `<reply>done #1525...</reply>` and `<reply>...<suggested-action>...` in summary.',
    '2. Dedup: intercept `<reply>X</reply>` vs `X`, handle `<silent/>` and `deliverReply(\'<silent/>\')`.',
    '3. Prompt: keep `<reply>...</reply>` / `<silent/>` / `<suggested-action>` outside `task_complete`.',
    '4. Tail paragraph preserved intact.',
  ].join('\n\n');
  const raw = `<reply>${inner}</reply>\n<suggested-action>Apply Step 1 and Step 2</suggested-action>\n<suggested-action>Only Step 1</suggested-action>`;
  const r = only(raw);
  assert.equal(r.parseMode, 'envelope');
  assert.equal(r.envelope.type, 'send');
  assert.equal(r.envelope.content, inner);
  assert.deepEqual(r.envelope.suggestions, ['Apply Step 1 and Step 2', 'Only Step 1']);
});

test('multi-backtick inline spans and escaped backticks preserve verbatim envelope content', () => {
  const inner = 'Use `` `<reply>nested</reply>` `` and literal \\` before `</reply>` and `\\`.';
  const r = only(`<reply>${inner}</reply>`);
  assert.equal(r.envelope.content, inner);
});

test('fenced code blocks (backticks, nested fences, tildes, indented, and fence immediately before </reply>) stay intact', () => {
  const inner = [
    'Backtick fence:',
    '```xml',
    '<reply>inner</reply>',
    '',
    '<silent/>',
    '```',
    'Quad fence wrapping triple fence:',
    '````markdown',
    '```xml',
    '<reply>deep</reply>',
    '```',
    '````',
    'Tilde fence in list:',
    '  ~~~xml',
    '  <reply>tilde</reply>',
    '  ~~~',
    'Closing fence flush with tag:',
    '```',
    '</reply>',
    '```',
  ].join('\n');
  const raw = `<reply>${inner}</reply><suggested-action>Check \`worker.ts\`</suggested-action>`;
  const r = only(raw);
  assert.equal(r.envelope.content, inner);
  assert.deepEqual(r.envelope.suggestions, ['Check `worker.ts`']);
});

test('unmatched stray backtick inside <reply> does not prevent closing or merge across paragraphs', () => {
  const single = only('<reply>Stray ` backtick here.</reply>');
  assert.equal(single.envelope.content, 'Stray ` backtick here.');

  const multi = parseAssistantMessages('<reply>First stray ` here.</reply>\n\n<reply>Second stray ` here.</reply>');
  assert.equal(multi.length, 2);
  assert.deepEqual(multi.map((x) => x.envelope.content), ['First stray ` here.', 'Second stray ` here.']);
});

test('JSON object after a code-quoted </reply> inside <reply> stays literal content (offset alignment preserved)', () => {
  const inner = 'After `</reply>`, this JSON {"type":"send","content":"must not dispatch"} stays literal.';
  const r = only(`<reply>${inner}</reply>`);
  assert.equal(r.envelope.content, inner);
});

test('prose that only quotes envelope tags inside Markdown code stays prose-fallback whole', () => {
  for (const raw of [
    'Wrap output in `<reply>hello</reply>` or `<silent/>`.',
    '`code` <reply>not a truncated envelope at start',
  ]) {
    const r = only(raw);
    assert.equal(r.parseMode, 'prose-fallback', raw);
    assert.equal(r.envelope.content, raw, raw);
  }
});

test('truncated <reply> containing code-quoted </reply> rescues the full unmasked content', () => {
  const raw = '<reply>Partial explanation mentioning `</reply>` and `<silent/>` cut off mid-stream';
  const r = only(raw);
  assert.equal(r.parseMode, 'envelope');
  assert.equal(r.envelope.content, 'Partial explanation mentioning `</reply>` and `<silent/>` cut off mid-stream');
});

// ── edge: missing opening <reply> / orphan <suggested-action> (#1875) ────────

test('missing opening <reply> with closing </reply> and trailing <suggested-action> rescues send + suggestions (#1875)', () => {
  const body = '## Summary\n\nHere is the completed markdown answer with **formatting**.';
  const raw = `${body}</reply>\n<suggested-action>Check next step</suggested-action>\n<suggested-action>Run tests</suggested-action>\n<suggested-action>Third ignored</suggested-action>`;
  const r = only(raw);
  assert.equal(r.parseMode, 'envelope');
  assert.equal(r.envelope.type, 'send');
  assert.equal(r.envelope.content, body);
  assert.deepEqual(r.envelope.suggestions, ['Check next step', 'Run tests']);
  assert.equal(r.captureWiki, undefined);
});

test('missing opening <reply> with closing </reply> alone or with truncated <suggested-action> rescues clean send', () => {
  for (const raw of [
    'Answer without opening tag.</reply>',
    'Answer without opening tag.</reply>\n<suggested-action>cut off',
  ]) {
    const r = only(raw);
    assert.equal(r.parseMode, 'envelope', raw);
    assert.deepEqual(r.envelope, { type: 'send', content: 'Answer without opening tag.' }, raw);
  }
  const withOneComplete = only('Answer without opening tag.</reply>\n<suggested-action>Keep</suggested-action>\n<suggested-action>cut off');
  assert.equal(withOneComplete.parseMode, 'envelope');
  assert.deepEqual(withOneComplete.envelope, {
    type: 'send',
    content: 'Answer without opening tag.',
    suggestions: ['Keep'],
  });
});

test('missing opening <reply> preserves code-quoted </reply>, code fences, and literal JSON inside body', () => {
  const body = [
    'Avoid raw `</reply>` and JSON {"type":"send","content":"literal"} inside prose.',
    '```xml',
    '</reply>',
    '```',
  ].join('\n');
  const r = only(`${body}</reply>\n<suggested-action>Next</suggested-action>`);
  assert.equal(r.parseMode, 'envelope');
  assert.deepEqual(r.envelope, { type: 'send', content: body, suggestions: ['Next'] });
});

test('empty unmatched </reply> (with or without <suggested-action>) stays silent with no suggestions', () => {
  for (const raw of ['</reply>', '   </reply>\n<suggested-action>Do not attach</suggested-action>']) {
    const r = only(raw);
    assert.equal(r.parseMode, 'envelope', raw);
    assert.deepEqual(r.envelope, { type: 'silent' }, raw);
  }
});

test('truncated <reply> followed by trailing <suggested-action> rescues send + suggestions', () => {
  const r = only('<reply>Answer missing close tag\n<suggested-action>Follow up</suggested-action>');
  assert.equal(r.parseMode, 'envelope');
  assert.deepEqual(r.envelope, {
    type: 'send',
    content: 'Answer missing close tag',
    suggestions: ['Follow up'],
  });
});

test('pure prose followed by trailing <suggested-action> stays prose-fallback (not silent) with stripped markup (#1875)', () => {
  const r = only('Plain prose answer.\n<suggested-action>Option A</suggested-action>\n<suggested-action>Option B</suggested-action>');
  assert.equal(r.parseMode, 'prose-fallback');
  assert.deepEqual(r.envelope, {
    type: 'send',
    content: 'Plain prose answer.',
    suggestions: ['Option A', 'Option B'],
  });

  const withCutTail = only('Plain prose answer.\n<suggested-action>Option A</suggested-action>\n<suggested-action>cut off');
  assert.equal(withCutTail.parseMode, 'prose-fallback');
  assert.deepEqual(withCutTail.envelope, {
    type: 'send',
    content: 'Plain prose answer.',
    suggestions: ['Option A'],
  });

  const codeQuotedClose = only('Never emit `</reply>`\n<suggested-action>Next</suggested-action>');
  assert.equal(codeQuotedClose.parseMode, 'prose-fallback');
  assert.deepEqual(codeQuotedClose.envelope, {
    type: 'send',
    content: 'Never emit `</reply>`',
    suggestions: ['Next'],
  });
});

test('prose mentioning </reply> or <suggested-action> mid-sentence stays prose-fallback whole', () => {
  for (const raw of [
    'The parser stops at </reply> when reading XML.',
    'You can append <suggested-action>Next</suggested-action> after your reply.',
    '<suggested-action>Next</suggested-action> is how suggestions are formatted.',
    'The tag </reply> <suggested-action>Next</suggested-action> is how suggestions work.',
  ]) {
    const r = only(raw);
    assert.equal(r.parseMode, 'prose-fallback', raw);
    assert.deepEqual(r.envelope, { type: 'send', content: raw }, raw);
  }
});

test('monologue before real <silent/> or <reply> is still discarded even when mentioning </reply> or followed by <suggested-action>', () => {
  assert.deepEqual(only('Remember not to emit </reply>\n<silent/>'), {
    envelope: { type: 'silent' },
    parseMode: 'envelope',
  });
  assert.deepEqual(only('Nothing actionable to say.\n<silent/>\n<suggested-action>Ignored</suggested-action>'), {
    envelope: { type: 'silent' },
    parseMode: 'envelope',
  });
  assert.deepEqual(only('Thinking about </reply>\n<reply>Real answer</reply>'), {
    envelope: { type: 'send', content: 'Real answer' },
    parseMode: 'envelope',
  });
});

test('legacy JSON envelope followed by trailing <suggested-action> is not clobbered by orphan fallback', () => {
  const r = only('{"type":"send","content":"Legacy JSON"}\n<suggested-action>Next</suggested-action>');
  assert.equal(r.parseMode, 'repaired');
  assert.deepEqual(r.envelope, { type: 'send', content: 'Legacy JSON' });
});


