// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { marked } from 'marked';
import { hasGfmTable, normalizeTeamsMarkdown, prepareTeamsMarkdown } from '../dist/agent/markdown-teams.js';

test('moves trailing punctuation out of bold when followed by text', () => {
  assert.equal(normalizeTeamsMarkdown('**原因：**页面本身'), '**原因**：页面本身');
  assert.equal(normalizeTeamsMarkdown('**Cause:**text'), '**Cause**:text');
  assert.equal(
    normalizeTeamsMarkdown('**位置：**点右上角，**修复：**新版本'),
    '**位置**：点右上角，**修复**：新版本',
  );
});

test('leaves already-renderable bold untouched', () => {
  for (const s of ['**原因：** 页面', '**原因**：页面', '前**加粗**后', '**A:**', '**完成。**\n下一行']) {
    assert.equal(normalizeTeamsMarkdown(s), s);
  }
});

test('does not touch code spans or fenced blocks', () => {
  const inline = '用 `**原因：**页面` 举例';
  assert.equal(normalizeTeamsMarkdown(inline), inline);
  const fenced = '```\n**原因：**页面\n```';
  assert.equal(normalizeTeamsMarkdown(fenced), fenced);
});

test('still inserts blank line before glued tables', () => {
  assert.equal(
    normalizeTeamsMarkdown('**QoS：**\n| a | b |\n|---|---|'),
    '**QoS：**\n\n| a | b |\n|---|---|',
  );
});

test('hasGfmTable distinguishes real GFM tables from code blocks and ordinary pipes', () => {
  assert.equal(hasGfmTable('| a | b |\n|---|---|\n| 1 | 2 |'), true);
  assert.equal(hasGfmTable('a | b\n:---|---:\n1 | 2'), true);
  assert.equal(hasGfmTable('> | a | b |\n> |---|---|\n> | 1 | 2 |'), true);
  assert.equal(hasGfmTable('- item\n\n  | a | b |\n  |---|---|\n  | 1 | 2 |'), true);
  assert.equal(hasGfmTable('foo | bar\nbaz | qux'), false);
  assert.equal(hasGfmTable('Budget is $100 to $200\nfoo | bar'), false);
  assert.equal(hasGfmTable('```markdown\n| a | b |\n|---|---|\n| 1 | 2 |\n```'), false);
  assert.equal(hasGfmTable('~~~\n| a | b |\n|---|---|\n| 1 | 2 |\n~~~'), false);
  assert.equal(hasGfmTable('    | a | b |\n    |---|---|\n    | 1 | 2 |'), false);
});

test('prepareTeamsMarkdown omits textFormat and keeps raw HTML untouched for non-table replies', () => {
  const input = 'Line 1<br>Line 2 and <b>bold</b> ($100 to $200)';
  assert.deepEqual(prepareTeamsMarkdown(input), { text: input });

  const fencedTable = 'Example:\n\n```markdown\n| A | B |\n|---|---|\n| x<br>y | z |\n```';
  assert.deepEqual(prepareTeamsMarkdown(fencedTable), { text: fencedTable });
});

test('prepareTeamsMarkdown sets extendedmarkdown and normalizes HTML for GFM table replies', () => {
  const input = [
    '**摘要：**结果',
    '| 文件 | 备注 | 代码 |',
    '| --- | --- | --- |',
    '| `a\\|b` | 第一行<br>第二行 | `<br>` |',
    '| c | 第一条；<br>第二条 | <b>原因：</b>页面<br/>后续 |',
    '| d | <br>仅一条<br> | Step 1;<br><br>Step 2 |',
    '',
    '说明<br>第二行',
    '<hr/>',
    '> 引用1<br>引用2',
    '',
    '```html',
    '<b>keep</b><br>',
    '```',
  ].join('\n');

  const prepared = prepareTeamsMarkdown(input);
  assert.equal(prepared.textFormat, 'extendedmarkdown');
  assert.equal(
    prepared.text,
    [
      '**摘要**：结果',
      '',
      '| 文件 | 备注 | 代码 |',
      '| --- | --- | --- |',
      '| `a\\|b` | 第一行; 第二行 | `<br>` |',
      '| c | 第一条；第二条 | **原因**：页面; 后续 |',
      '| d | 仅一条 | Step 1; Step 2 |',
      '',
      '说明  \n第二行',
      '***',
      '> 引用1  \n> 引用2',
      '',
      '```html',
      '<b>keep</b><br>',
      '```',
    ].join('\n'),
  );
});

test('prepareTeamsMarkdown preserves indented code blocks, list-bullet fences, and multiline code spans', () => {
  const input = [
    '| A | B |',
    '|---|---|',
    '| 1 | 2 |',
    '',
    '    a<br>b',
    '    **原因：**页面',
    '',
    '- ```html',
    '  <b>keep</b><br>',
    '  ```',
    '',
    '- item<br>next',
    '  ```html',
    '  <i>still literal</i><br>',
    '  ```',
    '',
    'Here is `multi',
    '<b>line</b><br>',
    '**原因：**页面` and <b>bold</b><br>after',
  ].join('\n');

  const prepared = prepareTeamsMarkdown(input);
  assert.equal(prepared.textFormat, 'extendedmarkdown');
  assert.equal(
    prepared.text,
    [
      '| A | B |',
      '|---|---|',
      '| 1 | 2 |',
      '',
      '    a<br>b',
      '    **原因：**页面',
      '',
      '- ```html',
      '  <b>keep</b><br>',
      '  ```',
      '',
      '- item  ',
      '  next',
      '  ```html',
      '  <i>still literal</i><br>',
      '  ```',
      '',
      'Here is `multi',
      '<b>line</b><br>',
      '**原因：**页面` and **bold**  ',
      'after',
    ].join('\n'),
  );
});

test('prepareTeamsMarkdown handles Unicode case-folding characters (U+0130 İ) before <br> without offset drift', () => {
  const input = [
    '| City | Note |',
    '|---|---|',
    '| İstanbul<br>Berlin | İ<BR />İzmir |',
    '',
    'İstanbul<br>Berlin',
  ].join('\n');

  const prepared = prepareTeamsMarkdown(input);
  assert.equal(prepared.textFormat, 'extendedmarkdown');
  assert.equal(
    prepared.text,
    [
      '| City | Note |',
      '|---|---|',
      '| İstanbul; Berlin | İ; İzmir |',
      '',
      'İstanbul  \nBerlin',
    ].join('\n'),
  );
});

test('prepareTeamsMarkdown turns standalone <hr> immediately after prose into *** thematic break, not Setext heading', () => {
  const input = [
    '| A | B |',
    '|---|---|',
    '| 1 | 2 |',
    '',
    'Summary',
    '<hr>',
    'Next',
  ].join('\n');

  const prepared = prepareTeamsMarkdown(input);
  assert.equal(prepared.textFormat, 'extendedmarkdown');
  assert.equal(
    prepared.text,
    [
      '| A | B |',
      '|---|---|',
      '| 1 | 2 |',
      '',
      'Summary',
      '***',
      'Next',
    ].join('\n'),
  );
});

test('prepareTeamsMarkdown recovers table boundary when <hr> or leading <br> immediately precedes the only table', () => {
  const afterHr = [
    'Summary',
    '<hr>',
    '|A|B|',
    '|---|---|',
    '|x|y|',
  ].join('\n');
  const preparedAfterHr = prepareTeamsMarkdown(afterHr);
  assert.equal(preparedAfterHr.textFormat, 'extendedmarkdown');
  assert.equal(hasGfmTable(preparedAfterHr.text), true);
  assert.equal(
    preparedAfterHr.text,
    [
      'Summary',
      '***',
      '',
      '|A|B|',
      '|---|---|',
      '|x|y|',
    ].join('\n'),
  );

  const afterLeadingBr = [
    '<br>',
    '|A|B|',
    '|---|---|',
    '|x|y|',
  ].join('\n');
  const preparedAfterBr = prepareTeamsMarkdown(afterLeadingBr);
  assert.equal(preparedAfterBr.textFormat, 'extendedmarkdown');
  assert.equal(hasGfmTable(preparedAfterBr.text), true);
  assert.equal(preparedAfterBr.text.includes('<br>'), false);

  // Indented code and non-table HTML controls stay untouched.
  const indentedControl = '    <hr>\n    |A|B|\n    |---|---|\n    |x|y|';
  assert.deepEqual(prepareTeamsMarkdown(indentedControl), { text: indentedControl });
  const nonTableHtmlControl = 'Summary\n<hr>\nNext';
  assert.deepEqual(prepareTeamsMarkdown(nonTableHtmlControl), { text: nonTableHtmlControl });
});

test('prepareTeamsMarkdown preserves <at> mentions, escaped pipes, and double-backtick code in tables', () => {
  const input = [
    '<at>Alice Example</at> 汇总：',
    '',
    '| Owner | Detail |',
    '|---|---|',
    '| <at>Alice Example</at><br>backup | ``a ` <br> b`` and a \\| b<br><i>note</i> <s>old</s> <code>x</code> |',
  ].join('\n');

  const prepared = prepareTeamsMarkdown(input);
  assert.equal(prepared.textFormat, 'extendedmarkdown');
  assert.equal(
    prepared.text,
    [
      '<at>Alice Example</at> 汇总：',
      '',
      '| Owner | Detail |',
      '|---|---|',
      '| <at>Alice Example</at>; backup | ``a ` <br> b`` and a \\| b; *note* ~~old~~ `x` |',
    ].join('\n'),
  );
});

test('prepareTeamsMarkdown escapes bare < and rewrites autolinks in extendedmarkdown table replies', () => {
  const input = [
    '# Report (n<30, <=5)',
    '',
    '| 日期 | 说明 | 字段 |',
    '|---|---|---|',
    '| 12/13 周日（周末，n<30） | n < 30, <100ms, x<0.5, a<b, <> | `peopleLookup` |',
    '| Escapes | n\\<30 / n\\\\<30 / n\\\\\\<30 / Array<string> | `a < b` |',
    '| Links | <https://example.com/a?x=1&y=2> and <user@example.com> | [doc](<https://example.com/a b> "a<b") |',
    '| Html & Bold | <b>ok</b> (n<30) and **x <**y and <div>raw</div> | `<code>` |',
    '',
    '> Quote: n<30 and <https://en.wikipedia.org/wiki/Foo_(bar)> and <mailto:dev@example.com>',
    '',
    '- List item: \\<https://example.com> and \\<at>Literal</at> and <at>unclosed and <at></at>',
    '',
    'See [ref] and `inline <tag>` plus existing n&lt;30 &amp; &#60;.',
    '',
    '[ref]: <https://example.com/my page> "title a<b"',
  ].join('\n');

  const prepared = prepareTeamsMarkdown(input);
  assert.equal(prepared.textFormat, 'extendedmarkdown');
  assert.equal(
    prepared.text,
    [
      '# Report (n&lt;30, &lt;=5)',
      '',
      '| 日期 | 说明 | 字段 |',
      '|---|---|---|',
      '| 12/13 周日（周末，n&lt;30） | n &lt; 30, &lt;100ms, x&lt;0.5, a&lt;b, &lt;> | `peopleLookup` |',
      '| Escapes | n&lt;30 / n\\\\&lt;30 / n\\\\&lt;30 / Array&lt;string> | `a < b` |',
      '| Links | [https://example.com/a?x=1&y=2](https://example.com/a?x=1&y=2) and [user@example.com](mailto:user@example.com) | [doc](https://example.com/a%20b "a&lt;b") |',
      '| Html & Bold | **ok** (n&lt;30) and **x &lt;**y and &lt;div>raw&lt;/div> | `<code>` |',
      '',
      '> Quote: n&lt;30 and [https://en.wikipedia.org/wiki/Foo_(bar)](https://en.wikipedia.org/wiki/Foo_%28bar%29) and [mailto:dev@example.com](mailto:dev@example.com)',
      '',
      '- List item: &lt;https://example.com> and &lt;at>Literal&lt;/at> and &lt;at>unclosed and &lt;at>&lt;/at>',
      '',
      'See [ref] and `inline <tag>` plus existing n&lt;30 &amp; &#60;.',
      '',
      '[ref]: https://example.com/my%20page "title a&lt;b"',
    ].join('\n'),
  );
  // Idempotent on re-preparation.
  assert.deepEqual(prepareTeamsMarkdown(prepared.text), prepared);
});

test('prepareTeamsMarkdown protects code, math, and <at> mentions while escaping currency comparisons', () => {
  const guid = '11111111-2222-4333-8444-555555555555';
  const input = [
    `<at>Alice Example</at> / <at>Alice Example:${guid}</at> / <at>Alice Example:${guid}>`,
    '',
    '| Budget | Formula | Code |',
    '|---|---|---|',
    '| $100 | n<30 and $a < b$ | `x<y` |',
    '| $200 | $5 < $10 and $5<$10 and $x = \\$5 < \\$10$ | ``a ` < b`` |',
    '',
    'Cost is $100 to $200 (n<30); also $5 < $10 and $c < d$ and \\$a < b\\$.',
    '',
    '$$',
    'f(x) < g(x)',
    '$$',
    '',
    '```ts',
    'const ok = n < 30 && a < b;',
    '```',
    '',
    '    const indented = n < 30;',
    '',
    'Multiline `span',
    'with n<30 inside` and n<30 outside.',
  ].join('\n');

  const prepared = prepareTeamsMarkdown(input);
  assert.equal(prepared.textFormat, 'extendedmarkdown');
  assert.equal(
    prepared.text,
    [
      `<at>Alice Example</at> / <at>Alice Example:${guid}</at> / <at>Alice Example:${guid}>`,
      '',
      '| Budget | Formula | Code |',
      '|---|---|---|',
      '| $100 | n&lt;30 and $a < b$ | `x<y` |',
      '| $200 | $5 &lt; $10 and $5&lt;$10 and $x = \\$5 < \\$10$ | ``a ` < b`` |',
      '',
      'Cost is $100 to $200 (n&lt;30); also $5 &lt; $10 and $c < d$ and \\$a &lt; b\\$.',
      '',
      '$$',
      'f(x) < g(x)',
      '$$',
      '',
      '```ts',
      'const ok = n < 30 && a < b;',
      '```',
      '',
      '    const indented = n < 30;',
      '',
      'Multiline `span',
      'with n<30 inside` and n&lt;30 outside.',
    ].join('\n'),
  );
  assert.deepEqual(prepareTeamsMarkdown(prepared.text), prepared);
});

test('prepareTeamsMarkdown leaves non-table replies with bare < and autolinks untouched', () => {
  const input = 'Check n<30, n < 30, <=5, n\\<30, <https://example.com>, <user@example.com>, $a < b$, and `code`.';
  assert.deepEqual(prepareTeamsMarkdown(input), { text: input });
  // Bold punctuation normalization preserves trailing HTML entities intact rather than splitting `&amp;`.
  assert.equal(normalizeTeamsMarkdown('**A &amp;**B'), '**A &amp;**B');
});

test('prepareTeamsMarkdown handles escaped table backticks, mailto query params, and multiline angle-bracket links', () => {
  const input = [
    '|a|b|',
    '|---|---|',
    '|`x`|\\` n<30 \\`|',
    '|`y`|<mailto:a@example.com?subject=Hello>|',
    '|`z`|<mailto:a@example.com,b@example.com?subject=Hi&cc=c@example.com&body=a%20b> / <mailto:?subject=Ping>|',
    '|`esc`|\\\\`keep<1` / \\``keep<2` / \\` n<40 `|',
    '|`star`|<https://example.com/a*b*c>|',
    '',
    '[docs](<https://example.org/page>',
    ' "Title")',
    '',
    '[multi](',
    '  <https://example.org/a b>',
    '  \'Title <1>\'',
    ')',
    '',
    '[paren](<https://example.org/p>',
    '  (Paren title))',
  ].join('\n');

  const prepared = prepareTeamsMarkdown(input);
  assert.equal(prepared.textFormat, 'extendedmarkdown');
  assert.equal(
    prepared.text,
    [
      '|a|b|',
      '|---|---|',
      '|`x`|\\` n&lt;30 \\`|',
      '|`y`|[mailto:a@example.com?subject=Hello](mailto:a@example.com?subject=Hello)|',
      '|`z`|[mailto:a@example.com,b@example.com?subject=Hi&cc=c@example.com&body=a%20b](mailto:a@example.com,b@example.com?subject=Hi&cc=c@example.com&body=a%20b) / [mailto:?subject=Ping](mailto:?subject=Ping)|',
      '|`esc`|\\\\`keep<1` / \\``keep<2` / \\` n&lt;40 `|',
      '|`star`|[https://example.com/a\\*b\\*c](https://example.com/a*b*c)|',
      '',
      '[docs](https://example.org/page',
      ' "Title")',
      '',
      '[multi](',
      '  https://example.org/a%20b',
      '  \'Title &lt;1>\'',
      ')',
      '',
      '[paren](https://example.org/p',
      '  (Paren title))',
    ].join('\n'),
  );
  assert.deepEqual(prepareTeamsMarkdown(prepared.text), prepared);

  const html = marked.parse(prepared.text, { gfm: true });
  assert.ok(html.includes('<td><code>x</code></td>\n<td>` n&lt;30 `</td>'));
  assert.ok(html.includes('href="mailto:a@example.com?subject=Hello"'));
  assert.ok(html.includes('href="mailto:a@example.com,b@example.com?subject=Hi&amp;cc=c@example.com&amp;body=a%20b"')
    || html.includes('href="mailto:a@example.com,b@example.com?subject=Hi&cc=c@example.com&body=a%20b"'));
  assert.ok(html.includes('href="mailto:?subject=Ping"'));
  assert.ok(html.includes('<code>keep&lt;1</code>'));
  assert.ok(html.includes('<code>keep&lt;2</code>'));
  assert.ok(html.includes('href="https://example.com/a*b*c">https://example.com/a*b*c</a>'));
  assert.ok(html.includes('<a href="https://example.org/page" title="Title">docs</a>'));
  assert.ok(html.includes('<a href="https://example.org/a%20b" title="Title &lt;1&gt;">multi</a>'));
  assert.ok(html.includes('<a href="https://example.org/p" title="Paren title">paren</a>'));
});