// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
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