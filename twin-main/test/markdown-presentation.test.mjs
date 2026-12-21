// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';

const staticDir = join(import.meta.dirname, '..', 'dist', 'web', 'static');

test('renderMarkdownNodes renders headings, GFM tables, lists, blockquotes, HRs, and keeps unsafe markup inert', async () => {
  const { renderMarkdownNodes } = await import(pathToFileURL(join(staticDir, 'presentation.js')));
  const makeEl = (tag) => ({
    tag: tag.toLowerCase(),
    className: '',
    style: {},
    childNodes: [],
    appendChild(child) { this.childNodes.push(child); return child; },
    get textContent() { return this.childNodes.map((c) => c.textContent ?? '').join(''); },
    set textContent(v) { this.childNodes = [{ nodeType: 3, textContent: String(v) }]; },
  });
  const prevDoc = globalThis.document;
  globalThis.document = {
    createDocumentFragment: () => makeEl('#fragment'),
    createElement: makeEl,
    createTextNode: (text) => ({ nodeType: 3, textContent: String(text) }),
  };
  try {
    const md = [
      '### 1. Active workflows',
      '| Workflow ID | Status | Notes |',
      '| :--- | :---: | ---: |',
      '| `wf-1` | **running** | a \\| b [docs](https://example.test) [bad](javascript:alert(1)) |',
      '',
      '1. First item',
      '2. Second item',
      '',
      '> Quoted <script>x</script>',
      '',
      '---',
    ].join('\n');
    const frag = renderMarkdownNodes(md);
    const nodes = frag.childNodes;
    assert.deepEqual(nodes.map((n) => n.tag), ['h3', 'div', 'ol', 'blockquote', 'hr']);
    assert.equal(nodes[0].textContent, '1. Active workflows');

    const wrap = nodes[1];
    assert.equal(wrap.className, 'md-table-wrap');
    const table = wrap.childNodes[0];
    assert.equal(table.tag, 'table');
    assert.equal(table.className, 'md-table');
    const [thead, tbody] = table.childNodes;
    const headers = thead.childNodes[0].childNodes;
    assert.deepEqual(headers.map((th) => th.textContent), ['Workflow ID', 'Status', 'Notes']);
    assert.deepEqual(headers.map((th) => th.style.textAlign), ['left', 'center', 'right']);
    const cells = tbody.childNodes[0].childNodes;
    assert.equal(cells[0].childNodes[0].tag, 'code');
    assert.equal(cells[0].textContent, 'wf-1');
    assert.equal(cells[1].childNodes[0].tag, 'strong');
    assert.equal(cells[1].textContent, 'running');
    assert.ok(cells[2].textContent.includes('a | b'));
    const anchors = cells[2].childNodes.filter((c) => c.tag === 'a');
    assert.equal(anchors.length, 1);
    assert.equal(anchors[0].href, 'https://example.test');
    assert.ok(cells[2].textContent.includes('bad (javascript:alert(1))'));

    assert.equal(nodes[2].childNodes.length, 2);
    assert.equal(nodes[3].textContent, 'Quoted <script>x</script>');

    const edgeNodes = renderMarkdownNodes('### C#\n## Trailing ##\nfoo | bar\n---').childNodes;
    assert.deepEqual(edgeNodes.map((n) => n.tag), ['h3', 'h2', 'p', 'hr']);
    assert.equal(edgeNodes[0].textContent, 'C#');
    assert.equal(edgeNodes[1].textContent, 'Trailing');
    assert.equal(edgeNodes[2].textContent, 'foo | bar');

    const mixedHr = renderMarkdownNodes('-*-').childNodes;
    assert.equal(mixedHr[0].tag, 'p', 'mixed rule characters should stay a paragraph');

    const shortDashTable = renderMarkdownNodes('| A | B |\n| - | -- |\n| 1 | 2 |').childNodes;
    assert.equal(shortDashTable.length, 1);
    assert.equal(shortDashTable[0].className, 'md-table-wrap');

    const mismatchedTable = renderMarkdownNodes('| A | B |\n| --- |\n| 1 | 2 |').childNodes;
    assert.equal(mismatchedTable[0].tag, 'p');
  } finally {
    globalThis.document = prevDoc;
  }
});

test('app.js imports renderMarkdown from ./presentation.js for transcriptProps', async () => {
  const { renderMarkdown } = await import(pathToFileURL(join(staticDir, 'presentation.js')));
  assert.equal(typeof renderMarkdown, 'function');
  const appSource = readFileSync(join(staticDir, 'app.js'), 'utf8');
  assert.match(
    appSource,
    /import\s*\{[^}]*\brenderMarkdown\b[^}]*\}\s*from\s*['"]\.\/presentation\.js['"]/,
    'app.js must import renderMarkdown from ./presentation.js when passing it in transcriptProps',
  );
});
