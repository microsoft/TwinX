// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { composeMainPrompt, loadMainAgent, loadPart } from '../dist/agent-files/index.js';

const PACKAGE_ROOT = join(dirname(fileURLToPath(import.meta.url)), '..');
const prompt = readFileSync(
  join(PACKAGE_ROOT, 'agents', 'parts', 'response-format.md'),
  'utf8',
);
const editPrompt = readFileSync(
  join(PACKAGE_ROOT, 'agents', 'parts', 'response-format-edit.md'),
  'utf8',
);

test('response-format prompt teaches one canonical tagged-output contract', () => {
  assert.match(prompt, /Always wrap every user-visible message in a \*\*`<reply>` tag\*\*/);
  assert.match(prompt, /Everything the user should see MUST be inside a `<reply>`/);
  assert.match(prompt, /<silent\/>/);
  assert.match(prompt, /`task_complete\.summary`/);
  assert.doesNotMatch(prompt, /\bJSON\b/i);
  assert.doesNotMatch(prompt, /plain[- ]text block|bare text|without a tag|no tag/i);
});

test('response-format-edit prompt aligns with XML <reply>/<edit> contract without legacy JSON or phantom history markers', () => {
  assert.match(editPrompt, /<reply ref="/);
  assert.match(editPrompt, /<edit ref="/);
  assert.match(editPrompt, /mode="patch"/);
  assert.match(editPrompt, /<find>[\s\S]*<\/find>/);
  assert.match(editPrompt, /<replace>[\s\S]*<\/replace>/);
  assert.doesNotMatch(editPrompt, /\bjsonc?\b/i);
  assert.doesNotMatch(editPrompt, /"type"\s*:\s*"(?:send|edit)"/);
  assert.doesNotMatch(editPrompt, /\[bot ref=/);
  assert.doesNotMatch(editPrompt, /Adaptive\s+Card/i);
});

test('composed prompt with responseFormatEditPart enabled stays XML-only and leaves default-off path unchanged', () => {
  const baseInput = {
    mainDef: loadMainAgent('default'),
    subRegistry: [],
    ownerUpn: 'owner@example.com',
    ownerAadId: 'owner-oid',
    twinCtxPart: loadPart('twin-ctx'),
    accessControlPart: loadPart('access-control'),
    responseFormatPart: loadPart('response-format'),
  };
  const off = composeMainPrompt(baseInput);
  assert.ok(!off.sections.some((s) => s.id === 'response-format-edit'));

  const on = composeMainPrompt({ ...baseInput, responseFormatEditPart: loadPart('response-format-edit') });
  const ids = on.sections.map((s) => s.id);
  assert.equal(ids.indexOf('response-format-edit'), ids.indexOf('response-format') + 1);
  const formatAndEdit = on.sections
    .filter((s) => s.id === 'response-format' || s.id === 'response-format-edit')
    .map((s) => s.body)
    .join('\n\n');
  assert.doesNotMatch(formatAndEdit, /\bjsonc?\b/i);
  assert.doesNotMatch(formatAndEdit, /"type"\s*:\s*"(?:send|edit)"/);
  assert.doesNotMatch(formatAndEdit, /\[bot ref=/);
});

test('response-format prompt documents Teams inline image limits and static-only GIF behavior', () => {
  assert.match(prompt, /animated GIFs render statically/i);
  assert.match(prompt, /1024×1024|1024x1024/);
  assert.match(prompt, /1 MB/);
});
