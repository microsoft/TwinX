import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const PACKAGE_ROOT = join(dirname(fileURLToPath(import.meta.url)), '..');
const prompt = readFileSync(
  join(PACKAGE_ROOT, 'agents', 'parts', 'response-format.md'),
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

test('response-format prompt documents Teams inline image limits and static-only GIF behavior', () => {
  assert.match(prompt, /animated GIFs render statically/i);
  assert.match(prompt, /1024×1024|1024x1024/);
  assert.match(prompt, /1 MB/);
});
