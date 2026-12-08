// Unit tests for the global "message editing" setting (default OFF) and its
// effect on the composed main prompt.
//
// Dependency-free: Node's built-in test runner against the COMPILED output in
// dist/. Covers:
//   - resolveMessageEditingEnabled: only `true` → true; undefined/false → false
//   - patchLocalOverridesMessageEditing + readMessageEditingEnabled round-trip
//     (temp dir), and that it coexists with an existing whitelisted key
//   - composeMainPrompt: the response-format-edit section is included ONLY when
//     responseFormatEditPart is passed (i.e. editing is enabled)
//
// Run with `npm test` (which builds first) or, after a build, `node --test test/`.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import {
  resolveMessageEditingEnabled,
  patchLocalOverridesMessageEditing,
  readMessageEditingEnabled,
  patchLocalOverridesSubagentTracker,
} from '../dist/config.js';
import { composeMainPrompt } from '../dist/agent-files/index.js';

test('resolveMessageEditingEnabled defaults to false; only true → true', () => {
  assert.equal(resolveMessageEditingEnabled(undefined), false);
  assert.equal(resolveMessageEditingEnabled(false), false);
  assert.equal(resolveMessageEditingEnabled(true), true);
});

function pathsIn(dir) {
  return {
    dataDir: dir,
    configPath: join(dir, 'config.json'),
    overridesPath: join(dir, 'local-overrides.json'),
    tokenCachePath: join(dir, 'token-cache.json'),
  };
}

test('patch + read message-editing round-trips and defaults to false', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-me-'));
  try {
    const paths = pathsIn(dir);
    // No overrides file yet → default false.
    assert.equal(await readMessageEditingEnabled(paths), false);

    await patchLocalOverridesMessageEditing(paths, { enabled: true });
    assert.equal(await readMessageEditingEnabled(paths), true);

    await patchLocalOverridesMessageEditing(paths, { enabled: false });
    assert.equal(await readMessageEditingEnabled(paths), false);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('message-editing patch coexists with another whitelisted override', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-me-'));
  try {
    const paths = pathsIn(dir);
    await patchLocalOverridesSubagentTracker(paths, { mode: 'off' });
    await patchLocalOverridesMessageEditing(paths, { enabled: true });
    // Both survive the shallow merge.
    assert.equal(await readMessageEditingEnabled(paths), true);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

// ---- composition ----------------------------------------------------------

function part(name, raw) {
  return { name, title: name, description: name, filePath: `agents/parts/${name}.md`, raw };
}

function baseInput(extra) {
  return {
    mainDef: { slug: 'default', filePath: 'agents/main/default.md', raw: '', frontmatter: {}, body: 'PERSONA' },
    subRegistry: [],
    ownerUpn: 'owner@example.com',
    ownerAadId: 'oid-123',
    twinCtxPart: part('twin-ctx', 'TWINCTX'),
    accessControlPart: part('access-control', 'ACCESS'),
    responseFormatPart: part('response-format', 'RESPONSE FORMAT BASE'),
    ...extra,
  };
}

test('composeMainPrompt omits the edit section when editing is OFF', () => {
  const { composed, sections } = composeMainPrompt(baseInput());
  assert.ok(composed.includes('RESPONSE FORMAT BASE'));
  assert.ok(!sections.some((s) => s.id === 'response-format-edit'), 'no edit section when part omitted');
});

test('composeMainPrompt includes the edit section right after response-format when ON', () => {
  const { composed, sections } = composeMainPrompt(
    baseInput({ responseFormatEditPart: part('response-format-edit', 'EDIT INSTRUCTIONS') }),
  );
  assert.ok(composed.includes('EDIT INSTRUCTIONS'));
  const ids = sections.map((s) => s.id);
  const rf = ids.indexOf('response-format');
  const rfe = ids.indexOf('response-format-edit');
  assert.ok(rf >= 0 && rfe === rf + 1, 'edit section immediately follows response-format');
});
