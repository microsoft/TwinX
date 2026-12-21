// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Unit tests for the global "monologue filter" setting (DEFAULT ON)
// and its config-layer persistence.
//
// Dependency-free: Node's built-in test runner against the COMPILED output in
// dist/. Covers:
//   - resolveMonologueFilterEnabled: only explicit `false` → false;
//     undefined/true → true (DEFAULT ON — the user-corrected requirement:
//     a fresh install / an overrides file with no `monologueFilter` key
//     at all must resolve to ON, not off)
//   - patchLocalOverridesMonologueFilter + readMonologueFilterEnabled
//     round-trip (temp dir)
//   - monologueFilter coexists with another whitelisted override
//     (messageEditing) without clobbering it — both toggles are independent
//   - upgrade behavior: reading overrides with NO monologueFilter key at
//     all (e.g. an old local-overrides.json written before this feature
//     existed, or one written before the default flipped to ON) still
//     resolves to true — the corrected default
//
// Run with `npm test` (which builds first) or, after a build, `node --test test/`.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import {
  resolveMonologueFilterEnabled,
  patchLocalOverridesMonologueFilter,
  readMonologueFilterEnabled,
  patchLocalOverridesMessageEditing,
  readMessageEditingEnabled,
  DEFAULT_MONOLOGUE_FILTER_ENABLED,
  resolveMonologueFilterMode,
  readMonologueFilterMode,
  DEFAULT_MONOLOGUE_FILTER_MODE,
} from '../dist/config.js';

test('resolveMonologueFilterEnabled defaults to true; only explicit false → false', () => {
  assert.equal(resolveMonologueFilterEnabled(undefined), true);
  assert.equal(resolveMonologueFilterEnabled(true), true);
  assert.equal(resolveMonologueFilterEnabled(false), false);
});

test('DEFAULT_MONOLOGUE_FILTER_ENABLED is true (ON by default — required by the owner)', () => {
  assert.equal(DEFAULT_MONOLOGUE_FILTER_ENABLED, true);
});

function pathsIn(dir) {
  return {
    dataDir: dir,
    configPath: join(dir, 'config.json'),
    overridesPath: join(dir, 'local-overrides.json'),
    tokenCachePath: join(dir, 'token-cache.json'),
  };
}

test('patch + read monologue-filter round-trips and defaults to true (no overrides file yet)', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-cot-'));
  try {
    const paths = pathsIn(dir);
    // No overrides file yet → default true (on).
    assert.equal(await readMonologueFilterEnabled(paths), true);

    await patchLocalOverridesMonologueFilter(paths, { enabled: false });
    assert.equal(await readMonologueFilterEnabled(paths), false);

    await patchLocalOverridesMonologueFilter(paths, { enabled: true });
    assert.equal(await readMonologueFilterEnabled(paths), true);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('an existing local-overrides.json with no monologueFilter key at all still defaults to true (upgrade case)', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-cot-'));
  try {
    const paths = pathsIn(dir);
    // Simulate a pre-existing overrides file written before this feature
    // existed — only an unrelated whitelisted key is present. Per the
    // corrected requirement, this must resolve to ON, not off.
    writeFileSync(paths.overridesPath, JSON.stringify({ model: 'claude-sonnet-4-6' }) + '\n', 'utf8');
    assert.equal(await readMonologueFilterEnabled(paths), true);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('an overrides file with a stale/renamed jsonOnlyMode key (not whitelisted) is dropped, still defaults to true', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-cot-'));
  try {
    const paths = pathsIn(dir);
    // Simulate an overrides file written against the old (pre-rename) key —
    // it's no longer in OVERRIDE_KEYS, so readLocalOverrides drops it, and
    // the corrected default (true) applies rather than any stale value.
    writeFileSync(paths.overridesPath, JSON.stringify({ jsonOnlyMode: { enabled: false } }) + '\n', 'utf8');
    assert.equal(await readMonologueFilterEnabled(paths), true);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('monologue-filter toggle is independent of the message-editing toggle (both persist, neither clobbers the other)', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-cot-'));
  try {
    const paths = pathsIn(dir);
    await patchLocalOverridesMessageEditing(paths, { enabled: true });
    await patchLocalOverridesMonologueFilter(paths, { enabled: false });
    assert.equal(await readMessageEditingEnabled(paths), true);
    assert.equal(await readMonologueFilterEnabled(paths), false);

    // Flipping monologue-filter back on again must not disturb
    // message-editing.
    await patchLocalOverridesMonologueFilter(paths, { enabled: true });
    assert.equal(await readMonologueFilterEnabled(paths), true);
    assert.equal(await readMessageEditingEnabled(paths), true);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

// ---- tri-state monologue mode (on | off | auto-delete) ----------------------
// The mode supersedes the legacy on/off boolean but must keep `on`/`off`
// byte-identical to the pre-tri-state behavior for old overrides files.

test('DEFAULT_MONOLOGUE_FILTER_MODE is "on" (ON by default — required by the owner)', () => {
  assert.equal(DEFAULT_MONOLOGUE_FILTER_MODE, 'on');
});

test('resolveMonologueFilterMode: explicit valid mode wins for all three states', () => {
  assert.equal(resolveMonologueFilterMode({ mode: 'on' }), 'on');
  assert.equal(resolveMonologueFilterMode({ mode: 'off' }), 'off');
  assert.equal(resolveMonologueFilterMode({ mode: 'auto-delete' }), 'auto-delete');
});

test('resolveMonologueFilterMode: absent/empty override defaults to on', () => {
  assert.equal(resolveMonologueFilterMode(undefined), 'on');
  assert.equal(resolveMonologueFilterMode({}), 'on');
});

test('resolveMonologueFilterMode: legacy boolean maps (false→off, true→on) when no mode present', () => {
  assert.equal(resolveMonologueFilterMode({ enabled: false }), 'off');
  assert.equal(resolveMonologueFilterMode({ enabled: true }), 'on');
});

test('resolveMonologueFilterMode: a valid mode wins over a conflicting legacy boolean', () => {
  // An old file may still carry enabled:false; a newer mode:auto-delete must win.
  assert.equal(resolveMonologueFilterMode({ enabled: false, mode: 'auto-delete' }), 'auto-delete');
  assert.equal(resolveMonologueFilterMode({ enabled: true, mode: 'off' }), 'off');
});

test('resolveMonologueFilterMode: an unknown mode string falls back to the legacy boolean / default', () => {
  assert.equal(resolveMonologueFilterMode({ mode: 'bogus' }), 'on');
  assert.equal(resolveMonologueFilterMode({ mode: 'bogus', enabled: false }), 'off');
});

test('patch + read monologue MODE round-trips for all three states', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-cot-'));
  try {
    const paths = pathsIn(dir);
    // No overrides file yet → default 'on'.
    assert.equal(await readMonologueFilterMode(paths), 'on');

    await patchLocalOverridesMonologueFilter(paths, { mode: 'off' });
    assert.equal(await readMonologueFilterMode(paths), 'off');

    await patchLocalOverridesMonologueFilter(paths, { mode: 'auto-delete' });
    assert.equal(await readMonologueFilterMode(paths), 'auto-delete');

    await patchLocalOverridesMonologueFilter(paths, { mode: 'on' });
    assert.equal(await readMonologueFilterMode(paths), 'on');
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('an old overrides file with only the legacy enabled boolean reads back as the mapped mode', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-cot-'));
  try {
    const paths = pathsIn(dir);
    // Pre-tri-state file: only `enabled:false`. Must resolve to 'off' mode.
    writeFileSync(paths.overridesPath, JSON.stringify({ monologueFilter: { enabled: false } }) + '\n', 'utf8');
    assert.equal(await readMonologueFilterMode(paths), 'off');
    // And the legacy boolean reader still agrees.
    assert.equal(await readMonologueFilterEnabled(paths), false);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});
