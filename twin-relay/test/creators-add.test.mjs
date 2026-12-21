// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Headless tests for the creator-allowlist APPEND path used by the
// `POST /portal/admin/creators/add` endpoint (routes.ts) and programmatic
// creator-allowlist scripts.
//
// Dependency-free: uses node:test + node:assert against the COMPILED output in
// dist/. No Azure, no AAD, no HTTP — this exercises the two pieces the endpoint
// composes: the shape validator (isValidCreatorEntry) and the merge/dedupe
// store method (SettingsStore.addAllowedCreators), via a tiny in-memory backend.
// Run with `npm test` (which builds first).
//
// Covers:
//   - isValidCreatorEntry accepts user@domain / *@domain / <aad-oid>, rejects junk
//   - addAllowedCreators appends WITHOUT replacing the existing list
//   - it is idempotent + case-insensitive (dedupes within a batch and vs. existing)
//   - an all-existing batch performs no backend write

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { openSettings, isValidCreatorEntry } from '../dist/registry/settings.js';
import { openOptionalPeerStores } from '../dist/peer/bootstrap.js';

test('unavailable Network settings do not break creator/admin settings or overwrite eligibility', async () => {
  const saves = [];
  const settings = await openSettings({
    async loadSetting(key) {
      if (key === 'network_users') throw new Error('Network settings unavailable');
      return key === 'allowed_creators' ? ['owner@example.test'] : ['admin'];
    },
    async saveSetting(key) { saves.push(key); },
  }, []);
  assert.deepEqual(settings.get().networkUsers, []);
  assert.deepEqual(settings.get().allowedCreators, ['owner@example.test']);
  assert.deepEqual(settings.get().dbAdmins, ['admin']);
  assert.deepEqual(saves, []);
});

test('unsupported Peer storage disables only optional Peer initialization', async () => {
  const previous = process.env.TWIN_REGISTRY_BACKEND;
  process.env.TWIN_REGISTRY_BACKEND = 'json';
  try {
    assert.equal(await openOptionalPeerStores({ settingsPath: 'unused' }), undefined);
  } finally {
    if (previous === undefined) delete process.env.TWIN_REGISTRY_BACKEND;
    else process.env.TWIN_REGISTRY_BACKEND = previous;
  }
});

/** Minimal RegistryBackend fake: only loadSetting/saveSetting are used by openSettings. */
function fakeBackend(initial = {}) {
  const store = new Map(Object.entries(initial).map(([k, v]) => [k, [...v]]));
  return {
    store,
    async loadSetting(key) {
      return store.has(key) ? [...store.get(key)] : [];
    },
    async saveSetting(key, value) {
      store.set(key, [...value]);
    },
  };
}

test('isValidCreatorEntry accepts the three supported shapes (trim + case-insensitive)', () => {
  assert.ok(isValidCreatorEntry('alice@contoso.com'));
  assert.ok(isValidCreatorEntry('*@contoso.com'));
  assert.ok(isValidCreatorEntry('11111111-1111-4111-8111-111111111111'));
  assert.ok(isValidCreatorEntry('  Bob@Contoso.COM  '));
  assert.ok(isValidCreatorEntry('*@sub.contoso.co.uk'));
});

test('isValidCreatorEntry rejects malformed / junk entries', () => {
  for (const bad of [
    '', '   ', 'not-an-email', 'a b@c.com', 'alice@', '@contoso.com',
    'foo@bar', '*@', '*@ ', 'xyz', '12345',
    '11111111-1111-4111-8111-11111111111', // GUID one char short
  ]) {
    assert.equal(isValidCreatorEntry(bad), false, `should reject: ${JSON.stringify(bad)}`);
  }
  assert.equal(isValidCreatorEntry(undefined), false);
  assert.equal(isValidCreatorEntry(null), false);
});

test('addAllowedCreators appends new entries WITHOUT replacing existing ones', async () => {
  const backend = fakeBackend({ allowed_creators: ['seed@contoso.com'] });
  const settings = await openSettings(backend, []);

  const res = await settings.addAllowedCreators(['alice@contoso.com', '*@contoso.com']);
  assert.deepEqual(res.added, ['alice@contoso.com', '*@contoso.com']);
  assert.deepEqual(res.alreadyPresent, []);

  const list = settings.get().allowedCreators;
  assert.deepEqual(list, ['seed@contoso.com', 'alice@contoso.com', '*@contoso.com']);
  assert.deepEqual(
    backend.store.get('allowed_creators'),
    ['seed@contoso.com', 'alice@contoso.com', '*@contoso.com'],
    'change is persisted to the backend',
  );
});

test('addAllowedCreators is idempotent and case-insensitive', async () => {
  const backend = fakeBackend({ allowed_creators: ['alice@contoso.com'] });
  const settings = await openSettings(backend, []);

  const res = await settings.addAllowedCreators([
    'ALICE@contoso.com', // already present (case-insensitive)
    'bob@contoso.com',
    'bob@contoso.com', // duplicate within the batch
  ]);
  assert.deepEqual(res.added, ['bob@contoso.com']);
  assert.deepEqual(res.alreadyPresent, ['alice@contoso.com']);
  assert.deepEqual(settings.get().allowedCreators, ['alice@contoso.com', 'bob@contoso.com']);
});

test('addAllowedCreators with an all-existing batch writes nothing', async () => {
  const backend = fakeBackend({ allowed_creators: ['alice@contoso.com'] });
  const settings = await openSettings(backend, []);

  let saves = 0;
  const orig = backend.saveSetting.bind(backend);
  backend.saveSetting = async (k, v) => { saves++; return orig(k, v); };

  const res = await settings.addAllowedCreators(['ALICE@contoso.com']);
  assert.deepEqual(res.added, []);
  assert.deepEqual(res.alreadyPresent, ['alice@contoso.com']);
  assert.equal(saves, 0, 'no backend write when nothing is new');
});
