// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { mkdtemp, rm } from 'node:fs/promises';
import { join } from 'node:path';
import express from 'express';
import { IdentityStore } from '../dist/identity/store.js';
import { IdentityManager } from '../dist/identity/manager.js';
import { identityRouter } from '../dist/identity/routes.js';

test('identity selection UI/API persists exact candidates, rejects invalid/stale saves, and restores default mode', async t => {
  const dir = await mkdtemp(join(process.cwd(), '.twin-identity-routes-'));
  const store = new IdentityStore(undefined, join(dir, 'identity.json'));
  await store.init();
  const manager = new IdentityManager(store, { azureSubscriptionId: 'sub', azureResourceGroup: 'relay' }, {}, {});
  const provider = id => ({ id, url: `https://${id}.azurewebsites.net`, audience: 'aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa',
    resourceId: `/subscriptions/sub/resourceGroups/rg-${id}/providers/Microsoft.Web/sites/${id}`, enabled: true });
  await manager.saveCatalog({ providers: [provider('group-a'), provider('group-b')], defaultProviderId: null }, 'new');
  const app = express();
  app.use((req, _res, next) => { req.session = { oid: 'admin', name: 'Admin', upn: 'admin@example.test' }; next(); });
  app.use('/portal/admin/identity', identityRouter(manager));
  const server = await new Promise(resolve => {
    const listener = app.listen(0, '127.0.0.1', () => resolve(listener));
  });
  const base = `http://127.0.0.1:${server.address().port}/portal/admin/identity`;
  t.after(async () => { await new Promise(resolve => server.close(resolve)); await rm(dir, { recursive: true, force: true }); });
  const state = async () => (await fetch(`${base}?format=json`)).json();
  const post = (body, headers = {}) => fetch(`${base}/selection`, {
    method: 'POST', headers: { 'content-type': 'application/json', ...headers }, body: JSON.stringify(body),
  });
  const initial = await state();
  assert.equal(initial.value.randomProviderIds, undefined);
  assert.equal((await post({ randomProviderIds: ['group-a'] })).status, 428);
  for (const ids of [[], ['missing'], ['group-a', 'group-a']]) {
    assert.equal((await post({ revision: initial.revision, randomProviderIds: ids })).status, 400);
  }
  const saved = await post({ revision: initial.revision, randomProviderIds: ['group-a', 'group-b'] });
  assert.equal(saved.status, 200);
  assert.deepEqual((await state()).value.randomProviderIds, ['group-a', 'group-b']);
  assert.equal((await post({ revision: initial.revision, randomProviderIds: null })).status, 409);
  const html = await (await fetch(base)).text();
  assert.match(html, /action="\/portal\/admin\/identity\/selection"/);
  assert.match(html, /name="randomSelection" checked/);
  assert.match(html, /name="candidateProviderIds" value="group-b" checked/);
  const single = await fetch(`${base}/selection`, { method: 'POST', redirect: 'manual',
    body: new URLSearchParams({ revision: (await state()).revision, format: 'html', randomSelection: 'on', candidateProviderIds: 'group-b' }) });
  assert.equal(single.status, 303);
  assert.deepEqual((await state()).value.randomProviderIds, ['group-b']);
  const empty = await fetch(`${base}/selection`, { method: 'POST', redirect: 'manual',
    body: new URLSearchParams({ revision: (await state()).revision, format: 'html', randomSelection: 'on' }) });
  assert.equal(empty.status, 400);
  const off = await post({ randomProviderIds: null }, { 'if-match': (await state()).revision });
  assert.equal(off.status, 200);
  assert.equal((await state()).value.randomProviderIds, undefined);
  assert.equal((await state()).value.defaultProviderId, null);
  await store.saveCreation({ uamiName: 'pending-id', azureBotName: 'pending-bot', providerId: 'group-a' }, 'new');
  const pending = await (await fetch(base)).text();
  assert.match(pending, /<code>pending-id<\/code> &rarr; group-a/);
  const editor = await (await fetch(`${base}/providers/group-a/edit`)).text();
  assert.match(editor, /id="provider-resource"[^>]+readonly/);
});
