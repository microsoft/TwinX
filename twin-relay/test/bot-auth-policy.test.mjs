// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import test from 'node:test';

import { BotsRepo } from '../dist/registry/bots-repo.js';
import { JsonBackend } from '../dist/registry/json-backend.js';
import { TableBackend } from '../dist/registry/table-backend.js';

const original = {
  botAppId: 'bot', ownerOid: 'owner', ownerUpn: 'owner@example.test',
  ownerDisplayName: 'Owner', displayName: 'Bot', manifestId: 'manifest',
  uamiName: 'uami', uamiResourceId: 'resource', azureBotName: 'azure-bot',
  status: 'active', createdAt: 1, updatedAt: 1, revision: 'etag-1',
  iconColor: Buffer.from('color').toString('base64'),
  iconOutline: Buffer.from('outline').toString('base64'),
};
const fields = ['botAppId', 'ownerOid', 'status', 'adminEnabled'];

test('Table auth policy uses one projected point lookup; only 404 means missing', async () => {
  const backend = new TableBackend({ endpoint: 'https://example.table.core.windows.net', tableName: 'registryI1' });
  const policy = { botAppId: 'bot', ownerOid: 'owner', status: 'disabled', adminEnabled: true };
  const calls = [];
  backend.client = {
    getEntity: async (...args) => { calls.push(args); return policy; },
    listEntities: () => assert.fail('must not scan the fleet'),
  };
  assert.deepEqual(await backend.loadBotAuthPolicy('bot'), policy);
  assert.deepEqual(calls, [['bot', 'bot', { queryOptions: { select: fields } }]]);
  for (const statusCode of [404, 403, 429, 503]) {
    const failure = Object.assign(new Error(`HTTP ${statusCode}`), { statusCode });
    backend.client.getEntity = async () => { throw failure; };
    if (statusCode === 404) assert.equal(await backend.loadBotAuthPolicy('bot'), null);
    else await assert.rejects(backend.loadBotAuthPolicy('bot'), error => error === failure);
  }
});

test('repository reads current policy without decoding icons or changing cached full rows', async () => {
  let durable = { ...original };
  let reads = 0;
  const backend = {
    describe: () => 'auth-policy-test',
    loadBots: async () => [{ ...original }, { ...original, botAppId: 'other' }],
    loadBotAuthPolicy: async id => {
      reads++;
      assert.equal(id, 'bot');
      return durable && Object.fromEntries(fields.map(key => [key, durable[key]]));
    },
  };
  const repo = new BotsRepo(backend);
  await repo.init();
  const cached = repo.listAll();
  backend.loadBots = async () => assert.fail('must not reload cached full rows');

  assert.deepEqual(await repo.readAuthPolicy('bot'), {
    botAppId: 'bot', ownerOid: 'owner', status: 'active', adminEnabled: null,
  });
  durable = { ...original, ownerOid: 'new-owner', status: 'disabled', adminEnabled: true };
  assert.deepEqual(await repo.readAuthPolicy('bot'), {
    botAppId: 'bot', ownerOid: 'new-owner', status: 'disabled', adminEnabled: true,
  });
  for (const status of ['pending', 'deprovisioning']) {
    durable.status = status;
    assert.equal((await repo.readAuthPolicy('bot')).status, status);
  }
  durable.status = 'deprovisioned';
  assert.equal(await repo.readAuthPolicy('bot'), null);
  durable = null;
  assert.equal(await repo.readAuthPolicy('bot'), null);
  assert.equal(reads, 6);
  assert.deepEqual(repo.listAll(), cached, 'policy projections must never discard icons, revisions or unrelated rows');
  backend.loadBotAuthPolicy = async () => { throw new Error('storage unavailable'); };
  await assert.rejects(repo.readAuthPolicy('bot'), /storage unavailable/, 'never fall back to cached allow');
});

test('JSON policy reads observe disk changes, legacy defaults, missing bots and corrupt files', async t => {
  const dir = await mkdtemp(join(tmpdir(), 'twin-auth-policy-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const botsPath = join(dir, 'bots.json');
  const backend = new JsonBackend({ botsPath, settingsPath: join(dir, 'settings.json') });
  await backend.init();
  await backend.upsertBot(original);
  const repo = new BotsRepo(backend);
  await repo.init();
  const legacy = await repo.readAuthPolicy('bot');
  assert.equal(legacy.adminEnabled, null);
  await backend.upsertBot({ ...original, ownerOid: 'new-owner', adminEnabled: false });
  assert.deepEqual(await repo.readAuthPolicy('bot'), {
    botAppId: 'bot', ownerOid: 'new-owner', status: 'active', adminEnabled: false,
  });
  assert.equal(await repo.readAuthPolicy('missing'), null);
  await writeFile(botsPath, '{invalid json');
  await assert.rejects(repo.readAuthPolicy('bot'), /corrupt/);
});
