// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { mkdtemp, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';

import { BotsRepo, effectiveBotEnabled } from '../dist/registry/bots-repo.js';
import { disabledBotReply } from '../dist/relay/teams.js';
import { TableBackend } from '../dist/registry/table-backend.js';
import { JsonBackend } from '../dist/registry/json-backend.js';

const bot = (status, adminEnabled) => ({
  status,
  adminEnabled,
});

test('admin availability overrides owner state in both directions', () => {
  assert.equal(effectiveBotEnabled(bot('active', null)), true);
  assert.equal(effectiveBotEnabled(bot('disabled', null)), false);
  assert.equal(effectiveBotEnabled(bot('disabled', true)), true);
  assert.equal(effectiveBotEnabled(bot('active', false)), false);
  assert.equal(effectiveBotEnabled(bot('pending', true)), false);
});

test('disabled inbound replies identify the controlling actor exactly', () => {
  assert.equal(disabledBotReply(bot('disabled', null)), 'This bot is disabled by owner.');
  assert.equal(disabledBotReply(bot('active', false)), 'This bot is disabled by admin.');
  assert.equal(disabledBotReply(bot('disabled', false)), 'This bot is disabled by admin.');
  assert.equal(disabledBotReply(bot('disabled', true)), null);
  assert.equal(disabledBotReply(bot('pending', null)), null);
});

test('bot availability writes use the supplied Azure Table ETag', async () => {
  const calls = [];
  const backend = new TableBackend({
    endpoint: 'https://example.table.core.windows.net',
    tableName: 'registry',
  });
  backend.client = {
    updateEntity: async (...args) => {
      calls.push(args);
      return { etag: 'next-etag' };
    },
  };
  const revision = await backend.upsertBot({
    ownerOid: 'owner',
    ownerUpn: 'owner@example.test',
    ownerDisplayName: 'Owner',
    botAppId: 'bot',
    uamiName: 'uami',
    uamiResourceId: 'resource',
    azureBotName: 'azure-bot',
    displayName: 'Bot',
    manifestId: 'manifest',
    iconColor: null,
    iconOutline: null,
    status: 'active',
    adminEnabled: null,
    createdAt: 1,
    updatedAt: 2,
  }, 'old-etag');
  assert.equal(revision, 'next-etag');
  assert.equal(calls[0][1], 'Replace');
  assert.deepEqual(calls[0][2], { etag: 'old-etag' });
});

test('Peer policy is a current-bot point read with no icons or full registry query', async () => {
  const backend = new TableBackend({ endpoint: 'https://example.table.core.windows.net', tableName: 'registry' });
  const policy = { botAppId: 'bot', ownerOid: 'owner', ownerUpn: 'owner@example.test',
    status: 'active', adminPeerSendEnabled: true, adminPeerReceiveEnabled: false };
  const calls = [];
  backend.client = {
    getEntity: async (...args) => { calls.push(args); return policy; },
    listEntities: () => assert.fail('must not read the whole registry'),
  };
  assert.deepEqual(await backend.loadBotPeerPolicy('bot'), policy);
  assert.deepEqual(calls, [['bot', 'bot', { queryOptions: { select: [
    'botAppId', 'ownerOid', 'ownerUpn', 'status', 'adminPeerSendEnabled', 'adminPeerReceiveEnabled',
  ] } }]]);
  backend.client.getEntity = async () => { throw Object.assign(new Error('missing'), { statusCode: 404 }); };
  assert.equal(await backend.loadBotPeerPolicy('missing'), null);
  backend.client.getEntity = async () => { throw Object.assign(new Error('unavailable'), { statusCode: 503 }); };
  await assert.rejects(backend.loadBotPeerPolicy('bot'), /unavailable/);
});

async function tableBot() {
  let entity;
  const save = async (value) => {
    entity = { ...value, etag: 'saved-etag' };
    return { etag: 'saved-etag' };
  };
  const client = {
    upsertEntity: save,
    updateEntity: save,
    listEntities: () => ({
      async *[Symbol.asyncIterator]() {
        if (entity) yield entity;
      },
    }),
  };
  const backend = new TableBackend({
    endpoint: 'https://example.table.core.windows.net',
    tableName: 'registry',
  });
  backend.client = client;
  const repo = new BotsRepo(backend);
  await repo.init();
  const created = await repo.create({
    ownerOid: 'owner',
    ownerUpn: 'owner@example.test',
    ownerDisplayName: 'Owner',
    botAppId: 'bot',
    uamiName: 'uami',
    uamiResourceId: 'resource',
    azureBotName: 'azure-bot',
    displayName: 'Bot',
    manifestId: 'manifest',
    peerReceptionEnabled: true,
  });
  return { repo, backend, created, getEntity: () => entity };
}

test('Azure Table retains retirement results without restoring the bot to active registry queries', async () => {
  const { repo, backend, created } = await tableBot();
  const summary = JSON.stringify({ personal: 'removed', teams: 'failed', chats: 'unknown', reporter: 'Owner' });
  const started = await repo.setStatus('bot', 'deprovisioning', created.revision, summary);
  await repo.reload();
  await repo.setStatus('bot', 'deprovisioned', started.revision);
  const reloaded = new BotsRepo(backend);
  await reloaded.init();
  assert.equal(reloaded.getRetirement('bot').summary, summary);
  assert.equal(reloaded.getByBotAppId('bot'), null);
  assert.deepEqual(reloaded.listByOwnerOid('owner'), []);
});

test('Azure Table bot mapping persists Peer reception eligibility bookkeeping and reloads legacy absence as off', async () => {
  const { repo, backend, created, getEntity } = await tableBot();
  let entity = getEntity();
  assert.equal(entity.peerReceptionEnabled, true);
  assert.equal(entity.peerReceptionEligibilityApplied, false);
  assert.equal(entity.adminPeerSendEnabled, true);
  assert.equal(entity.adminPeerReceiveEnabled, true);
  await repo.applyPeerReceptionEligibility('bot', true, created.revision);
  entity = getEntity();
  assert.equal(entity.peerReceptionEligibilityApplied, true);
  await repo.setAdminPeerEnabled('bot', 'send', false, repo.getByBotAppId('bot').revision);
  await repo.setAdminPeerEnabled('bot', 'receive', false, repo.getByBotAppId('bot').revision);
  entity = getEntity();
  assert.equal(entity.adminPeerSendEnabled, false);
  assert.equal(entity.adminPeerReceiveEnabled, false);

  const reloaded = new BotsRepo(backend);
  await reloaded.init();
  assert.equal(reloaded.getByBotAppId('bot').peerReceptionEnabled, true);
  assert.equal(reloaded.getByBotAppId('bot').peerReceptionEligibilityApplied, true);
  assert.equal(reloaded.getByBotAppId('bot').adminPeerSendEnabled, false);
  assert.equal(reloaded.getByBotAppId('bot').adminPeerReceiveEnabled, false);
  delete entity.adminPeerSendEnabled;
  delete entity.adminPeerReceiveEnabled;
  delete entity.peerReceptionEnabled;
  delete entity.peerReceptionEligibilityApplied;
  await reloaded.reload();
  assert.equal(reloaded.getByBotAppId('bot').peerReceptionEnabled, false);
  assert.equal(reloaded.getByBotAppId('bot').peerReceptionEligibilityApplied, false);
  assert.equal(reloaded.getByBotAppId('bot').adminPeerSendEnabled, true);
  assert.equal(reloaded.getByBotAppId('bot').adminPeerReceiveEnabled, true);
});

test('JSON registry preserves admin Peer policy across owner changes, reload and stale writes', async t => {
  const dir = await mkdtemp(join(tmpdir(), 'twin-peer-policy-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const backend = new JsonBackend({ botsPath: join(dir, 'bots.json'), settingsPath: join(dir, 'settings.json') });
  await backend.init();
  const repo = new BotsRepo(backend);
  await repo.init();
  const created = await repo.create({
    botAppId: 'bot', ownerOid: 'owner', ownerUpn: 'owner@test', ownerDisplayName: 'Owner',
    displayName: 'Bot', manifestId: 'manifest', uamiName: '', uamiResourceId: '', azureBotName: '',
  });
  const second = new BotsRepo(backend);
  await second.init();
  await repo.setAdminPeerEnabled('bot', 'receive', false, created.revision);
  await assert.rejects(second.setPeerReceptionEnabled('bot', true, created.revision), /reload before retrying/);
  await repo.setPeerReceptionEnabled('bot', true, repo.getByBotAppId('bot').revision);
  await repo.applyPeerReceptionEligibility('bot', true, repo.getByBotAppId('bot').revision);
  await repo.setAdminEnabled('bot', true, repo.getByBotAppId('bot').revision);
  await second.reload();
  const persisted = second.getByBotAppId('bot');
  assert.equal(persisted.adminPeerSendEnabled, true);
  assert.equal(persisted.adminPeerReceiveEnabled, false);
  assert.equal(persisted.peerReceptionEnabled, true);
  assert.equal(persisted.adminEnabled, true);
  assert.deepEqual(await backend.loadBotPeerPolicy('bot'), {
    botAppId: 'bot', ownerOid: 'owner', ownerUpn: 'owner@test', status: 'pending',
    adminPeerSendEnabled: true, adminPeerReceiveEnabled: false,
  });
  assert.equal(await backend.loadBotPeerPolicy('missing'), null);
  await assert.rejects(repo.setAdminPeerEnabled('bot', 'send', false, created.revision));
  await assert.rejects(repo.setAdminPeerEnabled('bot', 'other', false, persisted.revision), /invalid admin Peer/);
  assert.equal(repo.getByBotAppId('bot').adminPeerSendEnabled, true);
});
