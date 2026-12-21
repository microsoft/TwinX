// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { InMemoryPeerStore } from '../dist/memory-store.js';
import { AzureTablePeerStore } from '../dist/table-store.js';
import { PeerService, ROUTING_METADATA } from '../dist/peer-service.js';
import { Role } from '@a2a-js/sdk';
import { SqlitePeerStore } from '../dist/sqlite-store.js';
import { messageKey } from '../dist/keys.js';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const A = 'aaaaaaaa-1111-4111-8111-111111111111';
const B = 'bbbbbbbb-2222-4222-8222-222222222222';
const C = '19:members@thread.v2';
const R = '11111111-1111-4111-8111-111111111111';
const denied = (error) => error.status === 403;

test('local SQLite retains Peer authority, membership and delivery state and rejects stale writers', async t => {
  const dir = await mkdtemp(join(tmpdir(), 'twin-peer-sqlite-')), file = join(dir, 'peer.db');
  const stores = [];
  t.after(async () => { for (const store of stores) { if (store.open) store.value.close(); } await rm(dir, { recursive: true, force: true }); });
  const open = async () => { const value = new SqlitePeerStore(file); await value.initialize(); const handle = { value, open: true }; stores.push(handle); return handle; };
  const close = handle => { handle.value.close(); handle.open = false; };
  let handle = await open(), store = handle.value;
  const now = '2026-11-10T00:00:00.000Z';
  await store.registerBot(R, { botId: A, ownerOid: R, displayName: 'Local A', homeRelayUrl: 'http://127.0.0.1:1234' }, now, undefined, true);
  await store.setCapabilityCard(R, A, 0, { capabilities: ['Local testing'], interests: [], availability: 'unavailable', published: true, version: 1, updatedAt: now, publishedAt: now });
  await store.setParticipation({ botId: A, scopeId: C, reportedAt: now });
  await store.setScopeMetadata({ scopeId: C, displayNameOverride: 'Local scope', updatedByBotId: A, updatedAt: now });
  const message = { key: messageKey('persisted-message'), messageId: 'persisted-message', senderBotId: A, targetBotId: B,
    scopeId: C, contextId: 'context', acknowledgementId: 'ack', payloadJson: '{}', payloadHash: 'hash',
    status: 'pending', attemptCount: 0, acceptedAtMs: 1, expiresAtMs: 10000, nextAttemptAtMs: 1, leaseUntilMs: 0 };
  await store.acceptMessage(message);
  const claimed = await store.beginAttempt(message, 2, 100);
  await store.finishAttempt(message.key, claimed.attemptCount, { status: 'pending', completedAtMs: 3, nextAttemptAtMs: 10, error: 'retry' });
  const task = { key: messageKey('persisted-task'), taskId: 'persisted-task', contextId: 'context', submissionMessageId: 'submit',
    requestId: 'request', senderBotId: A, targetBotId: B, scopeId: C, sourceRelayOid: R, payloadJson: '{}',
    payloadHash: 'task-hash', taskJson: '{}', deliveryStatus: 'pending', attemptCount: 0, revision: 0,
    createdAtMs: 1, updatedAtMs: 1, expiresAtMs: 10000, nextActionAtMs: 1, leaseUntilMs: 0 };
  await store.acceptTask(task);
  const claimedTask = await store.claimTask(task, 2, 100);
  assert.equal(await store.updateTask(task.key, claimedTask.revision, { deliveryStatus: 'tracking', leaseUntilMs: 0 }), true);
  close(handle);
  handle = await open(); store = handle.value;
  assert.equal((await store.getBot(A)).capabilityCard.availability, 'unavailable');
  assert.equal(await store.hasParticipation(A, C), true);
  assert.equal((await store.getScopeMetadata(C)).displayNameOverride, 'Local scope');
  assert.equal((await store.getMessage(message.messageId)).nextAttemptAtMs, 10);
  assert.equal((await store.listAttempts(message.messageId))[0].outcome, 'retry');
  assert.equal((await store.getTask(task.taskId)).deliveryStatus, 'tracking');
  await assert.rejects(store.setReception('foreign-relay', A, false), denied);
  const stale = await open();
  await store.setReception(R, A, false);
  await assert.rejects(stale.value.setReception(R, A, true), /changed in another process/);
  assert.equal((await store.getBot(A)).acceptPeerMessages, false);
  close(stale); close(handle);
  await assert.rejects(store.setReception(R, A, true));
  assert.equal((await store.getBot(A)).acceptPeerMessages, false, 'A failed disk write must roll back the cache');
});

async function fixture(probe = async () => false, optIn = true) {
  const store = new InMemoryPeerStore();
  let now = 1_000;
  const calls = [];
  const options = { messageTtlMs: 60_000, maxMessageChars: 1_000, now: () => now };
  const directory = {
    async probeMembership(url, botId, scopeId) {
      calls.push({ url, botId, scopeId });
      return probe(botId, scopeId);
    },
    async getDisplayMetadata(_url, botId) { return { botId, displayName: botId }; },
  };
  const service = new PeerService(store, options, directory);
  for (const botId of [A, B]) {
    await service.registerBot(R, {
      botId, displayName: botId, homeRelayUrl: 'https://relay.test/peer/a2a',
      ...(optIn ? { acceptPeerMessages: true } : {}),
    });
  }
  return { store, service, calls, options, directory, advance: (ms) => { now += ms; } };
}

test('Azure Bot records default legacy reception off and retain explicit reception across races', async () => {
  const store = Object.create(AzureTablePeerStore.prototype);
  let entity = { botId: A, relayOid: R, ownerOid: R, homeRelayUrl: 'https://relay.test',
    displayName: 'A', acceptPeerMessages: true,
    createdAt: '2026-01-01T00:00:00Z', updatedAt: '2026-01-01T00:00:00Z', etag: '0' };
  let raceRegistration = true;
  let writes = 0;
  store.bots = {
    async getEntity() { return { ...entity }; },
    async updateEntity(next, mode, options) {
      assert.equal(options.etag, entity.etag);
      writes++;
      if (mode === 'Replace' && raceRegistration) {
        raceRegistration = false;
        entity = {
          ...entity, acceptPeerMessages: true, receptionVersion: 1, etag: String(writes),
        };
        throw Object.assign(new Error('raced reception write'), { statusCode: 412 });
      }
      entity = { ...(mode === 'Merge' ? entity : {}), ...next, etag: String(writes) };
    },
  };
  assert.equal((await store.getBot(A)).acceptPeerMessages, false);
  await store.registerBot(R, { botId: A, ownerOid: R, homeRelayUrl: 'https://relay.test', displayName: 'renamed' }, '2026-02-01T00:00:00Z');
  assert.equal((await store.getBot(A)).acceptPeerMessages, true);
  assert.equal((await store.getBot(A)).ownerOid, R);
  await store.setCapabilityCard(R, A, 0, {
    version: 1, updatedAt: '2026-02-01T00:00:00Z', published: false,
    capabilities: ['help'], interests: [], availability: 'available',
  });
  assert.equal((await store.getBot(A)).acceptPeerMessages, true);
  await assert.rejects(store.setReception('foreign-relay', A, true), denied);
  await store.setReception(R, A, true);
  assert.equal((await store.getBot(A)).acceptPeerMessages, true);
  assert.equal((await store.getBot(A)).capabilityCard.version, 1);
  store.bots.updateEntity = async () => { throw Object.assign(new Error('conflict'), { statusCode: 412 }); };
  await assert.rejects(store.setReception(R, A, false), e => e.status === 409);
});

test('conditional rollout enable cannot overwrite a later explicit owner OFF', async () => {
  let entity = {
    botId: A,
    relayOid: R,
    homeRelayUrl: 'https://relay.test',
    displayName: 'A',
    acceptPeerMessages: false,
    receptionVersion: 1,
    createdAt: '2026-01-01T00:00:00Z',
    updatedAt: '2026-01-01T00:00:00Z',
    etag: 'e1',
  };
  const delayed = { started: false, resolve: undefined };
  const gate = new Promise((resolve) => { delayed.resolve = resolve; });
  let writes = 0;
  const client = {
    async getEntity() { return { ...entity }; },
    async updateEntity(next, _mode, options) {
      writes += 1;
      if (writes === 1) {
        delayed.started = true;
        await gate;
      }
      if (options.etag !== entity.etag) {
        throw Object.assign(new Error('stale'), { statusCode: 412 });
      }
      entity = { ...entity, ...next, etag: `e${writes + 1}` };
    },
  };
  const first = Object.create(AzureTablePeerStore.prototype);
  const second = Object.create(AzureTablePeerStore.prototype);
  first.bots = client;
  second.bots = client;

  const lateAutomatic = second.setReception(R, A, true, true);
  while (!delayed.started) await new Promise((resolve) => setImmediate(resolve));
  assert.equal(await first.setReception(R, A, true, true), true);
  assert.equal(await first.setReception(R, A, false), false);
  delayed.resolve();
  assert.equal(await lateAutomatic, false);
  assert.equal(entity.acceptPeerMessages, false);
  assert.equal(entity.receptionVersion, 2);
});

test('directory ownership is scoped, verified, and does not expose owner identifiers', async () => {
  const f = await fixture();
  const otherRelay = '22222222-2222-4222-8222-222222222222';
  const owner = 'cccccccc-3333-4333-8333-333333333333';
  await f.service.registerBot(R, { botId: A, ownerOid: owner.toUpperCase(), displayName: 'A', homeRelayUrl: 'https://relay.test' });
  await f.service.registerBot(otherRelay, { botId: 'dddddddd-4444-4444-8444-444444444444', ownerOid: owner, displayName: 'Remote', homeRelayUrl: 'https://remote.test' });
  const remoteId = 'dddddddd-4444-4444-8444-444444444444';
  for (const botId of [A, B]) await f.service.reportParticipation(R, { botId, scopeId: C });
  await f.service.reportParticipation(otherRelay, { botId: remoteId, scopeId: C });
  const peers = await f.service.listPeers(R, A, C);
  assert.equal(peers.find(p => p.botId === remoteId).sameOwner, true);
  assert.equal(peers.find(p => p.botId === B).sameOwner, undefined);
  assert.ok(peers.every(p => !('ownerOid' in p)));
  await assert.rejects(f.service.setReception(R, remoteId, false), denied);
  await assert.rejects(f.service.registerBot(R, { botId: A, ownerOid: '', displayName: 'A', homeRelayUrl: 'https://relay.test' }), e => e.status === 400);
  await f.service.registerBot(otherRelay, { botId: remoteId, ownerOid: R, displayName: 'Remote', homeRelayUrl: 'https://remote.test' });
  assert.equal((await f.service.listPeers(R, A, C)).find(p => p.botId === remoteId).sameOwner, false);
});

test('basic directory makes zero presence calls; explicit presence batches by normalized home relay', async () => {
  const f = await fixture();
  await f.service.registerBot(R, { botId: B, displayName: 'Remote', homeRelayUrl: 'https://remote.test' });
  for (const botId of [A, B]) await f.service.reportParticipation(R, { botId, scopeId: C });
  const reads = [];
  f.directory.getDisplayMetadata = async () => assert.fail('no single-bot fallback');
  f.directory.getDisplayMetadataBatch = async (url, botIds, scopeId) => {
    reads.push({ url, botIds, scopeId });
    return botIds.map(botId => ({ botId, online: botId === A }));
  };
  const legacy = await f.service.listPeers(R, A, C);
  assert.ok(legacy.every(p => p.online === null));
  assert.equal(reads.length, 0);
  const peers = await f.service.listPeers(R, A, C, true);
  assert.deepEqual(peers.map(p => p.online), [true, false]);
  assert.deepEqual(peers.map(({ online, ...p }) => p), legacy.map(({ online, ...p }) => p));
  assert.deepEqual(reads, [
    { url: 'https://relay.test', botIds: [A], scopeId: C },
    { url: 'https://remote.test', botIds: [B], scopeId: C },
  ]);
  await f.service.registerBot(R, { botId: B, displayName: 'Remote', homeRelayUrl: 'https://RELAY.test:443/peer/a2a' });
  reads.length = 0;
  assert.deepEqual((await f.service.listPeers(R, A, C, true)).map(p => p.online), [true, false]);
  assert.deepEqual(reads, [{ url: 'https://relay.test', botIds: [A, B], scopeId: C }]);
  f.directory.getDisplayMetadataBatch = async () => [{ botId: A, online: true }];
  assert.deepEqual((await f.service.listPeers(R, A, C, true)).map(p => p.online), [true, null]);
  f.directory.getDisplayMetadataBatch = async () => {
    throw new Error('relay offline or timed out');
  };
  assert.deepEqual((await f.service.listPeers(R, A, C, true)).map(p => p.online), [null, null]);
  const withoutDirectory = new PeerService(f.store, f.options);
  assert.ok((await withoutDirectory.listPeers(R, A, C, true)).every(p => p.online === null));
});

test('presence chunks at 100 and cannot bypass directory ownership or scope qualification', async () => {
  const f = await fixture();
  const ids = [A, B, ...Array.from({ length: 99 }, (_, i) =>
    `cccccccc-3333-4333-8333-${String(i).padStart(12, '0')}`)];
  for (const botId of ids) {
    if (botId !== A && botId !== B) {
      await f.service.registerBot(R, { botId, displayName: botId, homeRelayUrl: 'https://relay.test' });
    }
    await f.service.reportParticipation(R, { botId, scopeId: C });
  }
  const sizes = [];
  f.directory.getDisplayMetadataBatch = async (_url, botIds) => {
    sizes.push(botIds.length);
    return botIds.map(botId => ({ botId, online: true }));
  };
  for (const includePresence of [false, true]) {
    await assert.rejects(f.service.listPeers('foreign-relay', A, C, includePresence), denied);
    await assert.rejects(f.service.listPeers(R, A, 'other-chat', includePresence), denied);
  }
  assert.deepEqual(sizes, []);
  assert.equal((await f.service.listPeers(R, A, C, true)).filter(p => p.online).length, 101);
  assert.deepEqual(sizes, [100, 1]);
});

test('reception defaults off and explicit choices survive metadata refresh and service restart', async () => {
  const f = await fixture(async () => false, false);
  for (const botId of [A, B]) await f.service.reportParticipation(R, { botId, scopeId: C });
  const request = (id, task = false) => ({
    message: { messageId: id, contextId: '', taskId: '', role: Role.ROLE_USER,
      parts: [{ content: { $case: 'text', value: 'hello' }, filename: '', mediaType: 'text/plain' }],
      extensions: [], referenceTaskIds: [] },
    metadata: { [ROUTING_METADATA.senderBotId]: A, [ROUTING_METADATA.targetBotId]: B, [ROUTING_METADATA.scopeId]: C },
    ...(task ? { configuration: { returnImmediately: true } } : {}),
  });
  assert.equal(await f.service.getReception(R, B), false);
  assert.equal((await f.service.listPeers(R, A, C)).find(p => p.botId === B).acceptPeerMessages, false);
  await assert.rejects(f.service.acceptMessage(R, request('before-on')), /disabled Peer messages/);
  await assert.rejects(f.service.setReception('other-relay', B, false), denied);
  await assert.rejects(f.service.setReception(R, B, 'false'), e => e.status === 400);
  await f.service.setReception(R, B, true);
  await f.service.registerBot(R, { botId: B, displayName: 'Renamed', homeRelayUrl: 'https://relay.test' });
  const restarted = new PeerService(f.store, f.options, f.directory);
  assert.equal(await restarted.getReception(R, B), true);
  await restarted.acceptMessage(R, request('after-on'));
  await restarted.setReception(R, B, false);
  await restarted.registerBot(R, {
    botId: B, displayName: 'Renamed again', homeRelayUrl: 'https://relay.test',
    acceptPeerMessages: true,
  });
  assert.equal(await restarted.getReception(R, B), false);
  for (const task of [false, true]) {
    await assert.rejects(restarted.acceptMessage(R, request(`off-${task}`, task)), /disabled Peer messages/);
  }
  assert.equal(await f.store.getMessage('off-false'), undefined);
});

test('missing relation probes once per bot/chat for ten minutes; inbound bypasses cooldown', async () => {
  const f = await fixture();
  await Promise.all(Array.from({ length: 8 }, () => assert.rejects(f.service.listPeers(R, A, C), denied)));
  assert.equal(f.calls.length, 1);
  f.advance(599_999);
  await assert.rejects(f.service.listPeers(R, A, C), denied);
  assert.equal(f.calls.length, 1);
  f.advance(1);
  await assert.rejects(f.service.listPeers(R, A, C), denied);
  assert.equal(f.calls.length, 2);
  await assert.rejects(f.service.listPeers(R, B, C), denied);
  await assert.rejects(f.service.listPeers(R, A, 'other-chat'), denied);
  assert.equal(f.calls.length, 4);
  await f.service.reportParticipation(R, { botId: A, scopeId: C });
  assert.deepEqual((await f.service.listPeers(R, A, C)).map(p => p.botId), [A]);
  assert.equal(f.calls.length, 4);
});

test('probe success persists once; cold start and quiet bots do not expire', async () => {
  const f = await fixture(async () => true);
  assert.equal((await f.service.listPeers(R, A, C)).length, 1);
  assert.equal(await f.store.hasParticipation(A, C), true);
  f.advance(86_400_000);
  await f.service.refreshMemberships();
  assert.equal((await f.service.listPeers(R, A, C)).length, 1);
  assert.equal(f.calls.length, 1);
  const restarted = new PeerService(f.store, f.options, f.directory);
  assert.equal((await restarted.listPeers(R, A, C)).length, 1);
  assert.equal((await restarted.listMemberships(R, A))[0].current, true);
  assert.equal(f.calls.length, 1);
});

test('new inbound invalidates a chat immediately and survives a failed in-flight probe', async () => {
  let finish;
  const f = await fixture(() => new Promise(resolve => { finish = resolve; }));
  const pending = f.service.listPeers(R, A, C);
  while (!finish) await new Promise(resolve => setImmediate(resolve));
  await f.service.reportParticipation(R, { botId: A, scopeId: C });
  await f.service.reportParticipation(R, { botId: B, scopeId: C });
  finish(false);
  assert.equal((await pending).length, 2);
  assert.equal((await f.service.listPeers(R, A, C)).length, 2);
  assert.equal(f.calls.length, 1);
});

test('stale database loads cannot overwrite a concurrent inbound; failures are not cached', async () => {
  const f = await fixture();
  const read = f.store.listParticipants.bind(f.store);
  let finish;
  let fail = false;
  f.store.listParticipants = async (scopeId) => {
    if (fail) throw new Error('storage unavailable');
    const old = await read(scopeId);
    if (!finish) await new Promise(resolve => { finish = resolve; });
    return old;
  };
  const pending = f.service.listPeers(R, A, C);
  while (!finish) await new Promise(resolve => setImmediate(resolve));
  await f.service.reportParticipation(R, { botId: A, scopeId: C });
  finish();
  assert.equal((await pending).length, 1);
  assert.equal(f.calls.length, 0);
  f.advance(600_000);
  fail = true;
  await assert.rejects(f.service.listPeers(R, A, C), /storage unavailable/);
  fail = false;
  assert.equal((await f.service.listPeers(R, A, C)).length, 1);
});

test('sender can be probed, recipient cannot; source ownership is checked before probing', async () => {
  const f = await fixture(async () => true);
  const request = {
    message: { messageId: 'membership-send', contextId: '', taskId: '', role: Role.ROLE_USER,
      parts: [{ content: { $case: 'text', value: 'hello' }, filename: '', mediaType: 'text/plain' }],
      extensions: [], referenceTaskIds: [] },
    metadata: { [ROUTING_METADATA.senderBotId]: A, [ROUTING_METADATA.targetBotId]: B,
      [ROUTING_METADATA.scopeId]: C },
  };
  await assert.rejects(f.service.acceptMessage('another-relay', request), denied);
  assert.equal(f.calls.length, 0);
  await assert.rejects(f.service.acceptMessage(R, request), denied);
  assert.deepEqual(f.calls.map(c => c.botId), [A]);
  assert.equal(await f.store.getMessage('membership-send'), undefined);
  await f.service.reportParticipation(R, { botId: B, scopeId: C });
  await f.service.acceptMessage(R, request);
  assert.ok(await f.store.getMessage('membership-send'));
  assert.equal(f.calls.length, 1);
});

test('failed probes have one public denial and do not persist negative membership', async () => {
  const f = await fixture(async () => { throw new Error('HTTP 429'); });
  await assert.rejects(f.service.listPeers(R, A, C), error =>
    error.status === 403 && error.message === 'You do not currently belong to this chat');
  await assert.rejects(f.service.listPeers(R, A, C), denied);
  assert.equal(f.calls.length, 1);
  assert.deepEqual(await f.store.listParticipationsForBot(A), []);
});

test('channel members are shared but delivery metadata must stay in the selected channel', async () => {
  const f = await fixture();
  const channel = '19:channel@thread.tacv2';
  await f.service.reportParticipation(R, { botId: A, scopeId: `${channel};messageid=123` });
  await f.service.reportParticipation(R, { botId: B, scopeId: `${channel};messageid=456` });
  assert.deepEqual((await f.service.listPeers(R, A, `${channel};messageid=789`)).map(p => p.botId), [A, B]);
  const request = {
    message: { messageId: 'channel-send', contextId: '', taskId: '', role: Role.ROLE_USER,
      parts: [{ content: { $case: 'text', value: 'hello' }, filename: '', mediaType: 'text/plain' }],
      metadata: { 'twin.peer.conversationId': `${channel};messageid=789` },
      extensions: [], referenceTaskIds: [] },
    metadata: { [ROUTING_METADATA.senderBotId]: A, [ROUTING_METADATA.targetBotId]: B,
      [ROUTING_METADATA.scopeId]: channel },
  };
  await f.service.acceptMessage(R, request);
  const stored = await f.store.getMessage('channel-send');
  await assert.rejects(f.service.acceptMessage(R, {
    ...request, configuration: { returnImmediately: true },
  }), /Channel tracked Tasks are not supported/);
  assert.equal(stored.scopeId, channel);
  assert.equal(JSON.parse(stored.payloadJson).metadata['twin.peer.conversationId'], `${channel};messageid=789`);
  for (const destination of ['19:other@thread.tacv2;messageid=789', channel, `${channel};messageid=twin.pending.1`]) {
    await assert.rejects(f.service.acceptMessage(R, {
      ...request, message: { ...request.message, messageId: 'invalid',
        metadata: { 'twin.peer.conversationId': destination } },
    }), error => error.status === 400);
  }
});

test('Peer asynchronously caches channel names, throttles refresh, and preserves manual aliases', async () => {
  const f = await fixture();
  const channel = '19:names@thread.tacv2';
  let reads = 0;
  let fail = false;
  f.directory.getChannelMetadata = async () => {
    reads++;
    if (fail) throw new Error('metadata unavailable');
    return { teamId: R, teamName: 'Team', channelId: channel,
      channelName: `Channel ${reads}`, channelNameStatus: 'available' };
  };
  await f.service.reportParticipation(R, { botId: A, scopeId: channel });
  await new Promise(resolve => setImmediate(resolve));
  await f.service.setScopeDisplayName(R, A, channel, 'My alias');
  assert.equal((await f.store.getScopeMetadata(channel)).channelMetadata.channelName, 'Channel 1');
  await f.service.listPeers(R, A, channel);
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(reads, 1);
  f.advance(600_001);
  await f.service.listPeers(R, A, channel);
  await new Promise(resolve => setImmediate(resolve));
  assert.equal((await f.store.getScopeMetadata(channel)).displayNameOverride, 'My alias');
  assert.equal((await f.store.getScopeMetadata(channel)).channelMetadata.channelName, 'Channel 2');
  fail = true;
  f.advance(600_001);
  await f.service.listPeers(R, A, channel);
  await new Promise(resolve => setImmediate(resolve));
  const memberships = await f.service.listMemberships(R, A);
  assert.equal(memberships[0].channelMetadata.channelName, 'Channel 2');
  assert.equal(memberships[0].displayNameOverride, 'My alias');
});

test('Peer serializes per-bot channel metadata refreshes and backs off 6h on 404 until fresh participation', async () => {
  const f = await fixture();
  const ch1 = '19:serial_1@thread.tacv2';
  const ch2 = '19:serial_2@thread.tacv2';
  await f.store.setParticipation({ botId: A, scopeId: ch1, reportedAt: '2026-12-01T00:00:00Z' });
  await f.store.setParticipation({ botId: A, scopeId: ch2, reportedAt: '2026-12-01T00:00:00Z' });
  let inFlight = 0, maxInFlight = 0;
  const attempts = [];
  f.directory.getChannelMetadata = async (_url, _botId, scopeId) => {
    inFlight++;
    maxInFlight = Math.max(maxInFlight, inFlight);
    attempts.push(scopeId);
    await new Promise(resolve => setImmediate(resolve));
    inFlight--;
    if (scopeId === ch1) throw Object.assign(new Error('HTTP 404'), { status: 404 });
    return { teamId: R, teamName: 'Team', channelId: scopeId, channelName: 'Second', channelNameStatus: 'available' };
  };
  await f.service.listMemberships(R, A);
  for (let i = 0; i < 6; i++) await new Promise(resolve => setImmediate(resolve));
  assert.equal(maxInFlight, 1, 'per-bot refreshes must serialize rather than colliding concurrently');
  assert.deepEqual(attempts, [ch1, ch2]);

  // 10 minutes later: ch1 is still in 6h negative backoff after 404, ch2 refreshes normally.
  f.advance(600_001);
  await f.service.listMemberships(R, A);
  for (let i = 0; i < 6; i++) await new Promise(resolve => setImmediate(resolve));
  assert.deepEqual(attempts, [ch1, ch2, ch2]);

  // Fresh authenticated participation unlocks ch1 immediately before 6h expires.
  await f.service.reportParticipation(R, { botId: A, scopeId: ch1 });
  for (let i = 0; i < 6; i++) await new Promise(resolve => setImmediate(resolve));
  assert.deepEqual(attempts, [ch1, ch2, ch2, ch1]);
});
