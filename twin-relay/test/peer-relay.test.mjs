// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { createServer } from 'node:http';
import express from 'express';
import { rateLimit } from 'express-rate-limit';
import test from 'node:test';
import { setTimeout as delay } from 'node:timers/promises';
import { peerReadScope } from '../dist/peer/read-scope.js';
import {
  Role,
  TaskState,
} from '@a2a-js/sdk';
import {
  SignJWT,
  exportJWK,
  generateKeyPair,
} from 'jose';
import { botMentionMarker } from '../dist/relay/bot-mentions.js';
import { Server } from 'socket.io';
import { io as connectClient } from 'socket.io-client';

import {
  mountPeerA2ARoute,
} from '../dist/peer/a2a.js';
import { resolvePeerConfig } from '../dist/config.js';
import { PeerCentralRouter, PeerRouteNotConfiguredError } from '../dist/peer/routing.js';
import { PeerBearerAuthenticator } from '../dist/peer/auth.js';
import {
  A2APeerCentralClient,
  PEER_MESSAGE_METADATA,
  PEER_ROUTING_METADATA,
} from '../dist/peer/client.js';
import { InMemoryPeerInboxStore, TablePeerInboxStore } from '../dist/peer/inbox-store.js';
import { InMemoryPeerTaskStore } from '../dist/peer/task-store.js';
import { composePeerTaskActivity } from '../dist/peer/task-card.js';
import {
  PeerRelayService,
  PeerRequestError,
} from '../dist/peer/service.js';
import {
  PeerQualificationError,
  createFreshRosterReader,
  createPeerMentionPoster,
  createPeerNoticePoster,
  exactPeerRef,
  isPeerMembershipActivity,
} from '../dist/peer/teams-scope.js';
import { refCacheKey } from '../dist/relay/refs-store.js';
import { state } from '../dist/relay/state.js';
import { mountTwinNamespace } from '../dist/relay/ws.js';
import { handleOutbound, handleReaction } from '../dist/relay/outbound.js';
import { log } from '../dist/shared/log.js';
import { messageStats } from '../dist/shared/message-stats.js';

const TENANT = 'aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa';
const RELAY_AUDIENCE = 'api://relay-test';
const PEER_OID = '11111111-1111-4111-8111-111111111111';
const OTHER_OID = '22222222-2222-4222-8222-222222222222';
const SOURCE = 'aaaaaaaa-1111-4111-8111-111111111111';
const TARGET = 'bbbbbbbb-2222-4222-8222-222222222222';
const OTHER = 'cccccccc-3333-4333-8333-333333333333';
const CONVERSATION = '19:peer-chat@thread.v2';

function textMessage(messageId, text = 'hello peer', metadata = {}) {
  return {
    messageId,
    contextId: 'peer-context',
    taskId: '',
    role: Role.ROLE_USER,
    parts: [{
      content: { $case: 'text', value: text },
      metadata: undefined,
      filename: '',
      mediaType: 'text/plain',
    }],
    metadata,
    extensions: [],
    referenceTaskIds: [],
  };
}

function routing(senderBotId = SOURCE, targetBotId = TARGET) {
  return {
    [PEER_ROUTING_METADATA.senderBotId]: senderBotId,
    [PEER_ROUTING_METADATA.targetBotId]: targetBotId,
    [PEER_ROUTING_METADATA.scopeId]: CONVERSATION,
  };
}

function roster(...ids) {
  return {
    botAppId: ids[0],
    conversationId: CONVERSATION,
    bots: new Map(ids.map((id) => [id, {
      botId: id,
      mri: `28:${id}`,
      displayName: id === SOURCE ? 'Source Twin' : 'Target Twin',
    }])),
  };
}

function ack(message) {
  return {
    messageId: `ack-${message.messageId}`,
    contextId: message.contextId,
    taskId: '',
    role: Role.ROLE_AGENT,
    parts: [{
      content: { $case: 'text', value: 'accepted' },
      metadata: undefined,
      filename: '',
      mediaType: 'text/plain',
    }],
    metadata: undefined,
    extensions: [],
    referenceTaskIds: [],
  };
}

function serviceFixture(overrides = {}) {
  const inbox = overrides.inbox ?? new InMemoryPeerInboxStore();
  const tasks = overrides.tasks ?? new InMemoryPeerTaskStore();
  const calls = [];
  const events = [];
  let activeSocket;
  const centralClient = overrides.central ?? {
    async getReception() { return overrides.reception !== false; },
    async registerBot(input) { calls.push({ kind: 'register', input }); },
    async reportParticipation(botId, scopeId) {
      calls.push({ kind: 'participation', botId, scopeId });
    },
    async listPeers(_botId, _scopeId, includePresence = false) {
      assert.equal(includePresence, false, 'send/Task name and eligibility checks must not query presence');
      return [{ botId: SOURCE, displayName: 'Source Twin' }, {
        botId: TARGET,
        displayName: 'Target Twin',
      }];
    },
    async sendMessage(message, route) {
      calls.push({ kind: 'send', message, route });
      return ack(message);
    },
  };
  const freshRoster = overrides.freshRoster ?? (async (botId) => {
    calls.push({ kind: 'roster', botId });
    return roster(botId, botId === SOURCE ? TARGET : SOURCE);
  });
  const postMention = overrides.postMention ?? (async (botId, conversationId, mentioned, text, taskDisplay) => {
    calls.push({ kind: 'mention', botId, conversationId, mentioned, text, taskDisplay });
    return 'teams-message-1';
  });
  const central = overrides.router ?? {
    async forScope() { return { key: 'test', config: { url: 'https://peer.example.test', callerOid: PEER_OID }, central: centralClient }; },
    async forManagement() { return { key: 'test', config: { url: 'https://peer.example.test', callerOid: PEER_OID }, central: centralClient }; },
    async assertScopeCaller() { return { key: 'test', config: { url: 'https://peer.example.test', callerOid: PEER_OID }, central: centralClient }; },
  };
  const getBot = (botAppId) => {
    const bot = overrides.getBot ? overrides.getBot(botAppId)
      : botAppId === SOURCE || botAppId === TARGET
        ? { botAppId, displayName: botAppId === SOURCE ? 'Source Twin' : 'Target Twin' }
        : undefined;
    return bot ? { ownerOid: OTHER_OID, ownerUpn: 'owner@example.test', status: 'active', ...bot } : undefined;
  };
  const service = new PeerRelayService({
    central,
    inbox,
    tasks,
    freshRoster,
    assertReference: overrides.assertReference ?? (() => {}),
    deliveryContext: overrides.deliveryContext,
    readChannelMetadata: overrides.readChannelMetadata,
    postMention,
    postNotice: overrides.postNotice ?? (async (botId, conversationId, text) => {
      calls.push({ kind: 'notice', botId, conversationId, text });
      return 'teams-notice-1';
    }),
    readMessagesEnabled: overrides.readMessagesEnabled ?? (async () => true),
    readTeamsMessageIdEnabled: overrides.readTeamsMessageIdEnabled,
    readMessageRateLimit: overrides.readMessageRateLimit ?? (async () => ({ enabled: true, perHour: 60 })),
    homeRelayUrl: 'https://relay.example.test/peer/a2a',
    readBotPolicy: overrides.readBotPolicy ?? (async botAppId => getBot(botAppId) ?? null),
    readNetworkUsers: overrides.readNetworkUsers ?? (async () => [OTHER_OID]),
    getBot,
    isDeprovisionedBot: overrides.isDeprovisionedBot,
    getSocket: overrides.getSocket ?? (() => activeSocket),
    now: overrides.now ?? (() => 1_000),
  });
  return {
    service,
    inbox,
    tasks,
    calls,
    events,
    connect(probeKnown = true, cancelStopped = true) {
      activeSocket = {
        id: 'socket-1',
        connected: true,
        emit(event, value, acknowledge) {
          events.push({ event, value });
          if (typeof acknowledge === 'function') {
            acknowledge(
              event === 'peerTaskProbe'
                ? { ok: true, known: probeKnown }
                : event === 'peerTaskCancel'
                  ? { stopped: cancelStopped, reason: cancelStopped ? 'test-confirmed' : 'test-running' }
                  : { ok: true },
            );
          }
          return true;
        },
      };
    },
  };
}

test('directory batch diagnostics identify the missing bot without changing authorization or denial', async t => {
  const events = [];
  t.mock.method(log, 'warn', (_message, fields) => {
    if (fields?.event === 'peer.directory.batch.bot-missing') events.push(fields);
  });
  const fixture = serviceFixture();
  await assert.rejects(
    fixture.service.getDisplayMetadataBatch([SOURCE, OTHER], CONVERSATION, PEER_OID),
    error => error instanceof PeerRequestError && error.code === 'FORBIDDEN',
  );
  assert.equal(events.length, 1);
  assert.equal(events[0].botAppId, OTHER);
  assert.equal(events[0].scopeId, CONVERSATION);
  assert.equal(events[0].requestedBotCount, 2);
  assert.doesNotMatch(JSON.stringify(events), /owner@example|Bearer|accessToken/);
  const denied = new Error('scope caller denied');
  const blocked = serviceFixture({ router: { async assertScopeCaller() { throw denied; } } });
  await assert.rejects(blocked.service.getDisplayMetadataBatch([OTHER], CONVERSATION, PEER_OID), error => error === denied);
  assert.equal(events.length, 1, 'authorization denial does not inspect or log bot membership');
});

test('confirmed deprovisioned entries do not poison active batch results or weaken single/missing-bot checks', async () => {
  const fixture = serviceFixture({
    isDeprovisionedBot: botId => botId === OTHER,
    getBot: botId => botId === SOURCE || botId === TARGET
      ? { botAppId: botId, displayName: botId, status: botId === TARGET ? 'disabled' : 'active' }
      : undefined,
  });
  const result = await fixture.service.getDisplayMetadataBatch([SOURCE, OTHER, TARGET], CONVERSATION, PEER_OID);
  assert.equal(result.length, 3);
  assert.deepEqual(result[1], { botId: OTHER, online: null, status: 'deprovisioned' });
  assert.equal(result[0].online, false);
  assert.equal(result[2].online, false, 'disabled but registered is not deprovisioned');
  assert.equal(result[2].status, undefined);
  await assert.rejects(fixture.service.getDisplayMetadata(OTHER, CONVERSATION, PEER_OID), error => error.code === 'FORBIDDEN');
  await assert.rejects(
    fixture.service.getDisplayMetadataBatch([SOURCE, 'eeeeeeee-5555-4555-8555-555555555555'], CONVERSATION, PEER_OID),
    error => error.code === 'FORBIDDEN',
  );
});

test('Network reads share metadata but still read results and check durable eligibility each time', async () => {
  const writes = [];
  const reads = [];
  let eligibilityChecks = 0;
  let eligible = true;
  const central = {
    async registerBot(input) { writes.push(input); await delay(5); },
    async getCapabilityCard() { reads.push('card'); return undefined; },
    async getReception() { reads.push('reception'); return true; },
    async listMemberships() { reads.push('memberships'); return []; },
  };
  const { service } = serviceFixture({
    central,
    readNetworkUsers: async () => { eligibilityChecks++; return eligible ? [OTHER_OID] : []; },
  });
  const scoped = action => peerReadScope.run({ active: true, routing: new Map(), metadata: new Map() }, action);
  await scoped(async () => {
    await Promise.all([service.getCapabilityCard(SOURCE), service.getReception(SOURCE), service.listMemberships(SOURCE)]);
    assert.equal(writes.length, 1);
    assert.equal(reads.length, 3);
    await service.getCapabilityCard(SOURCE);
    await service.getReception(SOURCE);
    assert.equal(writes.length, 1);
    assert.equal(reads.length, 5, 'data results are not cached');
    eligible = false;
    assert.equal(await service.getReception(SOURCE), false);
    assert.equal(eligibilityChecks, 3, 'eligibility revocation inside a request remains effective');
    assert.equal(reads.length, 5);
  });
  await Promise.all([scoped(() => service.getCapabilityCard(SOURCE)), scoped(() => service.getCapabilityCard(SOURCE))]);
  assert.equal(writes.length, 3);
  await service.getCapabilityCard(SOURCE);
  await service.getCapabilityCard(SOURCE);
  assert.equal(writes.length, 5, 'unscoped callers still synchronize on every read');
});

test('Network metadata failure retries, target isolation, and changed/back-to-original payloads preserve write order', async () => {
  const writes = [];
  let name = 'Original';
  let fail = true;
  const failure = new Error('registration failed');
  const central = {
    async registerBot(input) {
      writes.push(`start:${input.displayName}`);
      await delay(5);
      if (fail) throw failure;
      writes.push(`end:${input.displayName}`);
    },
    async getCapabilityCard() { return undefined; },
  };
  const otherWrites = [];
  const otherCentral = { async registerBot(input) { otherWrites.push(input); }, async getCapabilityCard() { return undefined; } };
  const { service } = serviceFixture({
    central,
    getBot: botAppId => ({ botAppId, displayName: name }),
    router: { async forManagement(key) { return { central: key === 'prod' ? otherCentral : central }; } },
  });
  await peerReadScope.run({ active: true, routing: new Map(), metadata: new Map() }, async () => {
    const results = await Promise.allSettled([service.getCapabilityCard(SOURCE), service.getCapabilityCard(SOURCE)]);
    assert.ok(results.every(result => result.status === 'rejected' && result.reason === failure));
    assert.deepEqual(writes, ['start:Original']);
    fail = false;
    await service.getCapabilityCard(SOURCE);
    assert.deepEqual(writes, ['start:Original', 'start:Original', 'end:Original']);
    writes.length = 0;
    name = 'Changed';
    const changed = service.getCapabilityCard(SOURCE);
    name = 'Original';
    const original = service.getCapabilityCard(SOURCE);
    name = 'Changed';
    const changedAgain = service.getCapabilityCard(SOURCE);
    await Promise.all([changed, original, changedAgain]);
    assert.deepEqual(writes, ['start:Changed', 'end:Changed', 'start:Original', 'end:Original', 'start:Changed', 'end:Changed']);
    await service.getCapabilityCard(SOURCE, 'prod');
    assert.equal(otherWrites.length, 1, 'a different Peer target must synchronize independently');
    await service.getCapabilityCard(TARGET);
    assert.equal(writes.length, 8, 'another bot is independent');
  });
});

async function committedSend(fixture, clientMessageId, {
  conversationId = CONVERSATION,
  sourceBotId = SOURCE,
  targets = [TARGET],
  teamsMessageId = '789',
  teamsError,
  committed = true,
} = {}) {
  const responses = [];
  await handleOutbound(
    { emit: (_event, value) => responses.push(value) },
    { adapters: new Map([[sourceBotId, {
      async continueConversation(_bot, _ref, callback) {
        await callback({ async sendActivity(activity) {
          fixture.calls.push({ kind: 'display', conversationId, activity });
          if (teamsError) throw teamsError;
          return { id: teamsMessageId };
        } });
      },
    }]]) },
    { getByBotAppId: () => ({ botAppId: sourceBotId }) },
    sourceBotId,
    {
      requestId: `relay-${clientMessageId}`, clientMessageId, conversationId,
      serviceUrl: 'https://smba.trafficmanager.net/amer/',
      activity: {
        type: 'message', text: 'committed text',
        entities: targets.map(id => ({
          type: 'mention', text: '<at>Peer</at>', mentioned: { id: `28:${id}`, name: 'Peer' },
        })),
        channelData: { twinCommittedMessage: committed, twinPeerNetworkEnabled: true },
      },
    },
    fixture.service,
  );
  return responses;
}

test('Peer rate limit counts logical messages once and preserves Teams-first thread delivery', async t => {
  const logs = [];
  t.mock.method(log, 'info', (_message, fields) => logs.push(fields));
  const start = Date.UTC(2026, 10, 2, 8, 59, 50);
  let now = start;
  const f = serviceFixture({ now: () => now });
  const channel = '19:rate-channel@thread.tacv2';
  const conversationId = `${channel};messageid=789`;
  for (let i = 0; i < 60; i++) {
    const responses = await committedSend(f, `message-${i}`, {
      conversationId: i === 0 ? channel : conversationId, targets: [TARGET, OTHER],
    });
    assert.equal(responses.length, 2);
    assert.equal(responses[0].type, 'sendResult');
    assert.equal(responses[0].messageId, '789');
    assert.equal(responses[1].type, 'peerDeliveryAccepted');
    assert.equal(responses[1].accepted.length, 2);
  }
  assert.equal(f.calls.filter(c => c.kind === 'send').length, 120);
  await committedSend(f, 'message-0', { conversationId, targets: [OTHER, TARGET] });
  assert.equal(f.calls.filter(c => c.kind === 'send').length, 122, 'retry keeps existing backend idempotency');
  const before = f.calls.length;
  const responses = await committedSend(f, 'over-limit', { conversationId, targets: [TARGET, OTHER] });
  assert.equal(responses.length, 2);
  assert.equal(responses[0].type, 'sendResult');
  assert.equal(responses[0].messageId, '789');
  assert.equal(responses[0].error, undefined);
  assert.equal(responses[1].type, 'peerDeliveryFailed');
  assert.equal(responses[1].reason, 'rate-limited');
  assert.deepEqual(responses[1].failures.map(item => item.targetBotId), [TARGET, OTHER]);
  assert.deepEqual(f.calls.slice(before).map(c => c.kind), ['display', 'notice']);
  const notice = f.calls.find(c => c.kind === 'notice');
  assert.equal(notice.botId, SOURCE);
  assert.equal(notice.conversationId, conversationId);
  assert.match(notice.text, /60 Peer messages\/hour/);
  assert.ok(notice.text.includes(new Date(start + 3_600_000).toISOString()));
  assert.ok(logs.some(l => l?.backendState === 'rate-limited' && l?.displayState === 'posted'));
  now += 20_000;
  await committedSend(f, 'after-clock-hour', { conversationId });
  now = start + 3_600_000 - 1;
  await committedSend(f, 'still-blocked', { conversationId });
  assert.equal(f.calls.filter(c => c.kind === 'notice').length, 1);
  assert.equal(f.calls.filter(c => c.kind === 'send').length, 122);
  now++;
  await committedSend(f, 'at-expiry', { conversationId });
  assert.equal(f.calls.filter(c => c.kind === 'send').length, 123, 'exact one-hour boundary frees slots');
});

test('Peer quota and notices are separate for each sender, thread and chat, and reset on restart', async t => {
  t.mock.method(log, 'info', () => {});
  const f = serviceFixture();
  const first = '19:separate-channel@thread.tacv2;messageid=123';
  for (let i = 0; i < 60; i++) await committedSend(f, `scoped-${i}`, { conversationId: first });
  await committedSend(f, 'blocked', { conversationId: first });
  await committedSend(f, 'blocked', { conversationId: first.replace('123', '456') });
  await committedSend(f, 'blocked');
  await committedSend(f, 'blocked', { conversationId: first, sourceBotId: TARGET, targets: [SOURCE] });
  assert.equal(f.calls.filter(c => c.kind === 'send').length, 63);
  assert.equal(f.calls.filter(c => c.kind === 'notice').length, 1);
  const restarted = serviceFixture();
  await committedSend(restarted, 'blocked', { conversationId: first });
  assert.equal(restarted.calls.filter(c => c.kind === 'send').length, 1);
});

test('live admin policy changes the limit and can bypass it without clearing counted messages', async t => {
  const logs = [];
  t.mock.method(log, 'info', (_message, fields) => logs.push(fields));
  let now = 0;
  let policy = { enabled: true, perHour: 2 };
  const f = serviceFixture({ now: () => now, readMessageRateLimit: async () => ({ ...policy }) });
  await committedSend(f, 'one');
  now = 1_000;
  await committedSend(f, 'two');
  policy.perHour = 1;
  await committedSend(f, 'lowered');
  assert.equal(f.calls.filter(c => c.kind === 'send').length, 2);
  assert.match(f.calls.find(c => c.kind === 'notice').text, /1 Peer messages\/hour/);
  assert.equal(logs.find(l => l?.event === 'peer.rate-limit.blocked').retryAt, new Date(3_601_000).toISOString());
  now = 3_600_000;
  await committedSend(f, 'only-oldest-expired');
  assert.equal(f.calls.filter(c => c.kind === 'send').length, 2);
  policy.perHour = 2;
  await committedSend(f, 'raised');
  assert.equal(f.calls.filter(c => c.kind === 'send').length, 3);
  policy.enabled = false;
  for (let i = 0; i < 70; i++) await committedSend(f, `unlimited-${i}`);
  assert.equal(f.calls.filter(c => c.kind === 'send').length, 73);
  assert.equal(f.calls.filter(c => c.kind === 'notice').length, 1);
  policy.enabled = true;
  await committedSend(f, 'reenabled');
  assert.equal(f.calls.filter(c => c.kind === 'send').length, 73);
  now = 3_601_000;
  await committedSend(f, 'slot-recovered');
  assert.equal(f.calls.filter(c => c.kind === 'send').length, 74);
});

test('disabling rate limiting never bypasses the existing global Peer traffic switch', async t => {
  t.mock.method(log, 'info', () => {});
  t.mock.method(log, 'error', () => {});
  const f = serviceFixture({
    readMessagesEnabled: async () => false,
    readMessageRateLimit: async () => { assert.fail('traffic gate must win before reading rate policy'); },
  });
  const responses = await committedSend(f, 'traffic-off');
  assert.equal(responses[0].messageId, '789');
  assert.deepEqual(f.calls.map(c => c.kind), ['display']);
});

test('rate limiting disabled from startup does not allocate or retain any counter', async t => {
  t.mock.method(log, 'info', () => {});
  const f = serviceFixture({ readMessageRateLimit: async () => ({ enabled: false, perHour: 1 }) });
  for (let i = 0; i < 65; i++) await committedSend(f, `disabled-${i}`);
  assert.equal(f.calls.filter(c => c.kind === 'send').length, 65);
  assert.equal(f.calls.filter(c => c.kind === 'notice').length, 0);
  assert.equal(f.service.messageWindows.size, 0);
});

test('rate policy read failures block forwarding without changing successful Teams display', async t => {
  t.mock.method(log, 'info', () => {});
  const errors = [];
  t.mock.method(log, 'error', (_message, fields) => errors.push(fields));
  const f = serviceFixture({ readMessageRateLimit: async () => { throw new Error('policy unavailable'); } });
  const responses = await committedSend(f, 'policy-read-failed');
  assert.equal(responses.length, 2);
  assert.equal(responses[0].type, 'sendResult');
  assert.equal(responses[0].messageId, '789');
  assert.equal(responses[0].error, undefined);
  assert.equal(responses[1].type, 'peerDeliveryFailed');
  assert.equal(responses[1].reason, 'failed');
  assert.equal(responses[1].failures[0].targetBotId, TARGET);
  assert.deepEqual(f.calls.map(c => c.kind), ['display']);
  assert.equal(f.service.messageWindows.size, 0);
  assert.ok(errors.some(e => e?.event === 'peer.outbound.acceptance.failed' && e.errorMessage === 'policy unavailable'));
});

test('sliding expiry frees individual slots rather than starting a fresh fixed window', async t => {
  const logs = [];
  t.mock.method(log, 'info', (_message, fields) => logs.push(fields));
  let now = 0;
  const f = serviceFixture({ now: () => now });
  await committedSend(f, 'oldest');
  now = 1_800_000;
  for (let i = 1; i < 60; i++) await committedSend(f, `later-${i}`);
  await committedSend(f, 'first-over');
  now = 3_600_000;
  await committedSend(f, 'one-free-slot');
  await committedSend(f, 'not-a-fresh-window');
  assert.equal(f.calls.filter(c => c.kind === 'send').length, 61);
  assert.equal(logs.filter(l => l?.event === 'peer.rate-limit.blocked').at(-1).retryAt,
    new Date(5_400_000).toISOString());
  assert.equal(f.calls.filter(c => c.kind === 'notice').length, 1);
});

test('concurrent Peer sends reserve at most sixty slots and one notice before awaiting Teams', async t => {
  t.mock.method(log, 'info', () => {});
  let finishNotice;
  let notices = 0;
  const f = serviceFixture({ postNotice: () => {
    notices++;
    return new Promise(resolve => { finishNotice = resolve; });
  } });
  const pending = Promise.all(Array.from({ length: 70 }, (_, i) => committedSend(f, `parallel-${i}`)));
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(f.calls.filter(c => c.kind === 'display').length, 70);
  assert.equal(f.calls.filter(c => c.kind === 'send').length, 60);
  assert.equal(notices, 1);
  finishNotice('notice-completed');
  const results = await pending;
  assert.ok(results.every(responses => responses[0].type === 'sendResult'
    && responses[0].messageId === '789' && !responses[0].error));
  assert.equal(
    results.filter(responses => responses.length === 2 && responses[1].type === 'peerDeliveryAccepted'
      && responses[1].accepted.length === 1).length,
    60,
  );
  assert.equal(
    results.filter(responses => responses.length === 2 && responses[1].type === 'peerDeliveryFailed'
      && responses[1].reason === 'rate-limited').length,
    10,
  );
});

test('notice cooldown does not reset when a sliding-window slot frees or extend on denial', async t => {
  t.mock.method(log, 'info', () => {});
  let now = 0;
  const f = serviceFixture({ now: () => now });
  for (let i = 0; i < 60; i++) await committedSend(f, `first-${i}`);
  now = 1_000;
  await committedSend(f, 'first-denial');
  now = 3_600_000;
  for (let i = 0; i < 60; i++) await committedSend(f, `second-${i}`);
  await committedSend(f, 'second-denial');
  assert.equal(f.calls.filter(c => c.kind === 'notice').length, 1);
  now = 3_601_000;
  await committedSend(f, 'cooldown-expired');
  assert.equal(f.calls.filter(c => c.kind === 'notice').length, 2);
  assert.ok(f.calls.filter(c => c.kind === 'notice').at(-1).text.includes(new Date(7_200_000).toISOString()));
  now = 7_201_000;
  await committedSend(f, 'new-scope', { conversationId: '19:another-chat@thread.v2' });
  assert.equal(f.service.messageWindows.size, 1, 'quiet expired scopes are evicted on later requests');
});

test('notice failures are logged once without retries or changing successful Teams results', async t => {
  t.mock.method(log, 'info', () => {});
  const errors = [];
  t.mock.method(log, 'error', (_message, fields) => errors.push(fields));
  for (const emptyId of [false, true]) {
    let attempts = 0;
    const f = serviceFixture({ postNotice: async () => {
      attempts++;
      if (emptyId) return '';
      throw new Error('notice unavailable');
    } });
    for (let i = 0; i < 60; i++) await committedSend(f, `failure-${i}`);
    for (let i = 0; i < 3; i++) {
      const responses = await committedSend(f, `denied-${i}`);
      assert.equal(responses.length, 2);
      assert.equal(responses[0].type, 'sendResult');
      assert.equal(responses[0].messageId, '789');
      assert.equal(responses[0].error, undefined);
      assert.equal(responses[1].type, 'peerDeliveryFailed');
      assert.equal(responses[1].reason, 'rate-limited');
    }
    assert.equal(attempts, 1);
    assert.equal(f.calls.filter(c => c.kind === 'send').length, 60);
  }
  assert.equal(errors.length, 2);
  assert.ok(errors.every(e => e.event === 'peer.rate-limit.notice.failed' && e.errorStack
    && e.sourceBotId === SOURCE && e.conversationId === CONVERSATION));
});

test('legacy Peer sends share the committed quota while failed Teams sends and non-Peer posts do not count', async t => {
  t.mock.method(log, 'info', () => {});
  t.mock.method(log, 'warn', () => {});
  const f = serviceFixture();
  await committedSend(f, 'display-failed', { teamsError: new Error('Teams offline') });
  for (let i = 0; i < 59; i++) await committedSend(f, `normal-${i}`);
  for (const options of [{ targets: [] }, { targets: [SOURCE] }, { committed: false }]) {
    await committedSend(f, 'teams-only', options);
  }
  const accepted = await f.service.sendFromLaptop(SOURCE, {
    requestId: 'legacy-slot', conversationId: CONVERSATION, targetBotId: TARGET, text: 'last slot',
  });
  assert.equal(accepted.metadata.peerStatus, 'accepted');
  const limited = await f.service.sendFromLaptop(SOURCE, {
    requestId: 'legacy-over', conversationId: CONVERSATION, targetBotId: TARGET, text: 'still displayed',
  });
  assert.equal(limited.metadata.teamsMessageId, 'teams-message-1');
  assert.equal(limited.metadata.peerStatus, 'rate-limited');
  assert.equal(f.calls.filter(c => c.kind === 'send').length, 60);
  assert.deepEqual(f.calls.slice(-2).map(c => c.kind), ['mention', 'notice']);
  await committedSend(f, 'normal-over');
  assert.equal(f.calls.filter(c => c.kind === 'notice').length, 1);
});

test('unknown routing metadata is ignored for Message and Task admission, deduplication and replay', async () => {
  for (const isTask of [false, true]) {
    const f = serviceFixture();
    const request = {
      message: textMessage(`additive-routing-${isTask}`),
      metadata: { ...routing(), future: { version: 2 } },
      ...(isTask ? { configuration: { returnImmediately: true } } : {}),
    };
    const first = await f.service.acceptFromPeer(request, PEER_OID);
    const duplicate = await f.service.acceptFromPeer({
      ...request, metadata: { ...routing(), future: 'changed optional metadata' },
    }, PEER_OID);
    assert.equal(isTask ? duplicate.id : duplicate.messageId, isTask ? first.id : first.messageId);
    const stored = isTask
      ? await f.tasks.get(first.id)
      : await f.inbox.get(TARGET, request.message.messageId);
    assert.equal(stored.senderBotId, SOURCE);
    assert.equal(stored.targetBotId, TARGET);
    assert.equal(stored.scopeId, CONVERSATION);
    assert.equal('senderOwnerOid' in stored, false);
    assert.equal('future' in stored, false);
    f.connect();
    await f.service.deliverPending(TARGET);
    const delivered = f.events.find(event => event.event === (isTask ? 'peerTask' : 'peerMessage')).value;
    assert.equal(delivered.senderBotId, SOURCE);
    assert.equal('senderOwnerOid' in delivered, false);
    assert.equal('future' in delivered, false);
  }
});

test('additive metadata does not bypass known-field validation or authenticated Peer scope', async () => {
  for (const [key, value] of [
    [PEER_ROUTING_METADATA.senderBotId, undefined],
    [PEER_ROUTING_METADATA.senderBotId, 'invalid-guid'],
    [PEER_ROUTING_METADATA.targetBotId, []],
    [PEER_ROUTING_METADATA.scopeId, ''],
    [PEER_ROUTING_METADATA.requestId, 123],
    [PEER_ROUTING_METADATA.centralTaskId, {}],
  ]) {
    const f = serviceFixture();
    await assert.rejects(f.service.acceptFromPeer({
      message: textMessage('invalid-known-routing'),
      metadata: { ...routing(), future: true, [key]: value },
    }, PEER_OID), error => error instanceof PeerRequestError
      && error.code === 'BAD_REQUEST' && error.message.includes(key));
  }
  const f = serviceFixture({
    router: {
      async assertScopeCaller(_scope, caller) {
        assert.equal(caller, OTHER_OID);
        throw new PeerRequestError('FORBIDDEN', 'untrusted caller');
      },
    },
  });
  await assert.rejects(f.service.acceptFromPeer({
    message: textMessage('untrusted-additive-routing'),
    metadata: { ...routing(), future: { callerOid: PEER_OID } },
  }, OTHER_OID), error => error instanceof PeerRequestError && error.code === 'FORBIDDEN');
  assert.equal(await f.inbox.get(TARGET, 'untrusted-additive-routing'), undefined);
});

test('Peer counters count successful acknowledgements and new inbox entries, excluding blocks and failed sends', async () => {
  const counts = () => ({
    sent: messageStats.snapshot().bots.find(bot => bot.botAppId === SOURCE)?.cumulative.peer.sent ?? 0,
    received: messageStats.snapshot().bots.find(bot => bot.botAppId === TARGET)?.cumulative.peer.received ?? 0,
  });
  const before = counts();
  const fixture = serviceFixture();
  const input = { clientMessageId: 'stats-message', conversationId: CONVERSATION, text: 'stats message',
    targets: [{ targetBotId: TARGET, requestId: 'stats-send-once' }] };
  await fixture.service.sendMentionsFromOutbound(SOURCE, input);
  await fixture.service.sendMentionsFromOutbound(SOURCE, input);
  assert.equal(counts().sent - before.sent, 2);
  const request = { message: textMessage('stats-inbox-once'), metadata: routing() };
  await fixture.service.acceptFromPeer(request, PEER_OID);
  await fixture.service.acceptFromPeer(request, PEER_OID);
  await new Promise(resolve => setImmediate(resolve));
  fixture.connect();
  await fixture.service.deliverPending(TARGET);
  assert.equal(counts().received - before.received, 1);
  const blocked = serviceFixture({ getBot: botAppId => ({
    botAppId, adminPeerSendEnabled: false, adminPeerReceiveEnabled: false,
  }) });
  await assert.rejects(blocked.service.sendMentionsFromOutbound(SOURCE, input), /not permitted/);
  await assert.rejects(blocked.service.acceptFromPeer({
    ...request, message: textMessage('stats-blocked'),
  }, PEER_OID), /not permitted/);
  const failed = serviceFixture({ central: {
    async registerBot() {},
    async sendMessage() { throw new Error('Peer unavailable'); },
  } });
  await assert.rejects(failed.service.sendMentionsFromOutbound(SOURCE, {
    ...input, targets: [{ targetBotId: TARGET, requestId: 'stats-failed' }],
  }), /Peer unavailable/);
  assert.deepEqual(counts(), { sent: before.sent + 2, received: before.received + 1 });
});

test('effective reception reads the current owner allowlist without changing the saved preference', async () => {
  let users = [OTHER_OID];
  let preference = true;
  let preferenceReads = 0;
  const fixture = serviceFixture({
    readNetworkUsers: async () => users,
    central: {
      async registerBot() {},
      async getReception() { preferenceReads++; return preference; },
      async setReception() { assert.fail('eligibility must not overwrite owner preference'); },
    },
  });
  assert.equal(await fixture.service.getReception(TARGET), true);
  users = [];
  assert.equal(await fixture.service.getReception(TARGET), false);
  assert.equal(preferenceReads, 1, 'removed owners are denied before the stored switch is read');
  for (const entry of ['OWNER@EXAMPLE.TEST', OTHER_OID.toUpperCase(), '*@example.test']) {
    users = [entry];
    assert.equal(await fixture.service.getReception(TARGET), true);
  }
  preference = false;
  users = [];
  assert.equal(await fixture.service.getReception(TARGET), false);
  users = [OTHER_OID];
  assert.equal(await fixture.service.getReception(TARGET), false, 're-adding an owner preserves their OFF choice');
});

test('allowlist removal rejects new Peer messages/tasks and queued delivery without a client reconnect', async () => {
  let users = [OTHER_OID];
  const fixture = serviceFixture({ readNetworkUsers: async () => users });
  await fixture.service.acceptFromPeer({
    message: textMessage('allowlist-pending-message'), metadata: routing(),
  }, PEER_OID);
  const task = await fixture.service.acceptFromPeer({
    message: textMessage('allowlist-pending-task'), metadata: routing(), configuration: { returnImmediately: true },
  }, PEER_OID);
  await new Promise(resolve => setImmediate(resolve));
  fixture.connect();
  users = [];
  for (const isTask of [false, true]) {
    await assert.rejects(fixture.service.acceptFromPeer({
      message: textMessage(`allowlist-denied-${isTask}`), metadata: routing(),
      configuration: { returnImmediately: isTask },
    }, PEER_OID), e => e.code === 'FORBIDDEN' && /reception is not permitted/.test(e.message));
  }
  await fixture.service.deliverPending(TARGET);
  assert.equal(fixture.events.length, 0);
  assert.equal((await fixture.inbox.listPending(TARGET)).length, 1);
  assert.equal((await fixture.tasks.get(task.id)).state, TaskState.TASK_STATE_SUBMITTED);
  users = [OTHER_OID];
  await fixture.service.deliverPending(TARGET);
  assert.equal(fixture.events.filter(event => event.event === 'peerMessage').length, 1);
  assert.equal(fixture.events.filter(event => event.event === 'peerTask').length, 1);
});

test('allowlist read failures fail closed and log instead of reusing a previous allow decision', async t => {
  let unavailable = false;
  const logged = [];
  t.mock.method(log, 'error', (_message, fields) => logged.push(fields));
  const fixture = serviceFixture({
    readNetworkUsers: async () => {
      if (unavailable) throw new Error('allowlist storage unavailable');
      return [OTHER_OID];
    },
  });
  assert.equal(await fixture.service.getReception(TARGET), true);
  unavailable = true;
  await assert.rejects(fixture.service.getReception(TARGET), e => e.code === 'UNAVAILABLE');
  await assert.rejects(fixture.service.acceptFromPeer({
    message: textMessage('allowlist-read-failed'), metadata: routing(),
  }, PEER_OID), e => e.code === 'UNAVAILABLE');
  assert.equal((await fixture.inbox.listPending(TARGET)).length, 0);
  assert.equal(logged.filter(entry => entry?.event === 'peer.reception.allowlist.unavailable').length, 2);
});

test('global message gate blocks admission while leaving metadata observation available', async () => {
  const fixture = serviceFixture({ readMessagesEnabled: async () => false });
  await fixture.service.observeAuthenticatedInbound(
    { botAppId: SOURCE, displayName: 'Source Twin' },
    CONVERSATION,
  );
  assert.equal(fixture.calls.some(call => call.kind === 'participation'), true);
  await assert.rejects(
    fixture.service.sendText(SOURCE, {
      targetBotIds: [TARGET],
      conversationId: CONVERSATION,
      text: 'blocked',
      requestId: 'blocked-request',
    }),
    /message delivery is disabled/,
  );
});

test('trusted central sender identity survives durable inbox and Task delivery to the laptop', async () => {
  const entities = new Map();
  const key = (partition, row) => `${partition}\0${row}`;
  const inbox = new TablePeerInboxStore({
    async createEntity(entity) {
      entities.set(key(entity.partitionKey, entity.rowKey), structuredClone(entity));
    },
    async getEntity(partition, row) {
      const entity = entities.get(key(partition, row));
      if (!entity) throw Object.assign(new Error('not found'), { statusCode: 404 });
      return structuredClone(entity);
    },
    async *listEntities() { yield* entities.values(); },
    async updateEntity(entity) {
      Object.assign(entities.get(key(entity.partitionKey, entity.rowKey)), entity);
    },
  });
  const f = serviceFixture({ inbox });
  const metadata = {
    ...routing(), [PEER_ROUTING_METADATA.senderOwnerOid]: OTHER_OID,
  };
  await f.service.acceptFromPeer({ message: textMessage('owner-attribution'), metadata }, PEER_OID);
  const stored = await f.inbox.get(TARGET, 'owner-attribution');
  assert.equal(stored.senderOwnerOid, OTHER_OID);
  f.connect();
  await f.service.deliverPending(TARGET);
  const delivered = f.events.find(event => event.event === 'peerMessage').value;
  assert.equal(delivered.senderBotId, SOURCE);
  assert.equal('senderDisplayName' in delivered, false);
  assert.equal(delivered.senderOwnerOid, OTHER_OID);
  await f.service.acceptFromPeer({
    message: textMessage('owner-task'), metadata, configuration: { returnImmediately: true },
  }, PEER_OID);
  await new Promise(resolve => setImmediate(resolve));
  const task = f.events.find(event => event.event === 'peerTask').value;
  assert.equal(task.senderOwnerOid, OTHER_OID);
  assert.equal('senderDisplayName' in task, false);
  await assert.rejects(f.service.acceptFromPeer({
    message: textMessage('invalid-owner'),
    metadata: { ...routing(), [PEER_ROUTING_METADATA.senderOwnerOid]: 'spoof' },
  }, PEER_OID), /senderOwnerOid/);
});

test('admin send OFF wins before global policy, Teams display and every outbound entry point', async t => {
  const logged = [];
  t.mock.method(log, 'info', (_message, fields) => logged.push(fields));
  const fixture = serviceFixture({
    getBot: botAppId => ({ botAppId, adminPeerSendEnabled: false }),
    readMessagesEnabled: async () => { throw new Error('lower-priority policy must not be read'); },
  });
  const input = { conversationId: CONVERSATION, targetBotId: TARGET, text: 'not logged', requestId: 'blocked-send' };
  for (const operation of [
    () => fixture.service.sendFromLaptop(SOURCE, input),
    () => fixture.service.sendMentionsFromOutbound(SOURCE, {
      ...input, clientMessageId: input.requestId, targets: [{ requestId: input.requestId, targetBotId: TARGET }],
    }),
    () => fixture.service.startTaskFromLaptop(SOURCE, input),
    () => fixture.service.getTaskFromLaptop(SOURCE, 'task', CONVERSATION),
    () => fixture.service.listTasksFromLaptop(SOURCE, input),
    () => fixture.service.cancelTaskFromLaptop(SOURCE, 'task', CONVERSATION),
    () => fixture.service.updateTaskFromLaptop(SOURCE, { taskId: 'task', sequence: 1, state: 'working' }),
  ]) {
    await assert.rejects(operation(), e => e.code === 'FORBIDDEN' && e.message === 'Peer traffic is not permitted');
  }
  assert.equal(fixture.calls.length, 0);
  const blocks = logged.filter(entry => entry?.event === 'peer.admin-policy.blocked');
  assert.equal(blocks.length, 7);
  assert.ok(blocks.every(entry => entry.botAppId === SOURCE && entry.direction === 'send'));
  assert.equal(blocks[0].requestId, input.requestId);
  assert.equal(blocks[0].conversationId, CONVERSATION);
  assert.doesNotMatch(JSON.stringify(blocks), /not logged/);
});

test('admin receive OFF blocks text and tasks before owner reception, deduplication and storage', async t => {
  const logged = [];
  t.mock.method(log, 'info', (_message, fields) => logged.push(fields));
  const fixture = serviceFixture({
    getBot: botAppId => ({ botAppId, adminPeerReceiveEnabled: false }),
    readNetworkUsers: async () => { throw new Error('lower-priority allowlist must not be read'); },
    reception: false,
    readMessagesEnabled: async () => false,
  });
  for (const task of [false, true]) {
    await assert.rejects(fixture.service.acceptFromPeer({
      message: textMessage(`blocked-${task}`), metadata: routing(),
      configuration: { returnImmediately: task },
    }, PEER_OID), e => e.code === 'FORBIDDEN' && e.message === 'Peer traffic is not permitted');
  }
  assert.equal(fixture.calls.length, 0);
  assert.equal((await fixture.inbox.listPending(TARGET)).length, 0);
  assert.equal((await fixture.tasks.listForBot(TARGET)).length, 0);
  const blocks = logged.filter(entry => entry?.event === 'peer.admin-policy.blocked');
  assert.equal(blocks.length, 2);
  assert.ok(blocks.every(entry => entry.botAppId === TARGET && entry.direction === 'receive'
    && entry.sourceBotId === SOURCE && entry.peerMessageId));
});

test('directions are independent and admin ON never bypasses global or owner policy', async () => {
  const fixture = serviceFixture({
    getBot: botAppId => ({
      botAppId, adminPeerSendEnabled: botAppId === SOURCE, adminPeerReceiveEnabled: botAppId === TARGET,
    }),
  });
  await fixture.service.sendMentionsFromOutbound(SOURCE, {
    clientMessageId: 'direction-test',
    conversationId: CONVERSATION, text: 'send with reception off',
    targets: [{ requestId: 'direction-test', targetBotId: TARGET }],
  });
  fixture.connect();
  await fixture.service.acceptFromPeer({ message: textMessage('receive-with-send-off'), metadata: routing() }, PEER_OID);
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(fixture.calls.filter(call => call.kind === 'send').length, 1);
  assert.equal(fixture.events.filter(event => event.event === 'peerMessage').length, 1);
  for (const overrides of [{ readMessagesEnabled: async () => false }, { reception: false }]) {
    const denied = serviceFixture({
      ...overrides, getBot: botAppId => ({ botAppId, adminPeerSendEnabled: true, adminPeerReceiveEnabled: true }),
    });
    await assert.rejects(denied.service.acceptFromPeer({
      message: textMessage('other-policy'), metadata: routing(),
    }, PEER_OID), /disabled/);
    assert.equal((await denied.inbox.listPending(TARGET)).length, 0);
  }
});

test('policy is refreshed on retries and reconnect, with durable work preserved while blocked', async () => {
  let durableReceive = true;
  const options = {
    readBotPolicy: async botAppId => ({
      botAppId, ownerOid: OTHER_OID, ownerUpn: 'owner@example.test', status: 'active',
      adminPeerReceiveEnabled: durableReceive,
    }),
    getBot: botAppId => ({ botAppId, adminPeerReceiveEnabled: true }),
  };
  const fixture = serviceFixture(options);
  await fixture.service.acceptFromPeer({ message: textMessage('pending-message'), metadata: routing() }, PEER_OID);
  const task = await fixture.service.acceptFromPeer({
    message: textMessage('pending-task'), metadata: routing(), configuration: { returnImmediately: true },
  }, PEER_OID);
  await new Promise(resolve => setImmediate(resolve));
  durableReceive = false;
  const restarted = serviceFixture({ ...options, inbox: fixture.inbox, tasks: fixture.tasks });
  restarted.connect();
  await restarted.service.deliverPending(TARGET);
  assert.equal(restarted.events.length, 0);
  assert.equal((await fixture.inbox.listPending(TARGET)).length, 1);
  assert.equal((await fixture.tasks.get(task.id)).state, TaskState.TASK_STATE_SUBMITTED);
  // The timer and reconnect paths share these methods; neither can bypass the gate.
  await assert.rejects(restarted.service.attemptDelivery((await fixture.inbox.listPending(TARGET))[0]), /not permitted/);
  await assert.rejects(restarted.service.recoverTask(await fixture.tasks.get(task.id)), /not permitted/);
  durableReceive = true;
  await restarted.service.deliverPending(TARGET);
  assert.equal(restarted.events.filter(event => event.event === 'peerMessage').length, 1);
  assert.equal(restarted.events.filter(event => event.event === 'peerTask').length, 1);
});

test('unreadable durable bot policy fails closed instead of using cached permission', async t => {
  const errors = [];
  t.mock.method(log, 'error', (_message, fields) => errors.push(fields));
  const fixture = serviceFixture({
    readBotPolicy: async () => { throw new Error('registry unavailable'); },
  });
  await assert.rejects(fixture.service.sendFromLaptop(SOURCE, {
    conversationId: CONVERSATION, targetBotId: TARGET, text: 'hello', requestId: 'policy-read',
  }), e => e.code === 'UNAVAILABLE');
  await assert.rejects(fixture.service.acceptFromPeer({
    message: textMessage('read-failed'), metadata: routing(),
  }, PEER_OID), e => e.code === 'UNAVAILABLE');
  assert.equal(fixture.calls.length, 0);
  assert.equal(fixture.events.length, 0);
  assert.equal(errors.filter(entry => entry?.event === 'peer.admin-policy.unavailable').length, 2);
});

test('point policy reads reject missing/deprovisioned bots despite an active metadata cache', async () => {
  for (const policy of [null, { botAppId: SOURCE, status: 'deprovisioned' }]) {
    const reads = [];
    const fixture = serviceFixture({ readBotPolicy: async id => { reads.push(id); return policy; } });
    await assert.rejects(fixture.service.sendFromLaptop(SOURCE, {
      conversationId: CONVERSATION, targetBotId: TARGET, text: 'blocked', requestId: 'missing-policy',
    }), e => e.code === 'FORBIDDEN');
    assert.deepEqual(reads, [SOURCE]);
    assert.equal(fixture.calls.length, 0);
  }
});

test('send policy is rechecked after slow qualification before posting Teams', async () => {
  let allowed = true;
  const fixture = serviceFixture({
    getBot: botAppId => ({ botAppId, adminPeerSendEnabled: allowed }),
    central: {
      async registerBot() {},
      async listPeers() {
        allowed = false;
        return [{ botId: TARGET, displayName: 'Target' }];
      },
    },
  });
  await assert.rejects(fixture.service.sendFromLaptop(SOURCE, {
    conversationId: CONVERSATION, targetBotId: TARGET, text: 'hello', requestId: 'changed-mid-send',
  }), /not permitted/);
  assert.equal(fixture.calls.length, 0);
});

test('Task results cannot bypass send OFF through updates, polling or display recovery', async () => {
  let allowed = true;
  let displayAvailable = false;
  let displays = 0;
  const fixture = serviceFixture({
    getBot: botAppId => ({ botAppId, adminPeerSendEnabled: allowed }),
    postMention: async () => {
      displays++;
      if (!displayAvailable) throw new Error('display offline');
      return 'recovered-display';
    },
  });
  const task = await fixture.service.acceptFromPeer({
    message: textMessage('result-policy'), metadata: routing(), configuration: { returnImmediately: true },
  }, PEER_OID);
  fixture.connect();
  await fixture.service.deliverPending(TARGET);
  allowed = false;
  const update = { taskId: task.id, sequence: 2, state: 'completed', text: 'model result' };
  await assert.rejects(fixture.service.updateTaskFromLaptop(TARGET, update), /not permitted/);
  await assert.rejects(fixture.service.getTaskForPeer(task.id, PEER_OID), /not permitted/);
  assert.equal(displays, 0);
  allowed = true;
  await assert.rejects(fixture.service.updateTaskFromLaptop(TARGET, update), /display offline/);
  assert.equal((await fixture.tasks.get(task.id)).state, TaskState.TASK_STATE_COMPLETED);
  allowed = false;
  await fixture.service.deliverPending(TARGET);
  assert.equal(displays, 1);
  assert.equal((await fixture.tasks.get(task.id)).resultTeamsMessageId, undefined);
  allowed = true;
  displayAvailable = true;
  await fixture.service.deliverPending(TARGET);
  assert.equal(displays, 2);
  assert.equal((await fixture.tasks.get(task.id)).resultTeamsMessageId, 'recovered-display');
});

test('receive OFF also blocks Task query and cancellation exchanges', async () => {
  let allowed = true;
  const fixture = serviceFixture({
    getBot: botAppId => ({ botAppId, adminPeerReceiveEnabled: allowed }),
  });
  const task = await fixture.service.acceptFromPeer({
    message: textMessage('query-policy'), metadata: {
      ...routing(), [PEER_ROUTING_METADATA.centralTaskId]: 'central-policy-task',
    }, configuration: { returnImmediately: true },
  }, PEER_OID);
  await new Promise(resolve => setImmediate(resolve));
  allowed = false;
  for (const operation of [
    () => fixture.service.getTaskFromLaptop(SOURCE, task.id, CONVERSATION),
    () => fixture.service.listTasksFromLaptop(SOURCE, { conversationId: CONVERSATION }),
    () => fixture.service.cancelTaskFromLaptop(SOURCE, task.id, CONVERSATION),
    () => fixture.service.getTaskForPeer(task.id, PEER_OID),
    () => fixture.service.cancelTaskForPeer(task.id, {
      ...routing(), [PEER_ROUTING_METADATA.centralTaskId]: 'central-policy-task',
    }, PEER_OID),
  ]) {
    await assert.rejects(operation(), /not permitted/);
  }
  assert.equal((await fixture.tasks.get(task.id)).state, TaskState.TASK_STATE_SUBMITTED);
  assert.equal(fixture.events.length, 0);
});

test('channel membership is shared across threads while Peer messages keep separate destinations', async () => {
  const f = serviceFixture({
    deliveryContext: (_bot, conversationId) => ({
      kind: 'channel', channelId: conversationId.split(';')[0], tenantId: TENANT,
      serviceUrl: 'https://smba.trafficmanager.net/amer/',
    }),
  });
  const channel = '19:peer-channel@thread.tacv2';
  for (const root of ['123', '456']) {
    const conversationId = `${channel};messageid=${root}`;
    await f.service.observeAuthenticatedInbound({ botAppId: SOURCE, displayName: 'Source' }, conversationId);
    await f.service.sendMentionsFromOutbound(SOURCE, {
      clientMessageId: 'same-key',
      conversationId, text: 'hello', targets: [{ requestId: 'same-key', targetBotId: TARGET }],
    });
  }
  assert.deepEqual(f.calls.filter(c => c.kind === 'participation').map(c => c.scopeId), [channel, channel]);
  const sends = f.calls.filter(c => c.kind === 'send');
  assert.notEqual(sends[0].message.contextId, sends[1].message.contextId);
  assert.notEqual(sends[0].message.messageId, sends[1].message.messageId);
  f.connect();
  for (const send of sends) {
    assert.equal(send.route.scopeId, channel);
    await f.service.acceptFromPeer({
      message: send.message, metadata: { ...routing(), [PEER_ROUTING_METADATA.scopeId]: channel },
    }, PEER_OID);
  }
  await new Promise(resolve => setImmediate(resolve));
  assert.deepEqual(f.events.filter(e => e.event === 'peerMessage').map(e => e.value.conversationId),
    [`${channel};messageid=123`, `${channel};messageid=456`]);
  assert.equal(f.events[0].value.channelContext.kind, 'channel');
  await assert.rejects(f.service.acceptFromPeer({
    message: { ...sends[0].message, messageId: 'wrong-channel' },
    metadata: { ...routing(), [PEER_ROUTING_METADATA.scopeId]: '19:other@thread.tacv2' },
  }, PEER_OID), /within its channel/);
});

test('explicit text posts Teams first and reports forwarding failure as partial success', async () => {
  const f = serviceFixture({
    postMention: async () => '789',
    central: {
      async registerBot() {},
      async listPeers() { return [{ botId: TARGET, displayName: 'Target' }]; },
      async sendMessage(message, route) {
        assert.equal(route.scopeId, '19:peer-channel@thread.tacv2');
        assert.equal(message.metadata[PEER_MESSAGE_METADATA.conversationId], '19:peer-channel@thread.tacv2;messageid=789');
        throw new Error('Peer offline');
      },
    },
  });
  const result = await f.service.sendFromLaptop(SOURCE, {
    conversationId: '19:peer-channel@thread.tacv2', targetBotId: TARGET, requestId: 'root', text: 'hello',
  });
  assert.equal(result.metadata.teamsMessageId, '789');
  assert.equal(result.metadata.peerStatus, 'failed');
  assert.match(result.parts[0].content.value, /Peer forwarding failed/);
});

test('channel reference uses only this bots authenticated same-channel evidence', () => {
  state.conversationRefs.clear();
  const channel = '19:peer-channel@thread.tacv2';
  const id = `${channel};messageid=123`;
  const ref = {
    channelId: 'msteams', serviceUrl: 'https://smba.trafficmanager.net/amer/',
    agent: { id: `28:${TARGET}`, name: 'Target', role: 'bot' },
    activityId: 'old-activity',
    conversation: { id, tenantId: TENANT, conversationType: 'channel' },
    memberContext: { botAppId: TARGET, tenantId: TENANT, conversationId: id,
      scope: 'team', teamId: '19:team@thread.tacv2', channelId: channel },
  };
  state.conversationRefs.set(refCacheKey(TARGET, id), ref);
  const derived = exactPeerRef(TARGET, `${channel};messageid=456`, TENANT);
  assert.equal(derived.conversation.id, `${channel};messageid=456`);
  assert.equal(derived.activityId, undefined);
  assert.equal(derived.agent.id, `28:${TARGET}`);
  assert.equal(state.conversationRefs.size, 1);
  assert.throws(() => exactPeerRef(SOURCE, `${channel};messageid=456`, TENANT), /unavailable/);
  assert.throws(() => exactPeerRef(TARGET, '19:other@thread.tacv2;messageid=456', TENANT), /unavailable/);
  assert.throws(() => exactPeerRef(TARGET, `${channel};messageid=456`, OTHER_OID), /unavailable/);
  state.conversationRefs.clear();
});

test('channel metadata callback requires authenticated Peer scope and locally owned Bot context', async t => {
  const channel = '19:names@thread.tacv2';
  let reads = 0;
  const metadata = { teamId: TENANT, teamName: 'Team', channelId: channel,
    channelName: null, channelNameStatus: 'default' };
  const fixture = serviceFixture({
    router: { async assertScopeCaller(scope, oid) {
      if (scope !== channel || oid !== PEER_OID) throw new PeerRequestError('FORBIDDEN', 'wrong scope');
    } },
    readChannelMetadata: async () => { reads++; return { metadata }; },
  });
  const app = express();
  app.use(express.json());
  mountPeerA2ARoute(app, new PeerBearerAuthenticator({
    tenantId: TENANT, audience: RELAY_AUDIENCE, callerOid: PEER_OID,
    verify: async token => ({ tid: TENANT, oid: token === 'allowed' ? PEER_OID : OTHER_OID }),
  }), fixture.service, 'https://relay.test');
  const server = createServer(app);
  const base = await listen(server);
  t.after(() => new Promise(resolve => server.close(resolve)));
  const read = (bot = SOURCE, scope = channel, token = 'allowed') => fetch(
    `${base}/peer/channel-metadata?${new URLSearchParams({ botId: bot, scopeId: scope })}`,
    { headers: token ? { Authorization: `Bearer ${token}` } : {} },
  );
  assert.equal((await read(SOURCE, channel, '')).status, 401);
  assert.equal((await read(SOURCE, channel, 'wrong')).status, 401);
  assert.equal((await read(SOURCE, 'other-channel')).status, 403);
  assert.equal((await read(OTHER)).status, 403);
  assert.equal(reads, 0);
  const response = await read();
  assert.equal(response.status, 200);
  assert.deepEqual(await response.json(), metadata);
  assert.equal(reads, 1);
});

test('channel metadata callback maps missing Teams context to 404, unconfigured scope to 403, and cooldown to 429', async t => {
  const channel = '19:status-map@thread.tacv2';
  let mode = 'qual';
  const fixture = serviceFixture({
    router: {
      async assertScopeCaller() {
        if (mode === 'unconfigured') throw new PeerRouteNotConfiguredError('not configured');
      },
    },
    assertReference: () => {
      if (mode === 'qual') throw new PeerQualificationError('fresh authenticated Teams context is unavailable');
    },
    readChannelMetadata: async () => {
      if (mode === 'ctx') return { error: { code: 'CONTEXT_UNAVAILABLE', message: 'missing context' } };
      if (mode === 'missing') return { error: { code: 'CHANNEL_NOT_FOUND', message: 'Channel missing from connector team list' } };
      if (mode === 'rate') return { error: { code: 'RATE_LIMITED', message: 'cooling down' } };
      return { error: { code: 'UPSTREAM_FAILED', message: 'connector down' } };
    },
  });
  const app = express();
  app.use(express.json());
  mountPeerA2ARoute(app, new PeerBearerAuthenticator({
    tenantId: TENANT, audience: RELAY_AUDIENCE, callerOid: PEER_OID,
    verify: async () => ({ tid: TENANT, oid: PEER_OID }),
  }), fixture.service, 'https://relay.test');
  const server = createServer(app);
  const base = await listen(server);
  t.after(() => new Promise(resolve => server.close(resolve)));
  for (const [nextMode, expected] of [
    ['qual', 404],
    ['unconfigured', 403],
    ['ctx', 404],
    ['missing', 404],
    ['rate', 429],
    ['upstream', 503],
  ]) {
    mode = nextMode;
    const res = await fetch(
      `${base}/peer/channel-metadata?${new URLSearchParams({ botId: SOURCE, scopeId: channel })}`,
      { headers: { Authorization: 'Bearer allowed' } },
    );
    assert.equal(res.status, expected, `mode=${nextMode}`);
  }
});

test('channel tracked Tasks fail before display rather than opening a wrong-thread session', async () => {
  const fixture = serviceFixture();
  await assert.rejects(fixture.service.startTaskFromLaptop(SOURCE, {
    conversationId: '19:channel@thread.tacv2;messageid=123', targetBotId: TARGET,
    requestId: 'task', text: 'Work',
  }), /Channel tracked Tasks are not supported/);
  assert.deepEqual(fixture.calls, []);
});

test('peer directory client accepts legacy responses and optional online snapshots', async () => {
  const client = new A2APeerCentralClient('https://peer.example.test', {}, 'api://peer');
  let entry = { botId: TARGET, displayName: 'Target Twin' };
  const queries = [];
  client.request = async path => {
    queries.push(new URL(path, 'https://peer.test').searchParams.get('includePresence'));
    return { json: async () => ({ peers: [entry] }) };
  };
  for (const online of [undefined, true, false, null]) {
    entry = { botId: TARGET, displayName: 'Target Twin', online, futureField: 'ignored' };
    assert.deepEqual(await client.listPeers(SOURCE, CONVERSATION), [{
      botId: TARGET, displayName: 'Target Twin', online: online ?? null,
    }]);
  }
  await client.listPeers(SOURCE, CONVERSATION, true);
  assert.deepEqual(queries, ['false', 'false', 'false', 'false', 'true']);
  entry.online = 'false';
  await assert.rejects(client.listPeers(SOURCE, CONVERSATION), /invalid entry/);
});

test('batch endpoint validates bounds, local bots and exact scope/caller with one scope config read', async () => {
  let configReads = 0;
  const router = new PeerCentralRouter({
    async read() {
      configReads++;
      return {
        services: { test: { url: 'https://peer.test', callerOid: PEER_OID } },
        conversationRoutes: { [CONVERSATION]: 'test' },
      };
    },
  }, {}, 'api://peer');
  const fixture = serviceFixture({ router, getSocket: id => ({ connected: id === SOURCE }) });
  const app = express();
  app.use(express.json());
  mountPeerA2ARoute(app, new PeerBearerAuthenticator({
    tenantId: TENANT, audience: RELAY_AUDIENCE, callerOid: PEER_OID,
    verify: async token => ({ tid: TENANT, oid: token === 'allowed' ? PEER_OID : OTHER_OID }),
  }), fixture.service, 'https://relay.test');
  const server = createServer(app);
  const base = await listen(server);
  const read = (body, token = 'allowed') => fetch(`${base}/peer/directory/bots`, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', ...(token ? { Authorization: `Bearer ${token}` } : {}) },
    body: JSON.stringify(body),
  });
  const body = { botIds: [SOURCE, TARGET], scopeId: CONVERSATION };
  try {
    assert.equal((await read(body, '')).status, 401);
    assert.equal((await read(body, 'wrong')).status, 401);
    for (const botIds of [undefined, [], 'bad', [SOURCE, SOURCE], ['bad-id'], Array(101).fill(SOURCE)]) {
      assert.equal((await read({ ...body, botIds })).status, 400);
    }
    assert.equal((await read({ ...body, scopeId: {} })).status, 400);
    assert.equal(configReads, 0, 'malformed input rejected before config lookup');
    const response = await read(body);
    assert.equal(response.status, 200);
    assert.equal(configReads, 1, 'one exact-scope config read for two bots');
    assert.deepEqual(await response.json(), { bots: [
      { botId: SOURCE, displayName: 'Source Twin', online: true },
      { botId: TARGET, displayName: 'Target Twin', online: false },
    ] });
    assert.equal((await read({ ...body, botIds: [SOURCE, OTHER] })).status, 403);
    assert.notEqual((await read({ ...body, scopeId: 'other-scope' })).status, 200);
    await assert.rejects(fixture.service.getDisplayMetadataBatch([SOURCE], CONVERSATION, OTHER_OID), /caller/);
    const single = await fetch(`${base}/peer/directory/bots/${TARGET}?scopeId=${CONVERSATION}`, {
      headers: { Authorization: 'Bearer allowed' },
    });
    assert.equal(single.status, 200, 'old single endpoint preserved');
    assert.equal((await single.json()).online, false);
    assert.equal(fixture.calls.length, 0, 'no roster or delivery calls');
  } finally {
    server.closeAllConnections();
    await new Promise(resolve => server.close(resolve));
  }
});

test('relay directory metadata is authenticated without querying a roster', async () => {
  const fixture = serviceFixture();
  const scopeId = '19:peer-chat@thread.v2';
  assert.deepEqual(
    await fixture.service.getDisplayMetadata(TARGET, scopeId),
    { botId: TARGET, displayName: 'Target Twin', online: false },
  );
  fixture.connect();
  assert.equal((await fixture.service.getDisplayMetadata(TARGET, scopeId)).online, true);
  assert.equal(fixture.calls.some((call) => call.kind === 'roster'), false);
  await assert.rejects(
    fixture.service.getDisplayMetadata('cccccccc-3333-4333-8333-333333333333', scopeId),
    /not registered/,
  );
});

test('destination cancellation is scope-bound and late completion cannot replace it', async () => {
  const fixture = serviceFixture();
  await fixture.tasks.initialize();
  const request = {
    tenant: '',
    message: textMessage('cancel-task-submission', 'Perform cancellable work.'),
    configuration: {
      acceptedOutputModes: ['text/plain'],
      taskPushNotificationConfig: undefined,
      historyLength: 10,
      returnImmediately: true,
    },
    metadata: {
      ...routing(),
      [PEER_ROUTING_METADATA.centralTaskId]: 'central-cancel-task',
    },
  };
  const task = await fixture.service.acceptFromPeer(request);
  await assert.rejects(
    fixture.service.cancelTaskForPeer(task.id, {
      ...routing(),
      [PEER_ROUTING_METADATA.scopeId]: '19:other@thread.v2',
      [PEER_ROUTING_METADATA.centralTaskId]: 'central-cancel-task',
    }),
    (error) => error instanceof PeerRequestError && error.code === 'FORBIDDEN',
  );
  fixture.connect(true, true);
  await fixture.service.deliverPending(TARGET);
  const canceled = await fixture.service.cancelTaskForPeer(task.id, {
    ...routing(),
    [PEER_ROUTING_METADATA.centralTaskId]: 'central-cancel-task',
  });
  assert.equal(canceled.status.state, TaskState.TASK_STATE_CANCELED);
  assert.equal(
    fixture.events.filter((event) => event.event === 'peerTaskCancel').length,
    1,
  );
  await assert.rejects(
    fixture.service.updateTaskFromLaptop(TARGET, {
      taskId: task.id,
      sequence: 2,
      state: 'completed',
      text: 'late misleading success',
    }),
    (error) => error instanceof PeerRequestError && error.code === 'CONFLICT',
  );
  assert.equal(
    (await fixture.service.getTaskForPeer(task.id)).status.state,
    TaskState.TASK_STATE_CANCELED,
  );
  assert.equal(fixture.calls.some((call) => call.kind === 'mention'), false);
});

async function listen(server) {
  await new Promise((resolve, reject) => {
    server.once('error', reject);
    server.listen(0, '127.0.0.1', resolve);
  });
  return `http://127.0.0.1:${server.address().port}`;
}

test('peer auth configuration is all-or-nothing and routing is not environment-selected', () => {
  assert.equal(resolvePeerConfig({}), undefined);
  assert.throws(
    () => resolvePeerConfig({ TWIN_PEER_AUDIENCE: 'api://peer' }),
    /missing required peer env/,
  );
  assert.deepEqual(resolvePeerConfig({
    TWIN_PEER_URL: 'https://ignored.example.test/',
    TWIN_PEER_AUDIENCE: 'api://peer',
    TWIN_PEER_RELAY_AUDIENCE: 'api://relay-peer',
    TWIN_PEER_CALLER_OID: PEER_OID.toUpperCase(),
  }), {
    audience: 'api://peer',
    inboundAudience: 'api://relay-peer',
  });
});

test('peer bearer auth verifies issuer, tenant, audience, and exact caller OID', async () => {
  const { privateKey, publicKey } = await generateKeyPair('RS256');
  const jwk = await exportJWK(publicKey);
  jwk.kid = 'peer-auth-key';
  const jwks = createServer((_request, response) => {
    response.setHeader('content-type', 'application/json');
    response.end(JSON.stringify({ keys: [jwk] }));
  });
  const jwksUrl = `${await listen(jwks)}/keys`;
  const app = express();
  app.use(rateLimit({ windowMs: 60_000, limit: 1000, validate: false }));
  const auth = new PeerBearerAuthenticator({
    tenantId: TENANT,
    audience: RELAY_AUDIENCE,
    callerOid: PEER_OID,
    jwksUri: jwksUrl,
  });
  app.get('/protected', auth.middleware, (_request, response) => response.json({ ok: true }));
  const server = createServer(app);
  const base = await listen(server);
  const token = (claims = {}, audience = RELAY_AUDIENCE, issuer = `https://sts.windows.net/${TENANT}/`) =>
    new SignJWT({ oid: PEER_OID, tid: TENANT, ...claims })
      .setProtectedHeader({ alg: 'RS256', kid: 'peer-auth-key' })
      .setIssuer(issuer)
      .setAudience(audience)
      .setIssuedAt()
      .setExpirationTime('5m')
      .sign(privateKey);
  try {
    assert.equal((await fetch(`${base}/protected`)).status, 401);
    assert.equal((await fetch(`${base}/protected`, {
      headers: { authorization: `Bearer ${await token()}` },
    })).status, 200);
    for (const bad of [
      token({}, 'api://wrong'),
      token({}, RELAY_AUDIENCE, `https://sts.windows.net/${OTHER_OID}/`),
      token({ tid: OTHER_OID }),
      token({ oid: OTHER_OID }),
    ]) {
      assert.equal((await fetch(`${base}/protected`, {
        headers: { authorization: `Bearer ${await bad}` },
      })).status, 401);
    }
  } finally {
    await Promise.all([
      new Promise((resolve) => server.close(resolve)),
      new Promise((resolve) => jwks.close(resolve)),
    ]);
  }
});

test('official A2A v1 SDK receives a standard Message acknowledgement', async () => {
  const fixture = serviceFixture();
  const app = express();
  app.use(express.json());
  const auth = new PeerBearerAuthenticator({
    tenantId: TENANT,
    audience: RELAY_AUDIENCE,
    callerOid: PEER_OID,
    verify: async () => ({ oid: PEER_OID, tid: TENANT }),
  });

  test('membership probe endpoint requires authenticated scope-bound Peer and local bot ownership', async () => {
    const fixture = serviceFixture({
      router: {
        async assertScopeCaller(scope, oid) {
          if (scope !== CONVERSATION || oid !== PEER_OID) throw new PeerRequestError('FORBIDDEN', 'wrong scope');
        },
      },
    });
    const app = express();
    app.use(express.json());
    mountPeerA2ARoute(app, new PeerBearerAuthenticator({
      tenantId: TENANT, audience: RELAY_AUDIENCE, callerOid: PEER_OID,
      verify: async (token) => ({ tid: TENANT, oid: token === 'allowed' ? PEER_OID : OTHER_OID }),
    }), fixture.service, 'https://relay.test');
    const server = createServer(app);
    const base = await listen(server);
    const probe = (body, token) => fetch(`${base}/peer/membership/probe`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json', ...(token ? { Authorization: `Bearer ${token}` } : {}) },
      body: JSON.stringify(body),
    });
    try {
      const body = { botId: SOURCE, scopeId: CONVERSATION };
      assert.equal((await probe(body)).status, 401);
      assert.equal((await probe(body, 'wrong')).status, 401);
      assert.equal((await probe({ ...body, scopeId: 'other-chat' }, 'allowed')).status, 403);
      assert.equal((await probe({ ...body, botId: OTHER }, 'allowed')).status, 403);
      assert.equal((await probe({ scopeId: CONVERSATION }, 'allowed')).status, 400);
      assert.equal(fixture.calls.length, 0);
      const accepted = await probe(body, 'allowed');
      assert.equal(accepted.status, 200);
      assert.deepEqual(await accepted.json(), { belongs: true });
      assert.equal(fixture.calls.filter(c => c.kind === 'roster').length, 1);
    } finally {
      await new Promise(resolve => server.close(resolve));
    }
  });
  mountPeerA2ARoute(app, auth, fixture.service, 'http://placeholder.invalid');
  const server = createServer(app);
  const base = await listen(server);
  try {
    const scopes = [];
    const client = new A2APeerCentralClient(`${base}/peer`, {
      async getToken(scope) {
        scopes.push(scope);
        return { token: 'test' };
      },
    }, 'api://peer-service');
    const result = await client.sendMessage(
      textMessage('official-sdk-message'),
      {
        senderBotId: SOURCE,
        targetBotId: TARGET,
        scopeId: CONVERSATION,
      },
    );
    assert.equal(result.role, Role.ROLE_AGENT);
    assert.equal(result.taskId, '');
    assert.match(result.parts[0].content.value, /accepted by the destination relay inbox/);
    assert.deepEqual(scopes, ['api://peer-service/.default']);
  } finally {
    await new Promise((resolve) => server.close(resolve));
  }
});

test('participation reporting requires a trusted reference but no Connector call', async () => {
  const rejected = serviceFixture({
    assertReference: () => { throw new PeerRequestError('FORBIDDEN', 'missing trusted reference'); },
  });
  await assert.rejects(
    rejected.service.observeAuthenticatedInbound({
      botAppId: SOURCE,
      displayName: 'Source Twin',
    }, CONVERSATION),
    (error) => error instanceof PeerRequestError && error.code === 'FORBIDDEN',
  );
  assert.equal(rejected.calls.length, 0);

  const accepted = serviceFixture();
  await accepted.service.observeAuthenticatedInbound({
    botAppId: SOURCE,
    ownerOid: OTHER_OID,
    displayName: 'Source Twin',
  }, CONVERSATION);
  assert.deepEqual(accepted.calls.map((call) => call.kind), [
    'register',
    'participation',
  ]);
  assert.equal(accepted.calls[0].input.homeRelayUrl, 'https://relay.example.test/peer/a2a');
  assert.equal(accepted.calls[0].input.ownerOid, OTHER_OID);
});

test('destination reception gate rejects text and tasks before inbox admission', async () => {
  for (const task of [false, true]) {
    const fixture = serviceFixture({ reception: false });
    await assert.rejects(fixture.service.acceptFromPeer({
      message: textMessage(`off-${task}`), metadata: routing(),
      ...(task ? { configuration: { returnImmediately: true } } : {}),
    }), /disabled Peer messages/);
    assert.equal((await fixture.inbox.listPending(TARGET)).length, 0);
    assert.equal(fixture.events.length, 0);
  }
});

test('destination reception backend failure is not treated as enabled', async () => {
  const fixture = serviceFixture({ central: {
    async registerBot() {},
    async getReception() { throw new Error('Peer unavailable'); },
  } });
  await assert.rejects(fixture.service.acceptFromPeer({
    message: textMessage('setting-unavailable'), metadata: routing(),
  }), /Peer unavailable/);
  assert.equal((await fixture.inbox.listPending(TARGET)).length, 0);
});

test('destination inbox is durable before ack, deduplicates, rejects conflicts, and retries offline delivery', async () => {
  let rosterReads = 0;
  const fixture = serviceFixture({
    freshRoster: async (botId) => {
      rosterReads++;
      return roster(botId, SOURCE);
    },
  });
  await fixture.inbox.initialize();
  const request = {
    tenant: '',
    message: textMessage('durable-message', 'durable hello'),
    configuration: undefined,
    metadata: routing(),
  };
  const first = await fixture.service.acceptFromPeer(request);
  const duplicate = await fixture.service.acceptFromPeer(request);
  assert.equal(first.messageId, duplicate.messageId);
  assert.equal((await fixture.inbox.listPending(TARGET)).length, 1);
  await assert.rejects(
    fixture.service.acceptFromPeer({
      ...request,
      message: textMessage('durable-message', 'conflicting body'),
    }),
    (error) => error instanceof PeerRequestError && error.code === 'CONFLICT',
  );

  fixture.connect();
  await fixture.service.deliverPending(TARGET);
  await fixture.service.deliverPending(TARGET);
  assert.equal(fixture.events.length, 1);
  assert.equal(fixture.events[0].event, 'peerMessage');
  assert.equal(fixture.events[0].value.messageId, 'durable-message');
  assert.equal((await fixture.inbox.listPending(TARGET)).length, 0);
  assert.equal(rosterReads, 0, 'Peer already authorized this durable message');
});

test('ordinary recovery filters the 15-minute boundary without extra point reads or expiry writes', async t => {
  for (const age of [15 * 60_000 - 1, 15 * 60_000, 119 * 60 * 60_000]) {
    let now = 1_000;
    const f = serviceFixture({ now: () => now });
    const messageId = `message-age-${age}`;
    await f.service.acceptFromPeer({ message: textMessage(messageId), metadata: routing() }, PEER_OID);
    await new Promise(resolve => setImmediate(resolve));
    const original = await f.inbox.get(TARGET, messageId);
    const reads = t.mock.method(f.inbox, 'get');
    now += age;
    f.connect();
    await f.service.deliverPending(TARGET);
    await f.service.deliverPending(TARGET);
    assert.equal(reads.mock.callCount(), 0);
    reads.mock.restore();
    const row = await f.inbox.get(TARGET, messageId);
    assert.equal(row.receivedAtMs, 1_000);
    assert.equal(f.events.length, age < 15 * 60_000 ? 1 : 0);
    if (age < 15 * 60_000) assert.equal(row.emittedAtMs, now);
    else assert.deepEqual(row, original);
    assert.equal(f.service.deliveryRetryTimers.size, 0);
  }
});

test('initial and recovered delivery recheck age after acceptance or asynchronous policy reads', async t => {
  const warnings = [];
  t.mock.method(log, 'warn', (_message, fields) => warnings.push(fields));
  for (const phase of ['accept', 'policy']) {
    let now = 1_000;
    let recovering = false;
    const inbox = new InMemoryPeerInboxStore();
    const accept = inbox.accept.bind(inbox);
    inbox.accept = async record => {
      const result = await accept(record);
      if (phase === 'accept') now += 15 * 60_000;
      return result;
    };
    const f = serviceFixture({
      inbox, now: () => now,
      readMessagesEnabled: async () => { if (recovering) now++; return true; },
    });
    if (phase === 'accept') f.connect();
    await f.service.acceptFromPeer({ message: textMessage(`delayed-${phase}`), metadata: routing() }, PEER_OID);
    await new Promise(resolve => setImmediate(resolve));
    if (phase === 'policy') {
      f.connect();
      now += 15 * 60_000 - 1;
      recovering = true;
      await f.service.deliverPending(TARGET);
    }
    assert.equal(f.events.length, 0);
    const row = await inbox.get(TARGET, `delayed-${phase}`);
    assert.equal(row.receivedAtMs, 1_000);
    assert.equal(row.emittedAtMs, undefined);
    assert.ok(warnings.some(fields => fields.event === 'peer.runtime.delivery.expired'
      && fields.messageId === row.messageId && fields.ageMs === 15 * 60_000));
  }
});

test('ordinary retry timer stops at expiry without another runtime emission', async t => {
  t.mock.timers.enable({ apis: ['setTimeout'] });
  let now = 1_000;
  let emissions = 0;
  const f = serviceFixture({
    now: () => now,
    getSocket: () => ({ id: 'retry-socket', connected: true, emit(_event, _value, ack) {
      emissions++;
      ack({ ok: false, error: 'runtime unavailable' });
    } }),
  });
  await f.service.acceptFromPeer({ message: textMessage('retry-expiry'), metadata: routing() }, PEER_OID);
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(emissions, 1);
  assert.equal(f.service.deliveryRetryTimers.size, 1);
  now += 15 * 60_000;
  t.mock.timers.tick(1_000);
  await new Promise(resolve => setImmediate(resolve));
  t.mock.timers.tick(60_000);
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(emissions, 1);
  assert.equal(f.service.deliveryRetryTimers.size, 0);
  const row = await f.inbox.get(TARGET, 'retry-expiry');
  assert.equal(row.emittedAtMs, undefined);
});

test('a delivery begun before expiry can acknowledge afterwards without being reported expired', async () => {
  let now = 1_000;
  let acknowledge;
  const f = serviceFixture({
    now: () => now,
    getSocket: () => ({ id: 'late-ack', connected: true, emit(_event, _value, ack) { acknowledge = ack; } }),
  });
  await f.service.acceptFromPeer({ message: textMessage('on-time-late-ack'), metadata: routing() }, PEER_OID);
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(typeof acknowledge, 'function');
  now += 15 * 60_000;
  acknowledge({ ok: true });
  await new Promise(resolve => setImmediate(resolve));
  const row = await f.inbox.get(TARGET, 'on-time-late-ack');
  assert.equal(row.emittedAtMs, now);
});

test('Table recovery sends a server-side age filter and duplicates never refresh the persisted receipt', async () => {
  const entities = new Map();
  const filters = [];
  const key = (partition, row) => `${partition}\0${row}`;
  const makeStore = () => new TablePeerInboxStore({
    async createEntity(entity) {
      const id = key(entity.partitionKey, entity.rowKey);
      if (entities.has(id)) throw Object.assign(new Error('exists'), { statusCode: 409 });
      entities.set(id, structuredClone(entity));
    },
    async getEntity(partition, row) {
      const entity = entities.get(key(partition, row));
      if (!entity) throw Object.assign(new Error('missing'), { statusCode: 404 });
      return structuredClone(entity);
    },
    async *listEntities({ queryOptions: { filter } }) {
      filters.push(filter);
      const cutoff = Number(/receivedAtMs gt (-?\d+\.0)$/.exec(filter)?.[1]);
      assert.ok(Number.isFinite(cutoff), 'age cutoff must be in the Azure query, not client-side filtering');
      for (const entity of entities.values()) {
        if (entity.partitionKey === TARGET && entity.receivedAtMs > cutoff) yield structuredClone(entity);
      }
    },
    async updateEntity() { assert.fail('expired recovery must not write'); },
  });
  let now = 1_792_999_000_000;
  const f = serviceFixture({ inbox: makeStore(), now: () => now });
  const request = { message: textMessage('persisted-expiry'), metadata: routing() };
  const first = await f.service.acceptFromPeer(request, PEER_OID);
  await new Promise(resolve => setImmediate(resolve));
  const original = await f.inbox.get(TARGET, request.message.messageId);
  now += 15 * 60_000 - 1;
  assert.equal((await f.service.acceptFromPeer(request, PEER_OID)).messageId, first.messageId);
  const racingDuplicate = await makeStore().accept({ ...original, receivedAtMs: now });
  assert.equal(racingDuplicate.duplicate, true);
  assert.equal(racingDuplicate.record.receivedAtMs, original.receivedAtMs);
  assert.equal((await makeStore().listPending(TARGET, now - 15 * 60_000)).length, 1);
  now++;
  const restarted = serviceFixture({ inbox: makeStore(), now: () => now });
  restarted.connect();
  await restarted.service.deliverPending(TARGET);
  assert.equal((await restarted.service.acceptFromPeer(request, PEER_OID)).messageId, first.messageId);
  await restarted.service.deliverPending(TARGET);
  assert.equal(restarted.events.length, 0);
  assert.equal(filters.at(-1), `PartitionKey eq '${TARGET}' and receivedAtMs gt ${original.receivedAtMs}.0`);
  const after = await makeStore().get(TARGET, request.message.messageId);
  assert.deepEqual(after, { ...original, messageJson: '', text: '', acknowledgementJson: after.acknowledgementJson });
  assert.equal(JSON.parse(after.acknowledgementJson).parts, undefined);
});

test('metadata-only recovery never sends missing message or Task input, and keeps working-Task probes', async () => {
  const f = serviceFixture();
  await f.service.acceptFromPeer({ message: textMessage('lost-message'), metadata: routing() }, PEER_OID);
  const pending = (await f.inbox.listPending(TARGET))[0];
  pending.messageJson = ''; pending.text = '';
  f.inbox.rows.set(`${TARGET}\0${pending.messageId}`, pending);
  const task = await f.service.acceptFromPeer({
    message: textMessage('lost-task'), metadata: routing(), configuration: { returnImmediately: true },
  }, PEER_OID);
  await new Promise(resolve => setImmediate(resolve));
  const row = await f.tasks.get(task.id);
  row.inputText = ''; row.inputMessageJson = '';
  f.tasks.rows.set(task.id, row);
  f.connect();
  await f.service.deliverPending(TARGET);
  assert.equal(f.events.length, 0);
  assert.equal((await f.tasks.get(task.id)).state, TaskState.TASK_STATE_FAILED);
  assert.equal((await f.inbox.get(TARGET, pending.messageId)).emittedAtMs, undefined);
  assert.equal(f.service.deliveryRetryTimers.size, 0);

  const working = await f.service.acceptFromPeer({
    message: textMessage('working-task'), metadata: routing(), configuration: { returnImmediately: true },
  }, PEER_OID);
  await new Promise(resolve => setImmediate(resolve));
  const current = await f.tasks.get(working.id);
  current.inputText = ''; current.inputMessageJson = '';
  f.tasks.rows.set(working.id, current);
  f.events.length = 0;
  await f.service.deliverPending(TARGET);
  assert.deepEqual(f.events.map(event => event.event), ['peerTaskProbe']);
});

test('destination tasks are durable, ordered, idempotent, and never blindly re-executed', async () => {
  const fixture = serviceFixture();
  await fixture.tasks.initialize();
  const request = {
    tenant: '',
    message: textMessage('task-submission', 'Perform a real analysis.'),
    configuration: {
      acceptedOutputModes: ['text/plain'],
      taskPushNotificationConfig: undefined,
      historyLength: 10,
      returnImmediately: true,
    },
    metadata: {
      ...routing(),
      [PEER_ROUTING_METADATA.centralTaskId]: 'central-task-1',
    },
  };
  const first = await fixture.service.acceptFromPeer(request);
  const duplicate = await fixture.service.acceptFromPeer(request);
  assert.equal(first.id, duplicate.id);
  assert.equal(first.status.state, TaskState.TASK_STATE_SUBMITTED);
  assert.equal(fixture.events.length, 0, 'acceptance is durable while the runtime is offline');

  fixture.connect();
  await fixture.service.deliverPending(TARGET);
  assert.equal(fixture.events.filter((event) => event.event === 'peerTask').length, 1);
  let task = await fixture.service.getTaskForPeer(first.id);
  assert.equal(task.status.state, TaskState.TASK_STATE_WORKING);
  task = await fixture.service.updateTaskFromLaptop(TARGET, {
    taskId: first.id,
    sequence: 1,
    state: 'working',
  });
  assert.equal(task.status.state, TaskState.TASK_STATE_WORKING);
  const modelResult = `Model-produced analysis result.\n\n${'evidence '.repeat(3_500)}`.trim();
  task = await fixture.service.updateTaskFromLaptop(TARGET, {
    taskId: first.id,
    sequence: 2,
    state: 'completed',
    text: modelResult,
  });
  assert.equal(task.status.state, TaskState.TASK_STATE_COMPLETED);
  assert.equal(task.artifacts[0].artifactId, 'result');
  assert.equal(task.artifacts[0].parts[0].content.value, modelResult);
  const resultMentions = fixture.calls.filter((call) => call.kind === 'mention');
  assert.equal(resultMentions.length, 1);
  assert.equal(resultMentions[0].botId, TARGET);
  assert.equal(resultMentions[0].mentioned.botId, SOURCE);
  assert.deepEqual(resultMentions[0].taskDisplay, {
    kind: 'result', senderName: 'Target Twin', taskId: 'central-task-1',
  });
  assert.equal(resultMentions[0].text.length, 28_000);
  assert.match(resultMentions[0].text, /standard Task Artifact for the full result/);
  assert.equal((await fixture.tasks.get(first.id)).resultTeamsMessageId, 'teams-message-1');
  await fixture.service.updateTaskFromLaptop(TARGET, {
    taskId: first.id,
    sequence: 2,
    state: 'completed',
    text: modelResult,
  });
  assert.equal(fixture.calls.filter((call) => call.kind === 'mention').length, 1);
  await assert.rejects(
    fixture.service.updateTaskFromLaptop(TARGET, {
      taskId: first.id,
      sequence: 2,
      state: 'failed',
    }),
    (error) => error instanceof PeerRequestError && error.code === 'CONFLICT',
  );
  await fixture.service.deliverPending(TARGET);
  assert.equal(fixture.events.filter((event) => event.event === 'peerTask').length, 1);

  const recovery = serviceFixture();
  await recovery.tasks.initialize();
  const recoveryTask = await recovery.service.acceptFromPeer({
    ...request,
    message: textMessage('recovery-task', 'Perform recoverable work.'),
  });
  recovery.connect();
  await recovery.service.deliverPending(TARGET);
  assert.equal(
    (await recovery.service.getTaskForPeer(recoveryTask.id)).status.state,
    TaskState.TASK_STATE_WORKING,
  );
  recovery.connect(false);
  await recovery.service.deliverPending(TARGET);
  const failed = await recovery.service.getTaskForPeer(recoveryTask.id);
  assert.equal(failed.status.state, TaskState.TASK_STATE_FAILED);
  assert.match(failed.status.message.parts[0].content.value, /not re-executed/);
  assert.equal(recovery.events.filter((event) => event.event === 'peerTask').length, 1);
});

test('completed Task result display is recovered from durable state on reconnect', async () => {
  let now = 1_000;
  let displayAvailable = false;
  let attempts = 0;
  const rawResult = `    @[Source Twin](28:${SOURCE})\n`;
  const cards = [];
  const fixture = serviceFixture({
    now: () => now,
    postMention: async (_botId, _scopeId, mentioned, text, display) => {
      attempts++;
      assert.equal(display.taskId, undefined);
      const activity = composePeerTaskActivity(mentioned, text, display);
      const lines = activity.attachments[0].content.body
        .map((block) => block.inlines.map((run) => run.text).join(''));
      assert.equal(lines[3], 'Status: Completed');
      assert.equal(lines[4], 'Task ID: Unavailable (central Task ID was not provided)');
      assert.equal(lines.at(-1), rawResult.trim());
      cards.push(activity);
      if (!displayAvailable) throw new Error('temporary Teams outage');
      return 'teams-result-recovered';
    },
  });
  await fixture.tasks.initialize();
  const task = await fixture.service.acceptFromPeer({
    tenant: '',
    message: textMessage('display-recovery-task', 'Perform real work.'),
    configuration: {
      acceptedOutputModes: ['text/plain'],
      taskPushNotificationConfig: undefined,
      historyLength: 10,
      returnImmediately: true,
    },
    metadata: routing(),
  });
  fixture.connect();
  await fixture.service.deliverPending(TARGET);
  now += 60 * 60_000;
  await assert.rejects(
    fixture.service.updateTaskFromLaptop(TARGET, {
      taskId: task.id,
      sequence: 2,
      state: 'completed',
      text: rawResult,
    }),
    /temporary Teams outage/,
  );
  assert.equal(
    (await fixture.service.getTaskForPeer(task.id)).status.state,
    TaskState.TASK_STATE_COMPLETED,
  );
  assert.equal(
    (await fixture.service.getTaskForPeer(task.id)).artifacts[0].parts[0].content.value,
    rawResult.trim(),
  );
  const completedAtMs = (await fixture.tasks.get(task.id)).updatedAtMs;
  now += 15 * 60_000 - 1;
  displayAvailable = true;
  await fixture.service.deliverPending(TARGET);
  assert.equal((await fixture.tasks.get(task.id)).resultTeamsMessageId, 'teams-result-recovered');
  assert.equal((await fixture.tasks.get(task.id)).updatedAtMs, completedAtMs);
  assert.equal(attempts, 2);
  assert.equal(cards.length, 2);
  assert.equal(JSON.stringify(cards).includes(task.id), false);
});

test('completed Task result display expires across timers, reconnects and duplicate updates', async (t) => {
  t.mock.timers.enable({ apis: ['setTimeout'] });
  const logs = [];
  t.mock.method(log, 'warn', (_message, fields) => logs.push(fields));
  let now = 1_000;
  let attempts = 0;
  const options = {
    now: () => now,
    postMention: async () => {
      attempts++;
      throw new Error('Teams Connector HTTP 401');
    },
  };
  const fixture = serviceFixture(options);
  const task = await fixture.service.acceptFromPeer({
    message: textMessage('expired-result-task', 'Perform real work.'),
    metadata: routing(),
    configuration: { returnImmediately: true },
  });
  fixture.connect();
  await fixture.service.deliverPending(TARGET);
  const update = { taskId: task.id, sequence: 2, state: 'completed', text: 'Preserved model result.' };
  await assert.rejects(fixture.service.updateTaskFromLaptop(TARGET, update), /HTTP 401/);
  const completed = await fixture.tasks.get(task.id);
  await fixture.service.deliverPending(TARGET);
  assert.equal(attempts, 2);
  assert.equal(fixture.service.taskRetryTimers.size, 1);

  now = completed.updatedAtMs + 15 * 60_000;
  t.mock.timers.tick(1_000);
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(attempts, 2, 'the queued retry must stop at the completion deadline');
  assert.equal(fixture.service.taskRetryTimers.size, 0);
  assert.ok(logs.some((entry) => entry.event === 'peer.task.teams-display.expired'
    && entry.taskId === task.id && entry.displayState === 'expired'
    && entry.completedAtMs === completed.updatedAtMs && entry.retryDeadlineMs === now));

  now += 60_000;
  await fixture.service.deliverPending(TARGET);
  const restarted = serviceFixture({ ...options, tasks: fixture.tasks });
  restarted.connect();
  await restarted.service.deliverPending(TARGET);
  const result = await restarted.service.updateTaskFromLaptop(TARGET, update);
  assert.equal(attempts, 2, 'a fresh service or duplicate completion must not reset the deadline');
  assert.equal(restarted.service.taskRetryTimers.size, 0);
  assert.deepEqual(await fixture.tasks.get(task.id), completed);
  assert.equal(result.status.state, TaskState.TASK_STATE_COMPLETED);
  assert.equal(result.artifacts[0].parts[0].content.value, update.text);
  assert.equal((await fixture.tasks.get(task.id)).resultTeamsMessageId, undefined);
  assert.equal(restarted.events.filter((event) => event.event === 'peerTask').length, 0);
});

test('explicit sends check eligibility then post Teams before Peer acceptance', async () => {
  const rejected = serviceFixture({
    central: {
      async registerBot() {},
      async listPeers() { throw new PeerRequestError('FORBIDDEN', 'You do not currently belong to this chat'); },
    },
  });

  test('source task listing uses the same conversation context as task submission', async () => {
    let submittedContext;
    let listedContext;
    const fixture = serviceFixture({
      central: {
        async registerBot() {},
        async reportParticipation() {},
        async listPeers() {
          return [{ botId: TARGET, displayName: 'Target Twin' }];
        },
        async startTask(message) {
          submittedContext = message.contextId;
          return {
            id: 'central-task-context-check',
            contextId: message.contextId,
            status: { state: TaskState.TASK_STATE_SUBMITTED },
            artifacts: [],
            history: [message],
            metadata: {
              [PEER_ROUTING_METADATA.senderBotId]: SOURCE,
              [PEER_ROUTING_METADATA.targetBotId]: TARGET,
              [PEER_ROUTING_METADATA.scopeId]: CONVERSATION,
            },
          };
        },
        async listTasks(input) {
          listedContext = input.contextId;
          return {
            tasks: [],
            nextPageToken: '',
            pageSize: input.pageSize ?? 20,
            totalSize: 0,
          };
        },
      },
    });
    await fixture.service.startTaskFromLaptop(SOURCE, {
      requestId: 'source-task-context-check',
      conversationId: CONVERSATION,
      targetBotId: TARGET,
      text: 'Perform real work.',
    });
    await fixture.service.listTasksFromLaptop(SOURCE, {
      conversationId: CONVERSATION,
    });
    assert.equal(listedContext, submittedContext);
    assert.match(listedContext, /^peer-task-context-/);
  });
  await assert.rejects(
    rejected.service.sendFromLaptop(SOURCE, {
      requestId: 'request-human-roster',
      conversationId: CONVERSATION,
      targetBotId: TARGET,
      text: 'model text',
    }),
    (error) => error instanceof PeerRequestError && error.code === 'FORBIDDEN',
  );
  assert.equal(rejected.calls.some((call) => call.kind === 'mention'), false);
  assert.equal(rejected.calls.some((call) => call.kind === 'send'), false);

  const accepted = serviceFixture();
  await accepted.service.sendFromLaptop(SOURCE, {
    requestId: 'request-qualified',
    conversationId: CONVERSATION,
    targetBotId: TARGET,
    text: 'model-authored text',
  });
  assert.deepEqual(
    accepted.calls.map((call) => call.kind),
    ['register', 'mention', 'register', 'send'],
  );
  const sent = accepted.calls.find((call) => call.kind === 'send');
  assert.equal(sent.message.role, Role.ROLE_USER);
  assert.equal(sent.message.metadata, undefined);
  assert.deepEqual(sent.route, {
    senderBotId: SOURCE,
    targetBotId: TARGET,
    scopeId: CONVERSATION,
    requestId: 'request-qualified',
  });
});

test('shared outbound mention accepts A2A without posting a second Teams display', async () => {
  const fixture = serviceFixture();
  await fixture.service.sendMentionsFromOutbound(SOURCE, {
    clientMessageId: 'committed-message',
    conversationId: CONVERSATION,
    text: '<at>Target Twin</at> model-authored text',
    targets: [{ requestId: 'committed-message:target', targetBotId: TARGET }],
  });
  assert.deepEqual(
    fixture.calls.map((call) => call.kind),
    ['register', 'send'],
  );
  assert.equal(fixture.calls.some((call) => call.kind === 'mention'), false);
  assert.equal(fixture.calls.find((call) => call.kind === 'send').route.requestId, 'committed-message:target');
});

test('Task request cards preserve raw submission and Teams-first failure semantics', async () => {
  const rawText = `    @[Target Twin](28:${TARGET})\n<&> **literal** \`code\`\r\n\r\nlast\n`;
  const order = [];
  let rejectDisplay = false;
  const fixture = serviceFixture({
    postMention: async (botId, scopeId, mentioned, text, display) => {
      order.push('card');
      assert.equal(botId, SOURCE);
      assert.equal(scopeId, CONVERSATION);
      assert.equal(mentioned.botId, TARGET);
      assert.equal(text, rawText.trim());
      const card = composePeerTaskActivity(mentioned, text, display).attachments[0].content;
      assert.equal(card.body.at(-1).inlines.map((run) => run.text).join(''), rawText.trim());
      assert.deepEqual(display, {
        kind: 'request', senderName: 'Source Twin', requestId: 'request-card-order',
      });
      if (rejectDisplay) throw new Error('Teams card display failed');
      return 'request-card-message';
    },
    central: {
      async listPeers(_id, _scope, includePresence = false) {
        assert.equal(includePresence, false, 'Task admission must not request presence');
        return [{ botId: TARGET, displayName: 'Target Twin' }];
      },
      async startTask(message, route) {
        order.push('submit');
        assert.equal(message.parts[0].content.value, rawText.trim());
        assert.equal(route.senderBotId, SOURCE);
        assert.equal(route.targetBotId, TARGET);
        assert.equal(route.requestId, 'request-card-order');
        return {
          id: 'central-request-card', contextId: message.contextId,
          status: { state: TaskState.TASK_STATE_SUBMITTED },
          artifacts: [], history: [message], metadata: {},
        };
      },
    },
  });
  const input = {
    requestId: 'request-card-order', conversationId: CONVERSATION,
    targetBotId: TARGET, text: rawText,
  };
  await fixture.service.startTaskFromLaptop(SOURCE, input);
  assert.deepEqual(order, ['card', 'submit']);
  order.length = 0;
  rejectDisplay = true;
  await assert.rejects(fixture.service.startTaskFromLaptop(SOURCE, input), /Teams card display failed/);
  assert.deepEqual(order, ['card']);
});

test('source task get and cancel stay durably pinned across route change and service recreation', async () => {
  let scopeKey = 'test';
  const operations = [];
  const task = {
    id: 'pinned-task',
    contextId: 'pinned-context',
    status: { state: TaskState.TASK_STATE_SUBMITTED },
    artifacts: [],
    history: [],
    metadata: {
      [PEER_ROUTING_METADATA.senderBotId]: SOURCE,
      [PEER_ROUTING_METADATA.targetBotId]: TARGET,
      [PEER_ROUTING_METADATA.scopeId]: CONVERSATION,
    },
  };
  const client = (key) => ({
    async registerBot() {},
    async listPeers() { return [{ botId: TARGET, displayName: 'Target Twin' }]; },
    async startTask() { return task; },
    async getTask() { operations.push(`get:${key}`); return task; },
    async cancelTask() {
      operations.push(`cancel:${key}`);
      return { ...task, status: { state: TaskState.TASK_STATE_CANCELED } };
    },
  });
  const clients = { test: client('test'), prod: client('prod') };
  const tasks = new InMemoryPeerTaskStore();
  const router = {
    async forScope() {
      return { key: scopeKey, config: {}, central: clients[scopeKey] };
    },
    async forManagement(key) {
      return { key, config: {}, central: clients[key] };
    },
  };
  const fixture = serviceFixture({
    tasks,
    router,
  });
  await fixture.service.startTaskFromLaptop(SOURCE, {
    requestId: 'pinned-task-request',
    conversationId: CONVERSATION,
    targetBotId: TARGET,
    text: 'Perform work.',
  });
  scopeKey = 'prod';
  const recreated = serviceFixture({
    tasks,
    router,
  });
  await recreated.service.getTaskFromLaptop(SOURCE, task.id, CONVERSATION);
  await recreated.service.cancelTaskFromLaptop(SOURCE, task.id, CONVERSATION);
  assert.deepEqual(operations, ['get:test', 'get:test', 'cancel:test']);
});

test('shared outbound retry derives the same stable A2A message id', async () => {
  const fixture = serviceFixture();
  const input = {
    requestId: 'stable-event:target',
    conversationId: CONVERSATION,
    targetBotId: TARGET,
    text: 'same committed model text',
  };
  await fixture.service.sendMentionsFromOutbound(SOURCE, {
    clientMessageId: 'stable-event',
    conversationId: input.conversationId,
    text: input.text,
    targets: [{ requestId: input.requestId, targetBotId: input.targetBotId }],
  });
  await fixture.service.sendMentionsFromOutbound(SOURCE, {
    clientMessageId: 'stable-event',
    conversationId: input.conversationId,
    text: input.text,
    targets: [{ requestId: input.requestId, targetBotId: input.targetBotId }],
  });
  const sends = fixture.calls.filter((call) => call.kind === 'send');
  assert.equal(sends.length, 2);
  assert.equal(sends[0].message.messageId, sends[1].message.messageId);
});

test('shared multi-target outbound leaves source qualification to Peer', async () => {
  const fixture = serviceFixture({
    central: {
      async registerBot(input) {
        fixture.calls.push({ kind: 'register', input });
      },
      async listPeers() {
        return [
          { botId: SOURCE, displayName: 'Source Twin' },
          { botId: TARGET, displayName: 'Target Twin' },
          { botId: OTHER, displayName: 'Other Twin' },
        ];
      },
      async reportParticipation(botId, scopeId) {
        fixture.calls.push({ kind: 'participation', botId, scopeId });
      },
      async sendMessage(message, route) {
        fixture.calls.push({ kind: 'send', message, route });
        return ack(message);
      },
    },
  });
  await fixture.service.sendMentionsFromOutbound(SOURCE, {
    clientMessageId: 'stable',
    conversationId: CONVERSATION,
    text: 'one committed message',
    targets: [
      { requestId: 'stable:target', targetBotId: TARGET },
      { requestId: 'stable:other', targetBotId: OTHER },
    ],
  });
  assert.equal(fixture.calls.filter((call) => call.kind === 'roster').length, 0);
  assert.equal(fixture.calls.filter((call) => call.kind === 'send').length, 2);
});

// The addressee here is always a bot, and Teams rejects a bot mention entity on a
// bot-sent message, leaving the `<at>` placeholder to bind to another identity or
// to nothing (#484). The poster therefore writes a visible marker and no entity.
test('Teams mention poster addresses the bot as marker text and rejects stale refs', async () => {
  state.conversationRefs.clear();
  const ref = {
    channelId: 'msteams',
    serviceUrl: 'https://smba.trafficmanager.net/amer/',
    agent: { id: `28:${SOURCE}`, name: 'Source Twin', role: 'bot' },
    conversation: {
      id: CONVERSATION,
      tenantId: TENANT,
      conversationType: 'groupChat',
      name: 'Peer test',
    },
    memberContext: {
      botAppId: SOURCE,
      conversationId: CONVERSATION,
      tenantId: TENANT,
      scope: 'chat',
    },
  };
  state.conversationRefs.set(refCacheKey(SOURCE, CONVERSATION), ref);
  const sent = [];
  const adapter = {
    async continueConversation(_bot, _ref, callback) {
      await callback({
        sendActivity: async (activity) => {
          sent.push(activity);
          return { id: 'teams-native-mention' };
        },
      });
    },
  };
  const layer = { adapters: new Map([[SOURCE, adapter]]) };
  const poster = createPeerMentionPoster(() => layer, TENANT);
  await poster(SOURCE, CONVERSATION, {
    botId: TARGET,
    mri: `28:${TARGET}`,
    displayName: 'Target & Twin',
  }, 'hello');
  assert.equal(sent.length, 1);
  // Uses the same styled blue-underlined bot mention marker as public Peer mentions
  // (no literal `@`, no native mention entity) and safe HTML Markdown.
  assert.equal(sent[0].textFormat, 'xml');
  assert.equal(sent[0].text, `<p>${botMentionMarker('Target &amp; Twin', 'xml')} hello</p>`);
  assert.doesNotMatch(sent[0].text, /<at>|@/);
  assert.equal(sent[0].entities?.length ?? 0, 0);
  assert.equal(sent[0].attachments?.length ?? 0, 0);

  // Labeled links, emphasis, inline/fenced code, line breaks, and special-char names
  // render safely while blocking raw HTML injection, unsafe schemes, images, and extra mentions.
  const markdownBody = [
    '[Download guide](https://example.com/guide?a=1&b=2)',
    '',
    '**Verify:** run `check <tag> & **raw** [not-link](https://x.test) "q"` before installing.',
    'Line 1',
    'Line 2',
    'Raw <img src=x onerror=alert(1)> <script>alert(1)</script> <at>Alex Example</at> [bad](javascript:alert(1)) [data](data:text/html,hi) [proto](//evil.example/x) [rel](/admin) ![pixel](https://evil.example/p.png) README.md',
    '',
    '```html',
    '<b>literal</b> & **raw**',
    '```',
  ].join('\n');
  await poster(SOURCE, CONVERSATION, {
    botId: TARGET,
    mri: `28:${TARGET}`,
    displayName: 'Target & <Twin> *Dev*',
  }, markdownBody);
  const mdActivity = sent.at(-1);
  assert.equal(mdActivity.textFormat, 'xml');
  assert.equal(mdActivity.entities?.length ?? 0, 0);
  assert.equal(mdActivity.attachments?.length ?? 0, 0);
  assert.ok(mdActivity.text.startsWith(`<p>${botMentionMarker('Target &amp; &lt;Twin&gt; *Dev*', 'xml')} <a href="https://example.com/guide?a=1&amp;b=2">Download guide</a></p>`));
  assert.ok(mdActivity.text.includes('<strong>Verify:</strong> run <code>check &lt;tag&gt; &amp; **raw** [not-link](https://x.test) "q"</code> before installing.'));
  assert.ok(mdActivity.text.includes('Line 1<br />\nLine 2'));
  assert.ok(mdActivity.text.includes('&lt;img src=x onerror=alert(1)&gt;'));
  assert.ok(mdActivity.text.includes('&lt;script&gt;alert(1)&lt;/script&gt;'));
  assert.ok(mdActivity.text.includes('&lt;at&gt;Alex Example&lt;/at&gt;'));
  assert.ok(mdActivity.text.includes('[bad](javascript:alert(1))'));
  assert.ok(mdActivity.text.includes('[proto](//evil.example/x)'));
  assert.ok(mdActivity.text.includes('[rel](/admin)'));
  assert.ok(mdActivity.text.includes('<pre><code>&lt;b&gt;literal&lt;/b&gt; &amp; **raw**\n</code></pre>'));
  assert.doesNotMatch(mdActivity.text, /<img\b|<script\b|<at>|href="javascript:|href="data:|href="\/\/|href="\/admin|http:\/\/README\.md/i);

  // Leading `@` in a display name never doubles to `@@`; block-first bodies keep valid HTML.
  await poster(SOURCE, CONVERSATION, {
    botId: TARGET,
    mri: `28:${TARGET}`,
    displayName: '@Example Twin',
  }, '- item 1\n- item 2');
  const listActivity = sent.at(-1);
  assert.equal(listActivity.textFormat, 'xml');
  assert.equal(
    listActivity.text,
    `<p>${botMentionMarker('@Example Twin', 'xml')}</p>\n<ul>\n<li>item 1</li>\n<li>item 2</li>\n</ul>`,
  );
  assert.doesNotMatch(listActivity.text, /@@/);
  assert.equal(listActivity.entities?.length ?? 0, 0);

  // End-to-end sendFromLaptop with the real mention poster: Teams display is styled HTML
  // posted once, while the central A2A payload and target routing keep exact raw Markdown.
  const originalMarkdown = '[Download guide](https://example.com/guide)\n\n**Verify:** run `check` before installing.';
  const beforeCount = sent.length;
  const fixture = serviceFixture({ postMention: poster });
  await fixture.service.sendFromLaptop(SOURCE, {
    requestId: 'req-markdown-display',
    conversationId: CONVERSATION,
    targetBotId: TARGET,
    text: originalMarkdown,
  });
  assert.equal(sent.length, beforeCount + 1);
  assert.equal(sent.at(-1).textFormat, 'xml');
  assert.equal(sent.at(-1).entities?.length ?? 0, 0);
  assert.equal(
    sent.at(-1).text,
    `<p>${botMentionMarker('Target Twin', 'xml')} <a href="https://example.com/guide">Download guide</a></p>\n<p><strong>Verify:</strong> run <code>check</code> before installing.</p>`,
  );
  const a2aSend = fixture.calls.find((call) => call.kind === 'send');
  assert.equal(a2aSend?.route.targetBotId, TARGET);
  assert.equal(a2aSend?.message.parts[0].content.value, originalMarkdown);

  const noticePoster = createPeerNoticePoster(() => layer, TENANT);
  await noticePoster(SOURCE, CONVERSATION, 'System notice: resume at 2026-11-02T10:00:00.000Z (UTC).');
  assert.equal(sent.at(-1).textFormat, 'plain');
  assert.match(sent.at(-1).text, /^System notice:/);
  assert.equal(sent.at(-1).entities?.length ?? 0, 0);
  assert.equal(sent.at(-1).attachments?.length ?? 0, 0);
  assert.equal(sent.at(-1).channelData?.twinCommittedMessage, undefined);
  assert.equal(sent.at(-1).channelData?.twinPeerNetworkEnabled, undefined);

  const rawText = `@[Target](28:${TARGET})\r\n<&> **literal** \`code\`\n\nlast`;
  for (const taskDisplay of [
    { kind: 'request', senderName: 'Source Twin', requestId: 'request-card' },
    { kind: 'result', senderName: 'Source Twin', taskId: 'central-task-card' },
  ]) {
    await poster(SOURCE, CONVERSATION, {
      botId: TARGET, mri: `28:${TARGET}`, displayName: 'Target & Twin',
    }, rawText, taskDisplay);
    const activity = sent.at(-1);
    assert.equal(activity.entities?.length ?? 0, 0);
    const card = activity.attachments[0].content;
    assert.equal(card.type, 'AdaptiveCard');
    assert.equal(card.body.at(-1).inlines.map((run) => run.text).join(''), rawText);
    assert.equal(card.actions, undefined);
  }

  state.conversationRefs.clear();
  await assert.rejects(
    poster(SOURCE, CONVERSATION, {
      botId: TARGET,
      mri: `28:${TARGET}`,
      displayName: 'Target Twin',
    }, 'hello'),
    /fresh authenticated Teams context is unavailable/,
  );
});

test('fresh Connector access qualifies only the authenticated bot; human rows never qualify', async () => {
  state.conversationRefs.clear();
  const connectorKey = Symbol('connector');
  const ref = {
    channelId: 'msteams',
    serviceUrl: 'https://smba.trafficmanager.net/amer/',
    agent: { id: `28:${SOURCE}`, name: 'Source Twin', role: 'bot' },
    conversation: {
      id: CONVERSATION,
      tenantId: TENANT,
      conversationType: 'groupChat',
      name: 'Peer test',
    },
    memberContext: {
      botAppId: SOURCE,
      conversationId: CONVERSATION,
      tenantId: TENANT,
      scope: 'chat',
    },
  };
  state.conversationRefs.set(refCacheKey(SOURCE, CONVERSATION), ref);
  const adapter = {
    ConnectorClientKey: connectorKey,
    async continueConversation(_bot, _ref, callback) {
      await callback({
        turnState: {
          get: () => ({
            axiosInstance: {
              async get() {
                return {
                  status: 200,
                  data: [
                    { id: '29:human', name: 'Human' },
                    { id: TARGET, name: 'GUID is not a bot MRI' },
                  ],
                };
              },
            },
          }),
        },
      });
    },
  };
  const read = createFreshRosterReader(
    () => ({ adapters: new Map([[SOURCE, adapter]]) }),
    TENANT,
  );
  const result = await read(SOURCE, CONVERSATION);
  assert.deepEqual([...result.bots.values()], [{
    botId: SOURCE,
    mri: `28:${SOURCE}`,
    displayName: 'Source Twin',
  }]);
});

function cachedRosterFixture(getPage) {
  state.conversationRefs.clear();
  const adapters = new Map();
  const posts = [];
  const addScope = (botId, conversationId = CONVERSATION) => {
    const ref = {
      channelId: 'msteams',
      serviceUrl: 'https://smba.trafficmanager.net/amer/',
      agent: { id: `28:${botId}`, name: botId === SOURCE ? 'Source Twin' : 'Target Twin' },
      conversation: { id: conversationId, tenantId: TENANT, conversationType: 'groupChat' },
      memberContext: { botAppId: botId, conversationId, tenantId: TENANT, scope: 'chat' },
    };
    state.conversationRefs.set(refCacheKey(botId, conversationId), ref);
    adapters.set(botId, {
      ConnectorClientKey: Symbol('connector'),
      async continueConversation(_bot, _ref, callback) {
        await callback({
          turnState: { get: () => ({ axiosInstance: { get: getPage } }) },
          async sendActivity(activity) { posts.push(activity); return { id: 'ack-teams-id' }; },
        });
      },
    });
    return ref;
  };
  const ref = addScope(SOURCE);
  const read = createFreshRosterReader(() => ({ adapters }), TENANT);
  return { read, ref, addScope, adapters, posts };
}

test('probe requires an exact owned reference and makes no automatic retries', async () => {
  let calls = 0;
  const fixture = cachedRosterFixture(async () => {
    calls++;
    return calls === 1 ? { status: 429, data: [] } : { status: 200, data: [] };
  });
  const sender = serviceFixture({
    freshRoster: fixture.read,
    assertReference: (botId, scopeId) => exactPeerRef(botId, scopeId, TENANT),
  });
  assert.equal(await sender.service.probeMembership(SOURCE, CONVERSATION, PEER_OID), false);
  assert.equal(calls, 1);
  assert.equal(await sender.service.probeMembership(SOURCE, CONVERSATION, PEER_OID), true);
  assert.equal(calls, 2);
  state.conversationRefs.clear();
  state.conversationRefs.set(refCacheKey(undefined, CONVERSATION), fixture.ref);
  assert.equal(await sender.service.probeMembership(SOURCE, CONVERSATION, PEER_OID), false);
  assert.equal(calls, 2, 'legacy routing fallback cannot qualify a bot');
  await assert.rejects(sender.service.probeMembership(OTHER, CONVERSATION, PEER_OID), /not registered/);
});

test('ACK uses Peer membership without a Connector query or duplicate display', async () => {
  let calls = 0;
  const fixture = cachedRosterFixture(async () => {
    calls++;
    return calls === 1 ? { status: 429, headers: { 'retry-after': '0' } }
      : { status: 200, data: [] };
  });
  const sender = serviceFixture({ freshRoster: fixture.read });
  const events = [];
  await handleOutbound({ emit: (event, value) => events.push({ event, value }) },
    { adapters: fixture.adapters }, { getByBotAppId: () => ({ botAppId: SOURCE }) }, SOURCE, {
    requestId: 'ack-socket-request',
    clientMessageId: 'stable-ack-request',
    conversationId: CONVERSATION,
    serviceUrl: fixture.ref.serviceUrl,
    activity: {
      type: 'message',
      text: '<at>Target Twin</at> ACK',
      entities: [{ type: 'mention', text: '<at>Target Twin</at>',
        mentioned: { id: `28:${TARGET}`, name: 'Target Twin' } }],
      channelData: { twinCommittedMessage: true, twinPeerNetworkEnabled: true },
    },
  }, sender.service);
  assert.equal(calls, 0);
  const sends = sender.calls.filter(call => call.kind === 'send');
  assert.equal(sends.length, 1);
  assert.equal(sends[0].route.requestId, `stable-ack-request:${TARGET}`);
  assert.equal(fixture.posts.length, 1);
  assert.equal(events.at(-1).value.messageId, 'ack-teams-id');
});

test('committed Teams mentions cannot bypass admin send OFF and log the Peer failure', async t => {
  const logs = [];
  for (const level of ['info', 'error']) {
    t.mock.method(log, level, (_message, fields) => logs.push(fields));
  }
  const teams = cachedRosterFixture(async () => { throw new Error('unexpected roster query'); });
  const sender = serviceFixture({
    getBot: botAppId => ({ botAppId, adminPeerSendEnabled: false }),
  });
  const events = [];
  await handleOutbound(
    { emit: (event, value) => events.push({ event, value }) },
    { adapters: teams.adapters },
    { getByBotAppId: () => ({ botAppId: SOURCE }) },
    SOURCE,
    {
      requestId: 'blocked-outbound', clientMessageId: 'blocked-committed',
      conversationId: CONVERSATION, serviceUrl: teams.ref.serviceUrl,
      activity: {
        type: 'message', text: '<at>Target Twin</at> hello',
        entities: [{ type: 'mention', text: '<at>Target Twin</at>',
          mentioned: { id: `28:${TARGET}`, name: 'Target Twin' } }],
        channelData: { twinCommittedMessage: true, twinPeerNetworkEnabled: true },
      },
    },
    sender.service,
  );
  assert.equal(teams.posts.length, 1, 'ordinary Teams display is independent of Peer');
  assert.equal(sender.calls.length, 0, 'no Peer backend or metadata call');
  assert.equal(events.at(-1).value.messageId, 'ack-teams-id');
  assert.equal(events.at(-1).value.error, undefined, 'do not encourage a duplicate Teams post');
  assert.ok(logs.some(entry => entry?.event === 'peer.admin-policy.blocked' && entry.direction === 'send'));
  assert.ok(logs.some(entry => entry?.event === 'peer.outbound.acceptance.failed'));
});

test('only positive Teams activities establish membership', () => {
  assert.equal(isPeerMembershipActivity({ type: 'message' }, SOURCE), true);
  assert.equal(isPeerMembershipActivity({ type: 'installationUpdate', action: 'add' }, SOURCE), true);
  assert.equal(isPeerMembershipActivity({ type: 'installationUpdate', action: 'remove' }, SOURCE), false);
  assert.equal(isPeerMembershipActivity({ type: 'conversationUpdate', membersRemoved: [{ id: `28:${SOURCE}` }] }, SOURCE), false);
  assert.equal(isPeerMembershipActivity({ type: 'conversationUpdate', membersAdded: [{ id: `28:${SOURCE}` }] }, SOURCE), true);
  assert.equal(isPeerMembershipActivity({ type: 'conversationUpdate', membersAdded: [{ id: `28:${TARGET}` }] }, SOURCE), false);
});

test('peer socket events always use the authenticated owned bot, never caller-supplied identity', async () => {
  const calls = [];
  const peerService = {
    async deliverPending(botId) { calls.push({ kind: 'pending', botId }); },
    async listPeers(botId, conversationId, serviceKey, includePresence) {
      calls.push({ kind: 'list', botId, conversationId, serviceKey, includePresence });
      return [];
    },
    async sendFromLaptop(botId, message) {
      calls.push({ kind: 'send', botId, message });
      return ack(textMessage('socket-send'));
    },
  };
  const row = {
    botAppId: SOURCE,
    ownerOid: PEER_OID,
    ownerUpn: 'owner@example.test',
    status: 'active',
    adminEnabled: null,
  };
  const repo = {
    async reload() {},
    getByBotAppId: (id) => id === SOURCE ? row : null,
  };
  const http = createServer();
  const io = new Server(http);
  mountTwinNamespace(io.of('/twin'), {
    tenantId: TENANT,
    audience: RELAY_AUDIENCE,
    requiredScope: 'twin.connect',
    joseVerifier: async () => ({
      tid: TENANT,
      oid: PEER_OID,
      preferred_username: 'owner@example.test',
      scp: 'twin.connect',
    }),
    getLayer: () => ({}),
    repo,
    peerService,
  });
  const base = await listen(http);
  const client = connectClient(`${base}/twin`, {
    transports: ['websocket'],
    auth: { token: 'test', botAppId: SOURCE },
  });
  try {
    await new Promise((resolve, reject) => {
      client.once('connect', resolve);
      client.once('connect_error', reject);
    });
    const emitAck = (event, value) => new Promise((resolve) => client.emit(event, value, resolve));
    assert.equal((await emitAck('listPeers', {
      botAppId: OTHER,
      conversationId: CONVERSATION,
    })).ok, true);
    assert.equal((await emitAck('listPeers', {
      conversationId: CONVERSATION, includePresence: true,
    })).ok, true);
    assert.equal((await emitAck('listPeers', {
      conversationId: CONVERSATION, includePresence: 'true',
    })).ok, false);
    assert.deepEqual(calls.filter(c => c.kind === 'list').map(c => c.includePresence), [false, true]);
    assert.equal((await emitAck('sendPeerMessage', {
      sourceBotId: OTHER,
      requestId: 'socket-send',
      conversationId: CONVERSATION,
      targetBotId: TARGET,
      text: 'hello',
    })).ok, true);
    assert.deepEqual(
      calls.filter((call) => ['list', 'send'].includes(call.kind)).map((call) => call.botId),
      [SOURCE, SOURCE, SOURCE],
    );
  } finally {
    client.close();
    await new Promise((resolve) => io.close(resolve));
  }
});

test('sendMentionsFromOutbound preserves per-target accepted and failed outcomes on partial failure', async () => {
  const fixture = serviceFixture({
    central: {
      async registerBot() {},
      async sendMessage(message, route) {
        if (route.targetBotId === TARGET) {
          throw new PeerRequestError('BAD_REQUEST', 'message metadata is invalid');
        }
        return ack(message);
      },
    },
  });
  await assert.rejects(
    fixture.service.sendMentionsFromOutbound(SOURCE, {
      clientMessageId: 'partial-msg-1',
      conversationId: CONVERSATION,
      text: 'hello both',
      targets: [
        { requestId: 'partial-msg-1:target', targetBotId: TARGET },
        { requestId: 'partial-msg-1:other', targetBotId: OTHER },
      ],
    }),
    (err) => {
      assert.equal(err.name, 'PeerOutboundDeliveryError');
      assert.match(err.message, /message metadata is invalid/);
      assert.deepEqual(err.acceptedTargetIds, [OTHER]);
      assert.equal(err.acceptedTargets.length, 1);
      assert.equal(err.acceptedTargets[0].targetBotId, OTHER);
      assert.equal(err.acceptedTargets[0].peerRequestId, 'partial-msg-1:other');
      assert.match(err.acceptedTargets[0].peerMessageId, /^peer-message-/);
      assert.match(err.acceptedTargets[0].contextId, /^peer-context-/);
      assert.deepEqual(err.failures, [{
        targetBotId: TARGET,
        peerRequestId: 'partial-msg-1:target',
        code: 'BAD_REQUEST',
        message: 'message metadata is invalid',
      }]);
      return true;
    },
  );
});

test('outbound replyTo preserves twin.peer.conversationId on channel threads and returns exact outbound peerMessageId', async () => {
  const channel = '19:reply-thread@thread.tacv2';
  const threadId = `${channel};messageid=789`;
  const f = serviceFixture({ postMention: async () => '790' });
  const mentionOutcome = await f.service.sendMentionsFromOutbound(SOURCE, {
    clientMessageId: 'reply-thread-1',
    conversationId: threadId,
    text: 'replying on channel thread',
    targets: [
      { requestId: 'reply-thread-1:target', targetBotId: TARGET, replyTo: 'peer-message-inv-1' },
      { requestId: 'reply-thread-1:other', targetBotId: OTHER },
    ],
  });
  assert.equal(mentionOutcome.rateLimited, false);
  assert.equal(mentionOutcome.accepted.length, 2);
  const sentToTarget = f.calls.find(c => c.kind === 'send' && c.route.targetBotId === TARGET);
  const sentToOther = f.calls.find(c => c.kind === 'send' && c.route.targetBotId === OTHER);
  assert.deepEqual(sentToTarget.message.metadata, {
    [PEER_MESSAGE_METADATA.replyTo]: 'peer-message-inv-1',
    [PEER_MESSAGE_METADATA.conversationId]: threadId,
  });
  assert.deepEqual(sentToOther.message.metadata, {
    [PEER_MESSAGE_METADATA.conversationId]: threadId,
  });
  const targetAccepted = mentionOutcome.accepted.find(item => item.targetBotId === TARGET);
  assert.equal(targetAccepted.peerMessageId, sentToTarget.message.messageId);
  assert.notEqual(targetAccepted.peerMessageId, ack(sentToTarget.message).messageId);

  // Explicit sendFromLaptop also preserves replyTo + conversationId on channel root -> thread promotion
  // and returns peerMessageId (distinct from ACK id) alongside peerStatus: accepted.
  const laptopAccepted = await f.service.sendFromLaptop(SOURCE, {
    requestId: 'laptop-reply-1',
    conversationId: channel,
    targetBotId: TARGET,
    text: 'direct reply',
    replyTo: 'peer-message-inv-2',
  });
  const laptopSent = f.calls.filter(c => c.kind === 'send').at(-1);
  assert.deepEqual(laptopSent.message.metadata, {
    [PEER_MESSAGE_METADATA.replyTo]: 'peer-message-inv-2',
    [PEER_MESSAGE_METADATA.conversationId]: '19:reply-thread@thread.tacv2;messageid=790',
  });
  assert.equal(laptopAccepted.metadata.peerStatus, 'accepted');
  assert.equal(laptopAccepted.metadata.teamsMessageId, '790');
  assert.equal(laptopAccepted.metadata.peerMessageId, laptopSent.message.messageId);
  assert.notEqual(laptopAccepted.metadata.peerMessageId, laptopAccepted.messageId);

  // Malformed replyTo fails before posting any Teams message.
  const mentionCallsBefore = f.calls.filter(c => c.kind === 'mention').length;
  await assert.rejects(
    f.service.sendFromLaptop(SOURCE, {
      requestId: 'laptop-bad-reply',
      conversationId: CONVERSATION,
      targetBotId: TARGET,
      text: 'bad replyTo',
      replyTo: 'bad\nvalue',
    }),
    err => err instanceof PeerRequestError && err.code === 'BAD_REQUEST',
  );
  assert.equal(f.calls.filter(c => c.kind === 'mention').length, mentionCallsBefore);
});

test('ws sendPeerMessage preserves peerStatus, teamsMessageId, accepted peerMessageId, and forwards replyTo', async () => {
  const receivedInputs = [];
  const results = [
    {
      ...ack(textMessage('peer-message-accepted-1')),
      metadata: {
        peerStatus: 'accepted',
        teamsMessageId: 'teams-1',
        peerMessageId: 'peer-message-accepted-1',
      },
    },
    {
      ...textMessage('peer-display-limited-1'),
      metadata: { peerStatus: 'rate-limited', teamsMessageId: 'teams-2' },
    },
    {
      ...textMessage('peer-display-failed-1'),
      metadata: { peerStatus: 'failed', teamsMessageId: 'teams-3' },
    },
  ];
  const peerService = {
    async deliverPending() {},
    async sendFromLaptop(_botId, input) {
      receivedInputs.push(input);
      return results.shift();
    },
  };
  const row = {
    botAppId: SOURCE,
    ownerOid: PEER_OID,
    ownerUpn: 'owner@example.test',
    displayName: 'Source Twin',
    status: 'active',
    adminEnabled: null,
  };
  const httpServer = createServer();
  const io = new Server(httpServer);
  mountTwinNamespace(io.of('/twin'), {
    tenantId: TENANT,
    audience: RELAY_AUDIENCE,
    requiredScope: 'twin.connect',
    getLayer: () => ({}),
    repo: {
      reload: async () => {},
      getByBotAppId: (id) => (id === SOURCE ? row : null),
    },
    joseVerifier: async () => ({
      oid: PEER_OID,
      tid: TENANT,
      scp: 'twin.connect',
      preferred_username: 'owner@example.test',
    }),
    peerService,
  });
  const base = await listen(httpServer);
  const client = connectClient(`${base}/twin`, {
    transports: ['websocket'],
    auth: { token: 'ok', botAppId: SOURCE },
  });
  try {
    const capsPromise = new Promise((resolve) => client.once('relayCapabilities', resolve));
    await new Promise((resolve, reject) => {
      client.once('connect', resolve);
      client.once('connect_error', reject);
    });
    const caps = await capsPromise;
    assert.ok(caps.includes('peer-delivery-receipts-v1'));

    const emitAck = (event, value) => new Promise((resolve) => client.emit(event, value, resolve));
    const acceptedAck = await emitAck('sendPeerMessage', {
      requestId: 'ws-req-1',
      conversationId: CONVERSATION,
      targetBotId: TARGET,
      text: 'hello',
      replyTo: 'peer-message-origin-9',
    });
    assert.equal(acceptedAck.ok, true);
    assert.equal(acceptedAck.acknowledgement.peerStatus, 'accepted');
    assert.equal(acceptedAck.acknowledgement.teamsMessageId, 'teams-1');
    assert.equal(acceptedAck.acknowledgement.peerMessageId, 'peer-message-accepted-1');
    assert.notEqual(acceptedAck.acknowledgement.peerMessageId, acceptedAck.acknowledgement.messageId);
    assert.equal(receivedInputs[0].replyTo, 'peer-message-origin-9');

    const limitedAck = await emitAck('sendPeerMessage', {
      requestId: 'ws-req-2', conversationId: CONVERSATION, targetBotId: TARGET, text: 'limited',
    });
    assert.equal(limitedAck.acknowledgement.peerStatus, 'rate-limited');
    assert.equal(limitedAck.acknowledgement.teamsMessageId, 'teams-2');
    assert.equal(limitedAck.acknowledgement.peerMessageId, undefined);

    const failedAck = await emitAck('sendPeerMessage', {
      requestId: 'ws-req-3', conversationId: CONVERSATION, targetBotId: TARGET, text: 'failed',
    });
    assert.equal(failedAck.acknowledgement.peerStatus, 'failed');
    assert.equal(failedAck.acknowledgement.teamsMessageId, 'teams-3');
    assert.equal(failedAck.acknowledgement.peerMessageId, undefined);
  } finally {
    client.close();
    await new Promise((resolve) => io.close(resolve));
  }
});

test('Peer message text limit accepts up to 28,000 chars end-to-end and reports exact over-limit length', async () => {
  const fixture = serviceFixture();

  // 18.8 KB Markdown message (between old 8,000 limit and Teams ~28 KB limit) succeeds.
  const mediumText = 'x'.repeat(18_800);
  const mediumOutcome = await fixture.service.sendMentionsFromOutbound(SOURCE, {
    clientMessageId: 'limit-medium-1',
    conversationId: CONVERSATION,
    text: mediumText,
    targets: [{ requestId: 'limit-medium-1:target', targetBotId: TARGET }],
  });
  assert.equal(mediumOutcome.accepted.length, 1);

  // 28,000-char message with heavy JSON escaping (serialized JSON > 30,000 chars) succeeds
  // on both outbound send and destination inbox acceptance.
  const escapedBoundary = `${'"\n'.repeat(13_999)}ab`;
  assert.equal(escapedBoundary.length, 28_000);
  const boundaryOutcome = await fixture.service.sendMentionsFromOutbound(SOURCE, {
    clientMessageId: 'limit-boundary-1',
    conversationId: CONVERSATION,
    text: escapedBoundary,
    targets: [{ requestId: 'limit-boundary-1:target', targetBotId: TARGET }],
  });
  assert.equal(boundaryOutcome.accepted.length, 1);
  const sentBoundary = fixture.calls.filter((call) => call.kind === 'send').at(-1);
  assert.ok(JSON.stringify(sentBoundary.message).length > 30_000);

  const accepted = await fixture.service.acceptFromPeer({
    tenant: '',
    message: sentBoundary.message,
    configuration: undefined,
    metadata: {
      [PEER_ROUTING_METADATA.senderBotId]: SOURCE,
      [PEER_ROUTING_METADATA.targetBotId]: TARGET,
      [PEER_ROUTING_METADATA.scopeId]: CONVERSATION,
      [PEER_ROUTING_METADATA.requestId]: 'limit-boundary-1:target',
    },
  }, PEER_OID);
  assert.equal(accepted.role, Role.ROLE_AGENT);

  // Over-limit text returns a clear error with actual vs. maximum length, not generic "text is invalid".
  await assert.rejects(
    fixture.service.sendMentionsFromOutbound(SOURCE, {
      clientMessageId: 'limit-over-1',
      conversationId: CONVERSATION,
      text: 'a'.repeat(28_001),
      targets: [{ requestId: 'limit-over-1:target', targetBotId: TARGET }],
    }),
    (error) => error instanceof PeerRequestError
      && error.code === 'BAD_REQUEST'
      && error.message === 'text exceeds the 28000-character limit (got 28001 characters)',
  );

  // Disallowed control characters still report "text is invalid".
  await assert.rejects(
    fixture.service.sendMentionsFromOutbound(SOURCE, {
      clientMessageId: 'limit-ctrl-1',
      conversationId: CONVERSATION,
      text: 'bad\u0000text',
      targets: [{ requestId: 'limit-ctrl-1:target', targetBotId: TARGET }],
    }),
    (error) => error instanceof PeerRequestError
      && error.code === 'BAD_REQUEST'
      && error.message === 'text is invalid',
  );
});

test('sendFromLaptop gates twin.peer.teamsMessageId behind readTeamsMessageIdEnabled and ignores client-supplied teamsMessageId', async () => {
  // Default off (Phase 1 safe): no twin.peer.teamsMessageId emitted on the wire.
  const offFixture = serviceFixture();
  await offFixture.service.sendFromLaptop(SOURCE, {
    requestId: 'req-off-1',
    conversationId: CONVERSATION,
    targetBotId: TARGET,
    text: 'hello default off',
    teamsMessageId: 'client-spoofed-id',
  });
  const offSend = offFixture.calls.find((c) => c.kind === 'send');
  assert.equal(offSend.message.metadata?.[PEER_MESSAGE_METADATA.teamsMessageId], undefined);

  // Enabled (Phase 2): stamps Relay-confirmed postMention ID and ignores client-supplied ID.
  const onFixture = serviceFixture({
    readTeamsMessageIdEnabled: async () => true,
    postMention: async () => '1798039197508',
  });
  await onFixture.service.sendFromLaptop(SOURCE, {
    requestId: 'req-on-1',
    conversationId: CONVERSATION,
    targetBotId: TARGET,
    text: 'hello enabled',
    teamsMessageId: 'client-spoofed-id',
  });
  const onSend = onFixture.calls.find((c) => c.kind === 'send');
  assert.equal(onSend.message.metadata?.[PEER_MESSAGE_METADATA.teamsMessageId], '1798039197508');
});

test('readTeamsMessageIdEnabled failure degrades gracefully without blocking Peer forwarding on both send paths', async () => {
  const readFailure = async () => { throw new Error('storage read timed out'); };

  // 1. sendPeerMessage (sendFromLaptop): one Teams display post, one central submission, omitted teamsMessageId.
  const direct = serviceFixture({
    readTeamsMessageIdEnabled: readFailure,
    postMention: async (botId, conversationId, mentioned, text) => {
      direct.calls.push({ kind: 'mention', botId, conversationId, mentioned, text });
      return '1798039197777';
    },
  });
  const directResult = await direct.service.sendFromLaptop(SOURCE, {
    requestId: 'req-read-fail-direct',
    conversationId: CONVERSATION,
    targetBotId: TARGET,
    text: 'direct message survives setting read failure',
  });
  assert.equal(directResult.metadata?.peerStatus, 'accepted');
  assert.equal(directResult.metadata?.teamsMessageId, '1798039197777');
  assert.equal(direct.calls.filter((c) => c.kind === 'mention').length, 1);
  const directSends = direct.calls.filter((c) => c.kind === 'send');
  assert.equal(directSends.length, 1);
  assert.equal(directSends[0].message.metadata?.[PEER_MESSAGE_METADATA.teamsMessageId], undefined);

  // 2. Committed sendActivity (handleOutbound -> sendMentionsFromOutbound): one Teams post, one central submission per target, omitted teamsMessageId.
  const outbound = serviceFixture({
    readTeamsMessageIdEnabled: readFailure,
    getBot: (id) => (id === SOURCE || id === TARGET || id === OTHER
      ? { botAppId: id, displayName: id }
      : undefined),
  });
  let teamsPosts = 0;
  const socketEvents = [];
  const adapter = {
    async continueConversation(_botId, _ref, handler) {
      await handler({
        async sendActivity() {
          teamsPosts++;
          return { id: '1798039197888' };
        },
      });
    },
  };
  await handleOutbound(
    { emit: (event, value) => socketEvents.push({ event, value }) },
    { adapters: new Map([[SOURCE, adapter]]) },
    { getByBotAppId: () => ({ botAppId: SOURCE }) },
    SOURCE,
    {
      requestId: 'req-read-fail-outbound',
      clientMessageId: 'client-read-fail-1',
      conversationId: CONVERSATION,
      serviceUrl: 'https://smba.trafficmanager.net/amer/',
      activity: {
        type: 'message',
        text: '<at>Target Twin</at> <at>Other Twin</at> survives setting read failure',
        entities: [
          { type: 'mention', mentioned: { id: `28:${TARGET}`, name: 'Target Twin' }, text: '<at>Target Twin</at>' },
          { type: 'mention', mentioned: { id: `28:${OTHER}`, name: 'Other Twin' }, text: '<at>Other Twin</at>' },
        ],
        channelData: {
          twinCommittedMessage: true,
          twinClientMessageId: 'client-read-fail-1',
          twinPeerNetworkEnabled: true,
        },
      },
    },
    outbound.service,
  );
  assert.equal(teamsPosts, 1);
  const outboundSends = outbound.calls.filter((c) => c.kind === 'send');
  assert.equal(outboundSends.length, 2);
  for (const sendCall of outboundSends) {
    assert.equal(sendCall.message.metadata?.[PEER_MESSAGE_METADATA.teamsMessageId], undefined);
  }
  assert.equal(socketEvents.some((e) => e.event === 'peerDeliveryFailed'), false);
  const acceptedEvent = socketEvents.find((e) => e.event === 'peerDeliveryAccepted');
  assert.ok(acceptedEvent);
  assert.equal(acceptedEvent.value.accepted.length, 2);
});

test('destination inbox persists teamsMessageId across Table round-trip and redelivery, validates format, and treats teamsMessageId drift as duplicate', async () => {
  const entities = new Map();
  const fakeTableClient = {
    async createEntity(entity) {
      const key = `${entity.partitionKey}\0${entity.rowKey}`;
      if (entities.has(key)) throw Object.assign(new Error('conflict'), { statusCode: 409 });
      entities.set(key, structuredClone(entity));
    },
    async getEntity(pk, rk) {
      const row = entities.get(`${pk}\0${rk}`);
      if (!row) throw Object.assign(new Error('not found'), { statusCode: 404 });
      return structuredClone(row);
    },
    async *listEntities() {
      for (const row of entities.values()) yield structuredClone(row);
    },
    async updateEntity(patch) {
      const key = `${patch.partitionKey}\0${patch.rowKey}`;
      entities.set(key, { ...entities.get(key), ...patch });
    },
  };
  const inbox = new TablePeerInboxStore(fakeTableClient);
  const fixture = serviceFixture({ inbox });

  // Invalid teamsMessageId is rejected with BAD_REQUEST.
  await assert.rejects(
    fixture.service.acceptFromPeer({
      tenant: '',
      message: textMessage('peer-bad-tid', 'hello', { [PEER_MESSAGE_METADATA.teamsMessageId]: 'bad id' }),
      configuration: undefined,
      metadata: routing(),
    }, PEER_OID),
    (error) => error instanceof PeerRequestError && error.code === 'BAD_REQUEST',
  );

  // Accepted while disconnected → persisted in Table → delivered on reconnect with teamsMessageId intact.
  await fixture.service.acceptFromPeer({
    tenant: '',
    message: textMessage('peer-tid-1', 'Can you review the guide?', { [PEER_MESSAGE_METADATA.teamsMessageId]: '1798039197508' }),
    configuration: undefined,
    metadata: routing(),
  }, PEER_OID);

  // Retry with same messageId + same text but different teamsMessageId is an idempotent duplicate.
  const dup = await fixture.service.acceptFromPeer({
    tenant: '',
    message: textMessage('peer-tid-1', 'Can you review the guide?', { [PEER_MESSAGE_METADATA.teamsMessageId]: '1798039199999' }),
    configuration: undefined,
    metadata: routing(),
  }, PEER_OID);
  assert.equal(dup.role, Role.ROLE_AGENT);

  fixture.connect();
  await fixture.service.deliverPending(TARGET);
  assert.equal(fixture.events.length, 1);
  assert.equal(fixture.events[0].event, 'peerMessage');
  assert.equal(fixture.events[0].value.messageId, 'peer-tid-1');
  assert.equal(fixture.events[0].value.teamsMessageId, '1798039197508');

  // Message without teamsMessageId delivers cleanly with teamsMessageId omitted.
  await fixture.service.acceptFromPeer({
    tenant: '',
    message: textMessage('peer-no-tid', 'legacy sender'),
    configuration: undefined,
    metadata: routing(),
  }, PEER_OID);
  await delay(20);
  const legacyEvent = fixture.events.find((e) => e.value.messageId === 'peer-no-tid');
  assert.ok(legacyEvent);
  assert.equal('teamsMessageId' in legacyEvent.value, false);
});

test('relay-to-recipient contract: identical posts and group-chat threaded reply deliver exact teamsMessageId for reactActivity without history lookup', async () => {
  const fixture = serviceFixture({
    readTeamsMessageIdEnabled: async () => true,
  });
  fixture.connect();
  // Wire central.sendMessage directly into destination acceptFromPeer to exercise full Relay->Peer->Relay->Recipient contract.
  const originalSend = fixture.service.options.central;
  const centralDirect = {
    async forScope() {
      return {
        key: 'test',
        config: { url: 'https://peer.example.test', callerOid: PEER_OID },
        central: {
          async getReception() { return true; },
          async registerBot() {},
          async listPeers() { return [{ botId: SOURCE, displayName: 'Source Twin' }, { botId: TARGET, displayName: 'Target Twin' }]; },
          async sendMessage(message, route) {
            return fixture.service.acceptFromPeer({
              tenant: '',
              message,
              configuration: undefined,
              metadata: {
                [PEER_ROUTING_METADATA.senderBotId]: route.senderBotId,
                [PEER_ROUTING_METADATA.targetBotId]: route.targetBotId,
                [PEER_ROUTING_METADATA.scopeId]: route.scopeId,
                ...(route.requestId ? { [PEER_ROUTING_METADATA.requestId]: route.requestId } : {}),
              },
            }, PEER_OID);
          },
        },
      };
    },
    async forManagement() { return this.forScope(); },
    async assertScopeCaller() { return this.forScope(); },
  };
  void originalSend;
  const contractFixture = serviceFixture({
    router: centralDirect,
    readTeamsMessageIdEnabled: async () => true,
  });
  contractFixture.connect();

  // Two distinct posts with identical text in the same group chat (one top-level, one threaded reply).
  await contractFixture.service.sendMentionsFromOutbound(SOURCE, {
    clientMessageId: 'same-text-1',
    conversationId: CONVERSATION,
    text: 'Can you review the guide?',
    teamsMessageId: '1798039197508',
    targets: [{ requestId: `same-text-1:${TARGET}`, targetBotId: TARGET }],
  });
  await contractFixture.service.sendMentionsFromOutbound(SOURCE, {
    clientMessageId: 'same-text-2',
    conversationId: CONVERSATION,
    text: 'Can you review the guide?',
    teamsMessageId: '1798039198888',
    targets: [{ requestId: `same-text-2:${TARGET}`, targetBotId: TARGET }],
  });
  await delay(30);

  const delivered = fixture.events.filter((e) => e.event === 'peerMessage').map((e) => e.value);
  assert.equal(delivered.length, 2);
  assert.equal(delivered[0].teamsMessageId, '1798039197508');
  assert.equal(delivered[1].teamsMessageId, '1798039198888');
  assert.notEqual(delivered[0].messageId, delivered[0].teamsMessageId);
  assert.notEqual(delivered[1].messageId, delivered[1].teamsMessageId);

  // Recipient reacts directly using delivered conversationId + teamsMessageId (no history lookup).
  const putUrls = [];
  const reactionResults = [];
  const adapter = {
    ConnectorClientKey: 'connector',
    async continueConversation(botId, _ref, handler) {
      assert.equal(botId, TARGET);
      await handler({
        turnState: new Map([['connector', {
          axiosInstance: {
            async put(url) { putUrls.push(url); return { status: 200 }; },
          },
        }]]),
      });
    },
  };
  for (const [idx, ev] of delivered.entries()) {
    await handleReaction(
      { emit: (_e, v) => reactionResults.push(v) },
      { adapters: new Map([[TARGET, adapter]]) },
      { getByBotAppId: () => ({ botAppId: TARGET }) },
      TARGET,
      {
        type: 'reactActivity',
        requestId: `react-${idx}`,
        conversationId: ev.conversationId,
        activityId: ev.teamsMessageId,
        reactionType: 'like',
        op: 'add',
        serviceUrl: 'https://smba.trafficmanager.net/amer/',
      },
    );
  }
  assert.deepEqual(putUrls, [
    `v3/conversations/${CONVERSATION}/activities/1798039197508/reactions/like`,
    `v3/conversations/${CONVERSATION}/activities/1798039198888/reactions/like`,
  ]);
  assert.deepEqual(reactionResults.map((r) => ({ id: r.messageId, err: r.error })), [
    { id: '1798039197508', err: undefined },
    { id: '1798039198888', err: undefined },
  ]);
});
