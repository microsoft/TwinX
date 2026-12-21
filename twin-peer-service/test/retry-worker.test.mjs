// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { test } from 'node:test';
import { Role } from '@a2a-js/sdk';
import { InMemoryPeerStore } from '../dist/memory-store.js';
import { PeerService, ROUTING_METADATA } from '../dist/peer-service.js';
import { RetryWorker } from '../dist/retry-worker.js';

const relayOne = '11111111-1111-4111-8111-111111111111';
const relayTwo = '22222222-2222-4222-8222-222222222222';
const botOne = 'aaaaaaaa-1111-4111-8111-111111111111';
const botTwo = 'bbbbbbbb-2222-4222-8222-222222222222';

function message(messageId) {
  return {
    messageId,
    contextId: '',
    taskId: '',
    role: Role.ROLE_USER,
    parts: [
      {
        content: { $case: 'text', value: 'hello' },
        metadata: undefined,
        filename: '',
        mediaType: 'text/plain',
      },
    ],
    metadata: undefined,
    extensions: [],
    referenceTaskIds: [],
  };
}

async function setup(ttlMs, now) {
  const store = new InMemoryPeerStore();
  const service = new PeerService(store, {
    messageTtlMs: ttlMs,
    maxMessageChars: 30_000,
    allowInsecureRelayUrls: true,
    now: () => now.value,
  });
  await service.registerBot(relayOne, {
    botId: botOne,
    homeRelayUrl: 'http://relay-one.test/a2a',
    displayName: 'One',
  });
  await service.registerBot(relayTwo, {
    botId: botTwo,
    homeRelayUrl: 'http://relay-two.test/a2a',
    displayName: 'Two',
    acceptPeerMessages: true,
  });
  await service.reportParticipation(relayOne, {
    botId: botOne,
    scopeId: 'scope',
  });
  await service.reportParticipation(relayTwo, {
    botId: botTwo,
    scopeId: 'scope',
  });
  return { store, service };
}

async function accept(service, messageId) {
  return service.acceptMessage(relayOne, {
    tenant: '',
    message: message(messageId),
    configuration: undefined,
    metadata: {
      [ROUTING_METADATA.senderBotId]: botOne,
      [ROUTING_METADATA.targetBotId]: botTwo,
      [ROUTING_METADATA.scopeId]: 'scope',
    },
  });
}

function worker(store, delivery, now, overrides = {}) {
  return new RetryWorker(store, delivery, {
    maxAttempts: 3,
    baseRetryMs: 100,
    maxRetryMs: 1_000,
    batchSize: 10,
    leaseMs: 1_000,
    intervalMs: 10_000,
    now: () => now.value,
    ...overrides,
  });
}

test('worker drain waits for an active delivery to persist its terminal state', async () => {
  const now = { value: 0 }, { store, service } = await setup(10000, now);
  await accept(service, 'drain-message');
  let release, started;
  const gate = new Promise(resolve => { release = resolve; });
  const entered = new Promise(resolve => { started = resolve; });
  const retry = worker(store, { async send() { started(); await gate; } }, now);
  const tick = retry.tick();
  await entered;
  retry.stop();
  let drained = false;
  const drain = retry.drain().then(() => { drained = true; });
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(drained, false);
  release();
  await Promise.all([tick, drain]);
  assert.equal((await store.getMessage('drain-message')).status, 'delivered');
});

test('retry worker uses bounded exponential backoff and persists attempts', async () => {
  const now = { value: 0 };
  const { store, service } = await setup(10_000, now);
  await accept(service, 'retry-message');
  let calls = 0;
  const delivery = {
    async send() {
      calls += 1;
      if (calls < 3) throw new Error(`failure ${calls}`);
    },
  };
  const retry = worker(store, delivery, now);

  await retry.tick();
  assert.equal(calls, 1);
  assert.equal((await store.getMessage('retry-message')).nextAttemptAtMs, 100);
  now.value = 99;
  await retry.tick();
  assert.equal(calls, 1);
  now.value = 100;
  await retry.tick();
  assert.equal(calls, 2);
  assert.equal((await store.getMessage('retry-message')).nextAttemptAtMs, 300);
  now.value = 300;
  await retry.tick();

  const record = await store.getMessage('retry-message');
  assert.equal(record.status, 'delivered');
  assert.equal(record.attemptCount, 3);
  assert.deepEqual(
    (await store.listAttempts('retry-message')).map((attempt) => attempt.outcome),
    ['retry', 'retry', 'delivered'],
  );
});

test('delivery attaches registry-owned sender attribution and supports ownerless bots', async () => {
  const now = { value: 0 };
  const { store, service } = await setup(10_000, now);
  const deliveries = [];
  const retry = worker(store, { async send(_url, _message, routing) { deliveries.push(routing); } }, now);
  await accept(service, 'ownerless');
  await retry.tick();
  assert.equal(deliveries[0].senderBotId, botOne);
  assert.equal('senderDisplayName' in deliveries[0], false);
  assert.equal(deliveries[0].senderOwnerOid, undefined);
  const ownerOid = 'cccccccc-3333-4333-8333-333333333333';
  await service.registerBot(relayOne, {
    botId: botOne, homeRelayUrl: 'http://relay-one.test/a2a', displayName: 'One', ownerOid,
  });
  await accept(service, 'with-owner');
  await retry.tick();
  assert.equal(deliveries[1].senderOwnerOid, ownerOid);
  assert.equal('senderDisplayName' in deliveries[1], false);
  await assert.rejects(service.acceptMessage(relayOne, {
    tenant: '', message: message('spoofed-owner'), configuration: undefined,
    metadata: {
      [ROUTING_METADATA.senderBotId]: botOne, [ROUTING_METADATA.targetBotId]: botTwo,
      [ROUTING_METADATA.scopeId]: 'scope', 'twin.peer.senderOwnerOid': relayTwo,
    },
  }), /metadata/i, 'senders cannot set delivery-only owner attribution');
});

test('expiry stops retries before max attempts', async () => {
  const now = { value: 0 };
  const { store, service } = await setup(150, now);
  await accept(service, 'expiring-message');
  let calls = 0;
  const retry = worker(
    store,
    {
      async send() {
        calls += 1;
        throw new Error('offline');
      },
    },
    now,
    { maxAttempts: 10 },
  );

  await retry.tick();
  now.value = 100;
  await retry.tick();
  now.value = 150;
  await retry.tick();

  assert.equal(calls, 2);
  assert.equal((await store.getMessage('expiring-message')).status, 'expired');
  assert.equal((await store.listAttempts('expiring-message')).length, 2);
});

test('deduplicated acceptance produces one delivery and maxAttempts is bounded', async () => {
  const now = { value: 0 };
  const { store, service } = await setup(10_000, now);
  const first = await accept(service, 'one-delivery');
  const duplicate = await accept(service, 'one-delivery');
  assert.equal(first.messageId, duplicate.messageId);

  let calls = 0;
  const retry = worker(
    store,
    {
      async send() {
        calls += 1;
        throw new Error('still offline');
      },
    },
    now,
    { maxAttempts: 2 },
  );
  await retry.tick();
  now.value = 100;
  await retry.tick();
  now.value = 10_000;
  await retry.tick();

  assert.equal(calls, 2);
  assert.equal((await store.getMessage('one-delivery')).status, 'failed');
  assert.equal((await store.listAttempts('one-delivery')).length, 2);
});
