// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { createServer } from 'node:http';
import { once } from 'node:events';
import { test } from 'node:test';
import { Role } from '@a2a-js/sdk';
import { createAgentCard } from '../dist/a2a-handler.js';
import { createApp } from '../dist/app.js';
import { EntraBearerAuthenticator } from '../dist/auth.js';
import { InMemoryPeerStore } from '../dist/memory-store.js';
import { PeerService, ROUTING_METADATA } from '../dist/peer-service.js';
import { RetryWorker } from '../dist/retry-worker.js';
import { TaskWorker } from '../dist/task-worker.js';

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

test('worker health tracks per-candidate progress and /healthz returns 503 when stalled', async (t) => {
  const now = { value: 1_000 };
  const { store, service } = await setup(300_000, now);
  const retry = worker(
    store,
    {
      async send() {
        // Advance clock inside delivery to simulate a slow but progressing batch.
        now.value += 80_000;
      },
    },
    now,
    { intervalMs: 60_000, startupGraceMs: 60_000, stallThresholdMs: 120_000 },
  );
  const taskWorker = new TaskWorker(
    store,
    {
      async send() {},
      async startTask() { throw new Error('unused'); },
      async getTask() { throw new Error('unused'); },
      async cancelTask() { throw new Error('unused'); },
    },
    {
      maxAttempts: 1,
      baseRetryMs: 100,
      maxRetryMs: 1_000,
      pollMs: 2_000,
      batchSize: 10,
      leaseMs: 1_000,
      intervalMs: 60_000,
      startupGraceMs: 60_000,
      stallThresholdMs: 120_000,
      now: () => now.value,
    },
  );

  // Before start, workers are not ready yet but healthy (backwards-compatible).
  assert.equal(retry.getHealth().started, false);
  assert.equal(retry.getHealth().healthy, true);

  retry.start();
  taskWorker.start();
  t.after(() => {
    retry.stop();
    taskWorker.stop();
  });
  await Promise.all([retry.drain(), taskWorker.drain()]);

  assert.equal(retry.getHealth().ready, true);
  assert.equal(taskWorker.getHealth().ready, true);

  // A multi-message batch exceeding 120s total stays healthy as long as each message completes within threshold.
  await accept(service, 'batch-1');
  await accept(service, 'batch-2');
  await retry.tick();
  assert.equal(retry.getHealth().healthy, true);
  assert.equal(retry.getHealth().stalled, false);

  const testTenantId = '99999999-9999-4999-8999-999999999999';
  const app = createApp({
    authenticator: new EntraBearerAuthenticator({
      tenantId: testTenantId,
      audience: 'api://peer',
      allowedOids: [relayOne],
      verify: async () => { throw new Error('unused'); },
    }),
    service,
    agentCard: createAgentCard('https://peer.example.test', testTenantId),
    getWorkersHealth: () => ({ retry: retry.getHealth(), task: taskWorker.getHealth() }),
  });
  const server = createServer(app);
  server.listen(0, '127.0.0.1');
  await once(server, 'listening');
  t.after(() => new Promise((resolve) => server.close(resolve)));
  const base = `http://127.0.0.1:${server.address().port}`;

  // Task worker hasn't ticked while retry's batch advanced clock by 160s -> degraded 503.
  const degradedRes = await fetch(`${base}/healthz`);
  assert.equal(degradedRes.status, 503);
  const degradedBody = await degradedRes.json();
  assert.equal(degradedBody.status, 'degraded');
  assert.equal(degradedBody.workers.retry.healthy, true);
  assert.equal(degradedBody.workers.task.stalled, true);

  // Once taskWorker completes a tick, /healthz recovers to 200 ok.
  await taskWorker.tick();
  const okRes = await fetch(`${base}/healthz`);
  assert.equal(okRes.status, 200);
  const okBody = await okRes.json();
  assert.equal(okBody.status, 'ok');
  assert.equal(okBody.workers.retry.ready, true);
  assert.equal(okBody.workers.task.ready, true);

  // Stopping resets readiness and prevents paused workers from turning stalled.
  retry.stop();
  taskWorker.stop();
  now.value += 500_000;
  assert.equal(retry.getHealth().started, false);
  assert.equal(retry.getHealth().ready, false);
  assert.equal(retry.getHealth().stalled, false);
  assert.equal(taskWorker.getHealth().started, false);
  assert.equal(taskWorker.getHealth().ready, false);
  assert.equal(taskWorker.getHealth().stalled, false);
});

test('finishAttempt does not overwrite a committed delivered state after a response timeout', async () => {
  const now = { value: 1_000 };
  const { store, service } = await setup(60_000, now);
  await accept(service, 'ambiguous-commit');

  let deliveries = 0;
  const origFinish = store.finishAttempt.bind(store);
  let simulatedTimeout = false;
  store.finishAttempt = async (key, attemptNumber, update) => {
    await origFinish(key, attemptNumber, update);
    if (update.status === 'delivered' && !simulatedTimeout) {
      simulatedTimeout = true;
      const err = new Error('The operation was aborted due to timeout');
      err.name = 'AbortError';
      throw err;
    }
  };

  const retry = worker(
    store,
    {
      async send() {
        deliveries += 1;
      },
    },
    now,
    { maxAttempts: 3 },
  );

  await retry.tick();
  assert.equal(deliveries, 1);
  assert.equal((await store.getMessage('ambiguous-commit')).status, 'delivered');

  // Advancing past backoff must not re-deliver the already-committed message.
  now.value += 5_000;
  await retry.tick();
  assert.equal(deliveries, 1);
  assert.equal((await store.getMessage('ambiguous-commit')).status, 'delivered');
});
