// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { test } from 'node:test';
import { Role, TaskState } from '@a2a-js/sdk';
import { InMemoryPeerStore } from '../dist/memory-store.js';
import { PeerService, ROUTING_METADATA } from '../dist/peer-service.js';
import { TaskWorker } from '../dist/task-worker.js';

const RELAY_A = '11111111-1111-4111-8111-111111111111';
const RELAY_B = '22222222-2222-4222-8222-222222222222';
const BOT_A = 'aaaaaaaa-1111-4111-8111-111111111111';
const BOT_B = 'bbbbbbbb-2222-4222-8222-222222222222';

function message(messageId = 'task-worker-submission', contextId = 'task-worker-context') {
  return {
    messageId,
    contextId,
    taskId: '',
    role: Role.ROLE_USER,
    parts: [{
      content: { $case: 'text', value: 'Analyze the supplied repository.' },
      metadata: undefined,
      filename: '',
      mediaType: 'text/plain',
    }],
    metadata: undefined,
    extensions: [],
    referenceTaskIds: [],
  };
}

test('task list paginates by context and pending cancellation enforces owner scope', async () => {
  let now = 1_000;
  const store = new InMemoryPeerStore();
  const service = new PeerService(store, {
    messageTtlMs: 60_000,
    maxMessageChars: 30_000,
    allowInsecureRelayUrls: true,
    now: () => now,
  });
  await service.registerBot(RELAY_A, {
    botId: BOT_A,
    homeRelayUrl: 'http://relay-a.test/peer/a2a',
    displayName: 'Alpha',
  });
  await service.registerBot(RELAY_B, {
    botId: BOT_B,
    homeRelayUrl: 'http://relay-b.test/peer/a2a',
    displayName: 'Beta',
    acceptPeerMessages: true,
  });
  await service.reportParticipation(RELAY_A, { botId: BOT_A, scopeId: 'scope', active: true });
  await service.reportParticipation(RELAY_B, { botId: BOT_B, scopeId: 'scope', active: true });
  const submit = (messageId) => service.acceptMessage(RELAY_A, {
    tenant: '',
    message: message(messageId, 'conversation-task-context'),
    configuration: {
      acceptedOutputModes: ['text/plain'],
      taskPushNotificationConfig: undefined,
      historyLength: 0,
      returnImmediately: true,
    },
    metadata: {
      [ROUTING_METADATA.senderBotId]: BOT_A,
      [ROUTING_METADATA.targetBotId]: BOT_B,
      [ROUTING_METADATA.scopeId]: 'scope',
      [ROUTING_METADATA.requestId]: `${messageId}-request`,
    },
  });
  const first = await submit('list-cancel-1');
  now += 1;
  await submit('list-cancel-2');
  const page1 = await service.listTasks(RELAY_A, {
    contextId: 'conversation-task-context',
    pageSize: 1,
  });
  assert.equal(page1.tasks.length, 1);
  assert.equal(page1.totalSize, 2);
  assert.ok(page1.nextPageToken);
  assert.equal((await service.listTasks(RELAY_B, {
    contextId: 'conversation-task-context',
  })).totalSize, 0);
  await assert.rejects(
    service.cancelTask(RELAY_A, first.id, {
      [ROUTING_METADATA.senderBotId]: BOT_A,
      [ROUTING_METADATA.scopeId]: 'different-scope',
    }),
    /outside the requesting bot or scope/,
  );
  const canceled = await service.cancelTask(RELAY_A, first.id, {
    [ROUTING_METADATA.senderBotId]: BOT_A,
    [ROUTING_METADATA.scopeId]: 'scope',
  });
  assert.equal(canceled.status.state, TaskState.TASK_STATE_CANCELED);
  const page2 = await service.listTasks(RELAY_A, {
    contextId: 'conversation-task-context',
    pageSize: 1,
    pageToken: page1.nextPageToken,
  });
  assert.equal(page2.tasks.length, 1);
  assert.equal(page2.tasks[0].id, first.id);
  assert.notEqual(page2.tasks[0].id, page1.tasks[0].id);
  assert.equal(page2.nextPageToken, '');
  let starts = 0;
  const worker = new TaskWorker(store, {
    async send() {},
    async startTask() {
      starts += 1;
      return destinationTask('remaining-execution', TaskState.TASK_STATE_SUBMITTED);
    },
    async getTask() { throw new Error('must not poll canceled task'); },
  }, {
    maxAttempts: 1,
    baseRetryMs: 10,
    maxRetryMs: 10,
    pollMs: 10,
    batchSize: 10,
    leaseMs: 1_000,
    intervalMs: 1_000,
    participationTtlMs: 60_000,
    now: () => now,
  });
  await worker.tick();
  assert.equal(starts, 1, 'only the second, still-pending task may execute');
});

function destinationTask(id, state, artifacts = []) {
  return {
    id,
    contextId: 'destination-context',
    status: {
      state,
      timestamp: new Date(1_000).toISOString(),
      message: undefined,
    },
    artifacts,
    history: [],
    metadata: undefined,
  };
}

test('task worker durably delivers, polls progress, and preserves terminal Artifact', async () => {
  let now = 1_000;
  const store = new InMemoryPeerStore();
  const service = new PeerService(store, {
    messageTtlMs: 60_000,
    maxMessageChars: 30_000,
    allowInsecureRelayUrls: true,
    now: () => now,
  });
  await service.registerBot(RELAY_A, {
    botId: BOT_A,
    homeRelayUrl: 'http://relay-a.test/peer/a2a',
    displayName: 'Alpha',
    ownerOid: RELAY_A,
  });
  await service.registerBot(RELAY_B, {
    botId: BOT_B,
    homeRelayUrl: 'http://relay-b.test/peer/a2a',
    displayName: 'Beta',
    acceptPeerMessages: true,
  });
  await service.reportParticipation(RELAY_A, { botId: BOT_A, scopeId: 'scope', active: true });
  await service.reportParticipation(RELAY_B, { botId: BOT_B, scopeId: 'scope', active: true });
  const submitted = await service.acceptMessage(RELAY_A, {
    tenant: '',
    message: message(),
    configuration: {
      acceptedOutputModes: ['text/plain'],
      taskPushNotificationConfig: undefined,
      historyLength: 10,
      returnImmediately: true,
    },
    metadata: {
      [ROUTING_METADATA.senderBotId]: BOT_A,
      [ROUTING_METADATA.targetBotId]: BOT_B,
      [ROUTING_METADATA.scopeId]: 'scope',
      [ROUTING_METADATA.requestId]: 'task-worker-request',
    },
  });
  assert.equal(submitted.status.state, TaskState.TASK_STATE_SUBMITTED);
  const calls = [];
  let senderReads = 0;
  const getBot = store.getBot.bind(store);
  store.getBot = async botId => {
    if (botId === BOT_A) senderReads++;
    return getBot(botId);
  };
  let poll = 0;
  const delivery = {
    async send() {},
    async startTask(_url, _message, routing) {
      assert.equal('senderDisplayName' in routing, false);
      assert.equal(routing.senderOwnerOid, RELAY_A);
      calls.push({ kind: 'start', routing });
      return destinationTask('execution-1', TaskState.TASK_STATE_SUBMITTED);
    },
    async getTask(_url, taskId) {
      calls.push({ kind: 'get', taskId });
      poll += 1;
      return poll === 1
        ? destinationTask(taskId, TaskState.TASK_STATE_WORKING)
        : destinationTask(taskId, TaskState.TASK_STATE_COMPLETED, [{
            artifactId: 'result',
            name: 'Result',
            description: 'Model output',
            parts: [{
              content: { $case: 'text', value: 'Substantive model-produced analysis.' },
              metadata: undefined,
              filename: '',
              mediaType: 'text/plain',
            }],
            metadata: undefined,
            extensions: [],
          }]);
    },
  };
  const worker = new TaskWorker(store, delivery, {
    maxAttempts: 3,
    baseRetryMs: 10,
    maxRetryMs: 100,
    pollMs: 100,
    batchSize: 10,
    leaseMs: 1_000,
    intervalMs: 1_000,
    participationTtlMs: 60_000,
    now: () => now,
  });
  await worker.tick();
  let current = await service.getTask(RELAY_A, submitted.id);
  assert.equal(current.status.state, TaskState.TASK_STATE_SUBMITTED);
  assert.equal(calls[0].routing.centralTaskId, submitted.id);
  now += 100;
  await worker.tick();
  current = await service.getTask(RELAY_A, submitted.id);
  assert.equal(current.status.state, TaskState.TASK_STATE_WORKING);
  now += 100;
  await worker.tick();
  current = await service.getTask(RELAY_A, submitted.id);
  assert.equal(current.status.state, TaskState.TASK_STATE_COMPLETED);
  assert.equal(current.artifacts[0].parts[0].content.value, 'Substantive model-produced analysis.');
  now += 100_000;
  await worker.tick();
  assert.equal(calls.filter((call) => call.kind === 'start').length, 1);
  assert.equal(calls.filter((call) => call.kind === 'get').length, 2);
  assert.equal(senderReads, 1, 'owner is read at dispatch, not on Task progress polls');
});

test('task worker backs off idle scans and wakes immediately on nudge', { timeout: 5_000 }, async (t) => {
  const store = new InMemoryPeerStore();
  let scanCount = 0;
  const origListDueTasks = store.listDueTasks.bind(store);
  store.listDueTasks = async (nowMs, limit) => {
    scanCount += 1;
    return origListDueTasks(nowMs, limit);
  };
  const worker = new TaskWorker(
    store,
    {
      async send() {},
      async startTask() { throw new Error('unused'); },
      async getTask() { throw new Error('unused'); },
      async cancelTask() { throw new Error('unused'); },
    },
    {
      maxAttempts: 1,
      baseRetryMs: 10,
      maxRetryMs: 100,
      pollMs: 20,
      batchSize: 10,
      leaseMs: 1_000,
      intervalMs: 20,
      idleIntervalMs: 500,
    },
  );
  worker.start();
  t.after(() => worker.stop());

  // Wait ~180ms: with backoff (0 -> 20 -> 40 -> 80 -> 160), should be ~4-5 scans instead of 9+.
  await new Promise((resolve) => setTimeout(resolve, 180));
  const scansBeforeNudge = scanCount;
  assert.ok(scansBeforeNudge >= 2 && scansBeforeNudge <= 6, `expected backed-off scans, got ${scansBeforeNudge}`);

  // While parked on a long idle delay, nudge() triggers an immediate scan.
  worker.nudge();
  await new Promise((resolve) => setTimeout(resolve, 15));
  assert.ok(scanCount > scansBeforeNudge, 'nudge() should trigger an immediate scan');
});
