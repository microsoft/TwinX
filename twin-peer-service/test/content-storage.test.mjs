// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { Message, Role, Task, TaskState } from '@a2a-js/sdk';
import { AzureTablePeerStore } from '../dist/table-store.js';
import { SqlitePeerStore } from '../dist/sqlite-store.js';
import { TransientContent } from '../dist/content.js';
import { RetryWorker } from '../dist/retry-worker.js';
import { TaskWorker } from '../dist/task-worker.js';
import { messageKey } from '../dist/keys.js';

const secret = 'CONTENT-MUST-NOT-BE-PERSISTED';
const message = { messageId: 'message', contextId: 'context', taskId: '', role: Role.ROLE_USER,
  parts: [{ content: { $case: 'text', value: secret }, metadata: undefined, filename: '', mediaType: 'text/plain' }],
  metadata: undefined, extensions: [], referenceTaskIds: [] };
const task = { id: 'task', contextId: 'context',
  status: { state: TaskState.TASK_STATE_SUBMITTED, timestamp: new Date().toISOString(), message },
  history: [message], artifacts: [], metadata: { 'twin.peer.senderBotId': 'sender' } };
const taskRecord = () => ({ key: messageKey('task'), taskId: 'task', contextId: 'context',
  submissionMessageId: 'message', requestId: 'request', senderBotId: 'sender', targetBotId: 'target',
  scopeId: 'scope', sourceRelayOid: 'relay', payloadJson: JSON.stringify(message), payloadHash: 'hash',
  taskJson: JSON.stringify(Task.toJSON(task)), deliveryStatus: 'pending', attemptCount: 0, revision: 0,
  createdAtMs: Date.now(), updatedAtMs: Date.now(), expiresAtMs: Date.now() + 60_000,
  nextActionAtMs: Date.now() - 1, leaseUntilMs: 0 });
const messageRecord = () => ({ key: messageKey('message'), messageId: 'message', contextId: 'context',
  senderBotId: 'sender', targetBotId: 'target', scopeId: 'scope', requestId: 'request',
  payloadJson: JSON.stringify(message), payloadHash: 'hash', acknowledgementId: 'ack', status: 'pending',
  acceptedAtMs: Date.now(), expiresAtMs: Date.now() + 60_000, nextAttemptAtMs: Date.now() - 1,
  attemptCount: 0, leaseUntilMs: 0 });

function fixture() {
  const rows = new Map(), writes = [];
  let version = 0;
  const key = r => `${r.partitionKey}\0${r.rowKey}`;
  const error = statusCode => Object.assign(new Error('Table failure'), { statusCode });
  const table = {
    async createEntity(row) {
      if (rows.has(key(row))) throw error(409);
      writes.push(structuredClone(row));
      rows.set(key(row), { ...structuredClone(row), etag: String(++version) });
    },
    async getEntity(partitionKey, rowKey) {
      const row = rows.get(key({ partitionKey, rowKey }));
      if (!row) throw error(404);
      return structuredClone(row);
    },
    async updateEntity(row, mode, options) {
      const old = rows.get(key(row));
      if (!old) throw error(404);
      if (options?.etag && options.etag !== old.etag) throw error(412);
      writes.push(structuredClone(row));
      rows.set(key(row), { ...(mode === 'Merge' ? old : {}), ...structuredClone(row), etag: String(++version) });
    },
    async submitTransaction(actions) {
      for (const [operation, row, mode, options] of actions) {
        if (operation === 'create') await this.createEntity(row);
        else await this.updateEntity(row, mode, options);
      }
    },
    async *listEntities() { yield* [...rows.values()].map(row => structuredClone(row)); },
  };
  const open = () => {
    const store = new AzureTablePeerStore('https://example.table.core.windows.net', 'TestPeer',
      { getToken: async () => { throw new Error('No network is permitted'); } });
    Object.assign(store, { messages: table, tasks: table, bots: { getEntity: async () => ({
      botId: 'target', homeRelayUrl: 'https://relay.example.test', relayOid: 'relay',
    }) }, due: { sync: async () => {} } });
    return store;
  };
  return { rows, writes, table, open };
}

test('Azure message writes retain metadata, never bodies/errors, and restart does not replay a duplicate', async () => {
  const f = fixture(), store = f.open(), record = messageRecord();
  await store.acceptMessage(record);
  assert.equal((await store.getMessage('message')).payloadJson, record.payloadJson);
  assert.equal((await store.acceptMessage(record)).duplicate, true);
  await assert.rejects(store.acceptMessage({ ...record, payloadHash: 'different' }), /different content/);
  const claimed = await store.beginAttempt(await store.getMessage('message'), Date.now(), Date.now() + 1_000);
  await store.finishAttempt(record.key, claimed.attemptCount, {
    status: 'pending', completedAtMs: Date.now(), nextAttemptAtMs: Date.now() - 1, error: secret,
  });
  const restarted = f.open();
  assert.equal((await restarted.acceptMessage(record)).duplicate, true);
  assert.equal((await restarted.getMessage('message')).payloadJson, '');
  const worker = new RetryWorker(restarted, { send: () => assert.fail('lost bodies must not be sent') }, {
    maxAttempts: 6, baseRetryMs: 1, maxRetryMs: 10, batchSize: 1, leaseMs: 1_000, intervalMs: 1_000,
  });
  const lost = await restarted.getMessage('message');
  restarted.listDueMessages = async () => [lost];
  await worker.tick();
  assert.equal((await restarted.getMessage('message')).status, 'failed');
  assert.equal((await restarted.getMessage('message')).lastError, 'CONTENT_UNAVAILABLE');
  assert.ok(!JSON.stringify(f.writes).includes(secret));
  assert.equal(f.writes.find(row => row.rowKey === 'message').payloadJson, '');
});

test('Azure Tasks keep input/results in memory while persisted states survive restart and ownership stays intact', async () => {
  const f = fixture(), store = f.open(), record = taskRecord();
  await store.acceptTask(record);
  const claimed = await store.claimTask(await store.getTask('task'), Date.now(), Date.now() + 1_000);
  assert.equal(claimed.payloadJson, record.payloadJson);
  const completed = { ...task, status: { ...task.status, state: TaskState.TASK_STATE_COMPLETED },
    artifacts: [{ artifactId: 'result', name: secret, description: secret, parts: message.parts, metadata: undefined, extensions: [] }] };
  await store.updateTask(record.key, claimed.revision, { deliveryStatus: 'terminal', executionTaskId: 'execution',
    taskJson: JSON.stringify(Task.toJSON(completed)), lastError: secret });
  const live = await store.getTask('task');
  assert.ok(live.taskJson.includes(secret));
  assert.equal((await store.acceptTask(record)).record.deliveryStatus, 'terminal');
  assert.equal(await store.updateTask(record.key, claimed.revision, { deliveryStatus: 'pending' }), false);
  const restarted = f.open(), lost = await restarted.getTask('task');
  assert.equal(lost.sourceRelayOid, 'relay');
  assert.equal(lost.executionTaskId, 'execution');
  assert.equal(lost.deliveryStatus, 'terminal');
  assert.equal(lost.payloadJson, '');
  assert.deepEqual(Task.fromJSON(JSON.parse(lost.taskJson)).artifacts, []);
  assert.equal(Task.fromJSON(JSON.parse(lost.taskJson)).status.state, TaskState.TASK_STATE_COMPLETED);
  assert.ok(!JSON.stringify(f.writes).includes(secret));
});

test('a legacy pending body moves to memory on claim and is never written back during retry', async () => {
  const f = fixture(), record = messageRecord();
  await f.open().acceptMessage(record);
  f.rows.get(`${record.key}\0message`).payloadJson = record.payloadJson;
  const store = f.open();
  const claimed = await store.beginAttempt(await store.getMessage('message'), Date.now(), Date.now() + 1_000);
  assert.equal(claimed.payloadJson, record.payloadJson);
  await store.finishAttempt(record.key, claimed.attemptCount, {
    status: 'pending', completedAtMs: Date.now(), nextAttemptAtMs: Date.now(), error: 'offline',
  });
  assert.equal((await store.getMessage('message')).payloadJson, record.payloadJson);
  assert.ok(!JSON.stringify(f.writes).includes(secret));
});

test('message and Task bodies remain isolated even when their external IDs are equal', async () => {
  const f = fixture(), store = f.open(), record = taskRecord();
  await store.acceptTask(record);
  const other = { ...messageRecord(), messageId: record.taskId, key: record.key, payloadJson: '{"text":"other"}' };
  await store.acceptMessage(other);
  assert.equal((await store.getTask(record.taskId)).payloadJson, record.payloadJson);
  assert.equal((await store.getMessage(other.messageId)).payloadJson, other.payloadJson);
  await store.expireMessage(other.key, Date.now());
  assert.equal((await store.getTask(record.taskId)).payloadJson, record.payloadJson);
});

test('missing Task input fails tracking without execution; a known execution can still be polled', async () => {
  for (const executionTaskId of [undefined, 'execution']) {
    const f = fixture(), store = f.open(), record = taskRecord();
    await store.acceptTask(record);
    if (executionTaskId) await store.updateTask(record.key, 0, { executionTaskId, deliveryStatus: 'tracking' });
    const restarted = f.open();
    const candidate = await restarted.getTask('task');
    restarted.listDueTasks = async () => [candidate];
    let polls = 0;
    const worker = new TaskWorker(restarted, {
      startTask: () => assert.fail('must not resubmit lost input'),
      getTask: async () => { polls++; return { ...task, id: 'execution',
        status: { ...task.status, state: TaskState.TASK_STATE_COMPLETED }, history: [] }; },
    }, { maxAttempts: 6, baseRetryMs: 1, maxRetryMs: 10, pollMs: 10,
      batchSize: 1, leaseMs: 1_000, intervalMs: 1_000 });
    await worker.tick();
    const result = await restarted.getTask('task');
    assert.equal(polls, executionTaskId ? 1 : 0);
    assert.equal(result.deliveryStatus, executionTaskId ? 'terminal' : 'failed');
    if (!executionTaskId) assert.equal(result.lastError, 'CONTENT_UNAVAILABLE');
  }
});

test('transient content expires, rejects excess admission, and failed or racing writes never replace a good body', async t => {
  t.mock.timers.enable({ apis: ['Date', 'setTimeout'], now: Date.now() });
  const cache = new TransientContent(128, 1);
  await cache.write('one', { text: 'one' }, 10, async () => {});
  await assert.rejects(cache.write('two', { text: 'two' }, 10, async () => assert.fail()), /CAPACITY/);
  await assert.rejects(cache.write('one', { text: 'bad' }, 10, async () => { throw new Error('CAS'); }), /CAS/);
  assert.equal(cache.get('one').text, 'one');
  t.mock.timers.tick(10);
  assert.equal(cache.get('one'), undefined);
  let release;
  const pending = cache.write('first', { text: 'first' }, 10, () => new Promise(resolve => { release = resolve; }));
  await assert.rejects(cache.write('second', { text: 'second' }, 10, async () => assert.fail()), /CAPACITY/);
  release(); await pending;
  cache.delete('first');
  await assert.rejects(cache.write('large', { text: 'x'.repeat(100) }, 10, async () => assert.fail()), /CAPACITY/);
});

test('Local Lab SQLite snapshots use the same content-free durable boundary', async t => {
  const dir = await mkdtemp(join(tmpdir(), 'peer-content-')), file = join(dir, 'peer.db');
  t.after(() => rm(dir, { recursive: true, force: true }));
  const store = new SqlitePeerStore(file);
  await store.initialize();
  await store.acceptMessage(messageRecord());
  await store.acceptTask(taskRecord());
  assert.ok((await store.getTask('task')).payloadJson.includes(secret));
  store.close();
  assert.ok(!(await readFile(file)).includes(Buffer.from(secret)));
  const reopened = new SqlitePeerStore(file);
  await reopened.initialize();
  try {
    assert.equal((await reopened.getMessage('message')).payloadJson, '');
    assert.equal((await reopened.getTask('task')).deliveryStatus, 'pending');
    assert.ok(!(await reopened.getTask('task')).taskJson.includes(secret));
  } finally { reopened.close(); }
});

test('out-of-order persistence responses cannot replace newer Task content or extend an expired body deadline', async t => {
  t.mock.timers.enable({ apis: ['Date', 'setTimeout'], now: Date.now() });
  const cache = new TransientContent();
  let release;
  const stale = cache.write('task', { result: 'old' }, 100,
    () => new Promise(resolve => { release = resolve; }), 1);
  await cache.write('task', { result: 'new' }, 100, async () => {}, 2);
  release(); await stale;
  assert.equal(cache.get('task').result, 'new');
  const expired = cache.write('slow', { result: 'late' }, 10,
    () => new Promise(resolve => { release = resolve; }));
  t.mock.timers.tick(10);
  release(); await expired;
  assert.equal(cache.get('slow'), undefined);
});

test('Task admission waits for input publication after metadata commits but before the create response', async () => {
  const f = fixture(), store = f.open(), record = { ...taskRecord(), payloadJson: JSON.stringify(Message.toJSON(message)) };
  let release, committed;
  const response = new Promise(resolve => { release = resolve; });
  const commit = new Promise(resolve => { committed = resolve; });
  const create = f.table.createEntity.bind(f.table);
  f.table.createEntity = async row => { await create(row); committed(); await response; };
  let starts = 0;
  const worker = new TaskWorker(store, {
    startTask: async (_url, input) => {
      starts++;
      assert.equal(input.parts[0].content.value, secret);
      return { ...task, id: 'execution', status: { ...task.status, state: TaskState.TASK_STATE_WORKING } };
    },
  }, { maxAttempts: 6, baseRetryMs: 1, maxRetryMs: 10, pollMs: 10,
    batchSize: 1, leaseMs: 1_000, intervalMs: 1_000 });
  const accepted = store.acceptTask(record);
  await commit;
  const tick = worker.tick();
  await new Promise(resolve => setImmediate(resolve));
  try {
    assert.equal(starts, 0);
    assert.equal(f.rows.get(`${record.key}\0task`).deliveryStatus, 'pending',
      'a successful write still awaiting its response must not be interpreted as content loss');
  } finally {
    release();
    await Promise.all([accepted, tick]);
  }
  assert.equal(starts, 1);
  assert.equal((await store.getTask(record.taskId)).deliveryStatus, 'tracking');
});

test('publication waiters survive rejected writes and stale responses cannot revive an expired newer revision', async t => {
  t.mock.timers.enable({ apis: ['Date', 'setTimeout'], now: Date.now() });
  const cache = new TransientContent();
  let release;
  const stale = cache.write('task', { result: 'old' }, 100,
    () => new Promise(resolve => { release = resolve; }), 1);
  await cache.write('task', { result: 'new' }, 10, async () => {}, 2);
  t.mock.timers.tick(10);
  const waiting = cache.read('task');
  release(); await stale;
  assert.equal(await waiting, undefined, 'newer expiry must not permit old input to be republished');
  await cache.write('task', { result: 'good' }, 100, async () => {}, 3);
  const failure = cache.write('task', { result: 'uncommitted' }, 100,
    () => new Promise((_resolve, reject) => { release = () => reject(new Error('CAS')); }), 4);
  const rejected = assert.rejects(failure, /CAS/);
  const read = cache.read('task');
  release(); await rejected;
  assert.equal((await read).result, 'good', 'failed CAS content must not leak to a waiting reader');
  assert.equal(cache.publishing.size, 0, 'coordination state is released after every write settles');
});
