// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { createHash } from 'node:crypto';
import { Task as TaskCodec, TaskState } from '@a2a-js/sdk';
import { TablePeerTaskStore } from '../dist/peer/task-store.js';
import { TablePeerInboxStore } from '../dist/peer/inbox-store.js';
import { TransientContent } from '../dist/peer/content.js';

const TARGET = 'bbbbbbbb-2222-4222-8222-222222222222';
const key = id => createHash('sha256').update(id).digest('base64url');

function entity(taskId, state = TaskState.TASK_STATE_WORKING, updatedAtMs = 1_000) {
  return {
    partitionKey: TARGET, rowKey: key(taskId), etag: 'v1',
    taskId, senderBotId: 'source', targetBotId: TARGET, scopeId: 'scope',
    contextId: 'context', submissionMessageId: taskId, payloadHash: taskId,
    inputMessageJson: '{}', inputText: 'work', taskJson: '{}',
    state, revision: 1, receivedAtMs: 100, updatedAtMs,
  };
}

test('bound Task reads and CAS updates use point keys, while unbound legacy reads remain compatible', async () => {
  let row = entity('task');
  const calls = { points: [], scans: 0, writes: [] };
  const store = new TablePeerTaskStore({
    async getEntity(partitionKey, rowKey) {
      calls.points.push([partitionKey, rowKey]);
      if (partitionKey !== TARGET || rowKey !== row.rowKey)
        throw Object.assign(new Error('missing'), { statusCode: 404 });
      return structuredClone(row);
    },
    async *listEntities() { calls.scans++; yield structuredClone(row); },
    async updateEntity(value, mode, options) {
      calls.writes.push({ value, mode, options });
      assert.equal(options.etag, row.etag);
      row = { ...value, etag: 'v2' };
    },
  });
  assert.equal((await store.get('task', TARGET)).taskId, 'task');
  assert.equal(await store.get('task', 'wrong-bot'), undefined);
  const updated = await store.update('task', 1, { state: TaskState.TASK_STATE_COMPLETED }, TARGET);
  assert.equal(updated.revision, 2);
  assert.equal(calls.scans, 0);
  assert.equal(calls.writes[0].mode, 'Replace');
  assert.deepEqual(calls.points[0], [TARGET, key('task')]);
  assert.equal(await store.update('task', 1, { state: TaskState.TASK_STATE_FAILED }, TARGET), undefined);
  assert.equal((await store.get('task')).taskId, 'task');
  assert.equal(calls.scans, 1);
});

test('reconnect recovery excludes terminal history but keeps pending, working, and recent undisplayed results', async () => {
  const rows = [
    entity('pending', TaskState.TASK_STATE_SUBMITTED),
    entity('working'),
    entity('recent-result', TaskState.TASK_STATE_COMPLETED, 1_001),
    entity('boundary-result', TaskState.TASK_STATE_COMPLETED, 1_000),
    entity('old-result', TaskState.TASK_STATE_COMPLETED, 1),
    { ...entity('displayed-result', TaskState.TASK_STATE_COMPLETED, 1_001), resultTeamsMessageId: 'posted' },
    entity('failed', TaskState.TASK_STATE_FAILED),
    entity('canceled', TaskState.TASK_STATE_CANCELED),
  ];
  const queries = [];
  const store = new TablePeerTaskStore({
    async *listEntities({ queryOptions }) {
      queries.push(queryOptions);
      yield* rows;
    },
  });
  const recover = await store.listForBot(TARGET, 1_000);
  assert.deepEqual(recover.map(row => row.taskId), ['pending', 'working', 'recent-result']);
  assert.match(queries[0].filter, /PartitionKey eq/);
  assert.match(queries[0].filter, /updatedAtMs gt 1000\.0/);
  assert.equal((await store.listForBot(TARGET)).length, rows.length, 'legacy list contract is unchanged');
});

test('a result display CAS conflict re-reads only the bound Task instead of scanning all bots', async () => {
  let reads = 0;
  const store = new TablePeerTaskStore({
    async getEntity(partitionKey, rowKey) {
      assert.equal(partitionKey, TARGET);
      assert.equal(rowKey, key('task'));
      reads++;
      return { ...entity('task'), ...(reads > 1 ? { resultTeamsMessageId: 'winner' } : {}) };
    },
    async updateEntity() { throw Object.assign(new Error('changed'), { statusCode: 412 }); },
    async *listEntities() { assert.fail('bound display must not scan'); },
  });
  const displayed = await store.setResultDisplay('task', 'loser', TARGET);
  assert.equal(displayed.resultTeamsMessageId, 'winner');
  assert.equal(reads, 2);
});

function contentTable() {
  const rows = new Map(), writes = [];
  let version = 0;
  const key = row => `${row.partitionKey}\0${row.rowKey}`;
  const failure = statusCode => Object.assign(new Error('table'), { statusCode });
  return {
    rows, writes,
    client: {
      async createEntity(row) {
        if (rows.has(key(row))) throw failure(409);
        writes.push(structuredClone(row));
        rows.set(key(row), { ...structuredClone(row), etag: String(++version) });
      },
      async getEntity(partitionKey, rowKey) {
        const row = rows.get(key({ partitionKey, rowKey }));
        if (!row) throw failure(404);
        return structuredClone(row);
      },
      async updateEntity(row, mode, options) {
        const current = rows.get(key(row));
        if (!current) throw failure(404);
        if (options?.etag && options.etag !== current.etag) throw failure(412);
        writes.push(structuredClone(row));
        rows.set(key(row), { ...(mode === 'Merge' ? current : {}), ...structuredClone(row), etag: String(++version) });
      },
      async *listEntities() { yield* [...rows.values()].map(row => structuredClone(row)); },
    },
  };
}

test('Relay inbox blanks body fields, retains in-process delivery, and never rehydrates duplicates after restart', async () => {
  const f = contentTable(), store = new TablePeerInboxStore(f.client);
  const secret = 'INBOX-CONTENT-MUST-NOT-PERSIST';
  const record = {
    messageId: 'message', contextId: 'context', senderBotId: 'sender', targetBotId: TARGET,
    scopeId: 'scope', payloadHash: 'hash', text: secret, receivedAtMs: Date.now(),
    messageJson: JSON.stringify({ messageId: 'message', parts: [{ text: secret }] }),
    acknowledgementJson: JSON.stringify({ messageId: 'ack', contextId: 'context', role: 'ROLE_AGENT', parts: [{ text: secret }] }),
  };
  await store.accept(record);
  assert.equal((await store.listPending(TARGET))[0].text, secret);
  assert.equal((await store.accept(record)).duplicate, true);
  await assert.rejects(store.accept({ ...record, payloadHash: 'conflict' }), /different payload/);
  const restarted = new TablePeerInboxStore(f.client);
  const duplicate = await restarted.accept(record);
  assert.equal(duplicate.duplicate, true);
  assert.equal(duplicate.record.messageJson, '');
  assert.equal(duplicate.record.text, '');
  assert.equal(JSON.parse(duplicate.record.acknowledgementJson).parts, undefined);
  assert.equal((await store.get(TARGET, 'message')).text, secret, 'a duplicate cannot replace live content');
  await store.markEmitted(TARGET, 'message', Date.now());
  assert.equal((await store.get(TARGET, 'message')).text, '', 'admission releases the inbox body');
  assert.ok(!JSON.stringify(f.writes).includes(secret));
});

test('Relay Task creates, updates and display receipts persist only metadata while preserving live results and CAS', async () => {
  const f = contentTable(), store = new TablePeerTaskStore(f.client);
  const secret = 'TASK-CONTENT-MUST-NOT-PERSIST';
  const body = { messageId: 'submission', role: 'ROLE_USER', parts: [{ text: secret }] };
  const task = { id: 'task', contextId: 'context', status: { state: 'TASK_STATE_SUBMITTED', message: body },
    history: [body], artifacts: [] };
  const record = { taskId: 'task', contextId: 'context', submissionMessageId: 'submission', requestId: 'request',
    senderBotId: 'sender', targetBotId: TARGET, scopeId: 'scope', centralTaskId: 'central', payloadHash: 'hash',
    inputMessageJson: JSON.stringify(body), inputText: secret, taskJson: JSON.stringify(task),
    state: TaskState.TASK_STATE_SUBMITTED, revision: 0, receivedAtMs: Date.now(), updatedAtMs: Date.now() };
  await store.accept(record);
  assert.equal((await store.get('task', TARGET)).inputText, secret);
  const working = await store.update('task', 0, {
    state: TaskState.TASK_STATE_WORKING,
    taskJson: JSON.stringify({ ...task, status: { state: 'TASK_STATE_WORKING' } }),
  }, TARGET);
  assert.equal(working.inputText, secret);
  const completed = await store.update('task', 1, {
    state: TaskState.TASK_STATE_COMPLETED,
    taskJson: JSON.stringify({ ...task, status: { state: 'TASK_STATE_COMPLETED' },
      artifacts: [{ artifactId: 'result', name: secret, parts: [{ text: secret }] }] }),
  }, TARGET);
  assert.ok(completed.taskJson.includes(secret));
  assert.equal(await store.update('task', 1, { state: TaskState.TASK_STATE_FAILED }, TARGET), undefined);
  await store.setResultDisplay('task', 'teams-result', TARGET);
  const restarted = new TablePeerTaskStore(f.client);
  assert.equal((await restarted.accept(record)).duplicate, true);
  const lost = await restarted.get('task', TARGET);
  assert.equal(lost.inputText, '');
  assert.equal(lost.inputMessageJson, '');
  assert.equal(lost.centralTaskId, 'central');
  assert.equal(lost.resultTeamsMessageId, 'teams-result');
  assert.equal(lost.revision, 2);
  assert.equal(lost.state, TaskState.TASK_STATE_COMPLETED);
  assert.deepEqual(TaskCodec.fromJSON(JSON.parse(lost.taskJson)).artifacts, []);
  assert.ok(!JSON.stringify(f.writes).includes(secret));
  assert.ok((await store.get('task', TARGET)).taskJson.includes(secret));
});

test('Relay transient content is cleaned on deadline and capacity rejects before a persistence write', async t => {
  t.mock.timers.enable({ apis: ['Date', 'setTimeout'], now: Date.now() });
  const content = new TransientContent(128, 1);
  await content.write('first', { text: 'first' }, 100, async () => {});
  await assert.rejects(content.write('second', { text: 'second' }, 100, async () => assert.fail()), /CAPACITY/);
  t.mock.timers.tick(100);
  assert.equal(content.get('first'), undefined);
  await content.write('second', { text: 'second' }, 100, async () => {});
  assert.equal(content.get('second').text, 'second');
});

test('Relay late write responses cannot regress a newer Task result body', async () => {
  const content = new TransientContent();
  let release;
  const old = content.write('task', { text: 'old' }, 1_000,
    () => new Promise(resolve => { release = resolve; }), 1);
  await content.write('task', { text: 'new' }, 1_000, async () => {}, 2);
  release(); await old;
  assert.equal(content.get('task').text, 'new');
});

test('result polling waits for completed body publication after the metadata commit', async () => {
  const f = contentTable(), store = new TablePeerTaskStore(f.client);
  const task = { id: 'task', contextId: 'context', status: { state: 'TASK_STATE_WORKING' },
    artifacts: [], history: [] };
  const record = { taskId: 'task', contextId: 'context', submissionMessageId: 'submission',
    senderBotId: 'sender', targetBotId: TARGET, scopeId: 'scope', payloadHash: 'hash',
    inputMessageJson: '{}', inputText: 'work', taskJson: JSON.stringify(task),
    state: TaskState.TASK_STATE_WORKING, revision: 1, receivedAtMs: Date.now(), updatedAtMs: Date.now() };
  await store.accept(record);
  let release, committed;
  const response = new Promise(resolve => { release = resolve; });
  const commit = new Promise(resolve => { committed = resolve; });
  const update = f.client.updateEntity.bind(f.client);
  f.client.updateEntity = async (...args) => { await update(...args); committed(); await response; };
  const completion = store.update('task', 1, {
    state: TaskState.TASK_STATE_COMPLETED,
    taskJson: JSON.stringify({ ...task, status: { state: 'TASK_STATE_COMPLETED' },
      artifacts: [{ artifactId: 'result', parts: [{ text: 'full result' }] }] }),
  }, TARGET);
  await commit;
  let observed;
  const poll = store.get('task', TARGET).then(row => { observed = row; return row; });
  await new Promise(resolve => setImmediate(resolve));
  try {
    assert.equal(observed, undefined, 'do not expose completed metadata paired with the old working body');
    assert.equal((await store.get('unrelated', TARGET)), undefined, 'other task reads remain independent');
  } finally {
    release();
    await completion;
    await poll;
  }
  const completed = TaskCodec.fromJSON(JSON.parse(observed.taskJson));
  assert.equal(completed.status.state, TaskState.TASK_STATE_COMPLETED);
  assert.equal(completed.artifacts[0].parts[0].content.value, 'full result');
  assert.ok(!JSON.stringify(f.writes).includes('full result'));
});

test('Relay readers wait for failed-CAS cleanup and expiry does not revive an older in-flight body', async t => {
  t.mock.timers.enable({ apis: ['Date', 'setTimeout'], now: Date.now() });
  const cache = new TransientContent();
  let release;
  const stale = cache.write('task', { text: 'old input' }, 100,
    () => new Promise(resolve => { release = resolve; }), 1);
  await cache.write('task', { text: 'new result' }, 10, async () => {}, 2);
  t.mock.timers.tick(10);
  const expiredRead = cache.read('task');
  release(); await stale;
  assert.equal(await expiredRead, undefined);
  await cache.write('task', { text: 'committed' }, 100, async () => {}, 3);
  const failure = cache.write('task', { text: 'uncommitted' }, 100,
    () => new Promise((_resolve, reject) => { release = () => reject(new Error('CAS')); }), 4);
  const rejected = assert.rejects(failure, /CAS/);
  const read = cache.read('task');
  release(); await rejected;
  assert.equal((await read).text, 'committed');
  assert.equal(cache.publishing.size, 0);
});
