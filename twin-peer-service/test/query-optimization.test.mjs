// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { Task, TaskState } from '@a2a-js/sdk';
import { AzureTablePeerStore } from '../dist/table-store.js';
import { PeerService } from '../dist/peer-service.js';
import { messageKey } from '../dist/keys.js';
import { TransientContent } from '../dist/content.js';

function taskEntity(id, nextActionAtMs, deliveryStatus = 'pending', legacy = false) {
  const task = {
    id, contextId: 'context',
    status: { state: TaskState.TASK_STATE_COMPLETED, timestamp: new Date(500).toISOString() },
    artifacts: [], history: [], metadata: undefined,
  };
  return {
    partitionKey: messageKey(id), rowKey: 'task', etag: id,
    kind: 'task', key: messageKey(id), taskId: id, contextId: 'context',
    submissionMessageId: id, requestId: id, sourceRelayOid: 'relay',
    senderBotId: 'source', targetBotId: 'target', scopeId: 'scope',
    payloadJson: JSON.stringify({ text: 'x'.repeat(20_000) }), payloadHash: id,
    taskJson: JSON.stringify(Task.toJSON(task)), deliveryStatus, attemptCount: 0, revision: 0,
    createdAt: new Date(nextActionAtMs), updatedAt: new Date(500),
    expiresAt: new Date(10_000), nextActionAt: new Date(nextActionAtMs), leaseUntil: new Date(0),
    ...(!legacy ? { taskState: task.status.state, taskStatusTimestamp: task.status.timestamp } : {}),
  };
}

function tableFixture(entities) {
  const rows = new Map(entities.map(row => [row.partitionKey, row]));
  const calls = { reads: [], queries: [], merges: [], projectedBytes: 0, hydratedBytes: 0 };
  const store = Object.create(AzureTablePeerStore.prototype);
  store.content = new TransientContent();
  store.dueReadLogAfter = {};
  store.tasks = {
    async *listEntities({ queryOptions }) {
      calls.queries.push(queryOptions);
      const due = queryOptions.filter.includes('nextActionAt le');
      for (const row of rows.values()) {
        if (due && (['terminal', 'failed'].includes(row.deliveryStatus)
          || row.nextActionAt.getTime() > 1_000 || row.leaseUntil.getTime() > 1_000)) continue;
        const projected = queryOptions.select
          ? Object.fromEntries(queryOptions.select
            .map(key => [key === 'PartitionKey' ? 'partitionKey' : key === 'RowKey' ? 'rowKey' : key,
              row[key === 'PartitionKey' ? 'partitionKey' : key === 'RowKey' ? 'rowKey' : key]])
            .filter(([, value]) => value !== undefined))
          : row;
        calls.projectedBytes += Buffer.byteLength(JSON.stringify(projected));
        yield { ...projected, etag: row.etag };
      }
    },
    async getEntity(partition, rowKey) {
      assert.equal(rowKey, 'task');
      calls.reads.push(partition);
      const row = rows.get(partition);
      if (!row) throw Object.assign(new Error('missing'), { statusCode: 404 });
      calls.hydratedBytes += Buffer.byteLength(JSON.stringify(row));
      return structuredClone(row);
    },
    async updateEntity(entity, mode, options) {
      assert.equal(mode, 'Merge');
      const row = rows.get(entity.partitionKey);
      assert.equal(row.etag, options.etag);
      calls.merges.push(entity);
      Object.assign(row, entity);
    },
  };
  return { store, calls, rows };
}

test('due Task queries exclude terminal, future and leased history and hydrate only the oldest batch', async () => {
  const history = Array.from({ length: 500 }, (_, i) => taskEntity(`done-${i}`, 1, 'terminal'));
  const f = tableFixture([...history, taskEntity('later', 900), taskEntity('oldest', 100),
    taskEntity('future', 2_000), { ...taskEntity('leased', 1), leaseUntil: new Date(2_000) }]);
  const due = await f.store.listDueTasks(1_000, 1);
  assert.deepEqual(due.map(row => row.taskId), ['oldest']);
  assert.deepEqual(f.calls.reads, [messageKey('oldest')]);
  assert.ok(f.calls.projectedBytes < 500, `metadata read was ${f.calls.projectedBytes} bytes`);
  const historicalBytes = Buffer.byteLength(JSON.stringify(history));
  assert.ok(f.calls.projectedBytes + f.calls.hydratedBytes < historicalBytes * 0.01,
    'query plus hydrated payload must transfer less than 1% of the historical full-row baseline');
  assert.match(f.calls.queries[0].filter, /deliveryStatus eq 'tracking'/);
  assert.match(f.calls.queries[0].filter, /leaseUntil le datetime/);
  assert.ok(!f.calls.queries[0].select.includes('payloadJson'));
  assert.ok(!f.calls.queries[0].select.includes('taskJson'));
});

test('candidate changes between scan and hydration are not returned for execution', async () => {
  const f = tableFixture([taskEntity('changed', 100)]);
  const read = f.store.tasks.getEntity;
  f.store.tasks.getEntity = async (...args) => ({ ...await read(...args), etag: 'new-revision' });
  assert.deepEqual(await f.store.listDueTasks(1_000, 25), []);
});

test('Task listing reads page bodies only and upgrades legacy summary fields without losing pagination', async () => {
  const entities = [taskEntity('legacy', 50, 'terminal', true),
    ...Array.from({ length: 50 }, (_, i) => taskEntity(`task-${i}`, 100 + i, 'terminal'))];
  const f = tableFixture(entities);
  const service = new PeerService(f.store, { messageTtlMs: 10_000, maxMessageChars: 30_000 });
  const first = await service.listTasks('relay', {
    contextId: 'context', status: TaskState.TASK_STATE_COMPLETED, pageSize: 2,
  });
  assert.equal(first.totalSize, 51);
  assert.deepEqual(first.tasks.map(task => task.id), ['task-49', 'task-48']);
  assert.equal(f.calls.reads.length, 3, 'one legacy body and two page bodies');
  assert.equal(f.calls.merges.length, 1);
  assert.ok(f.calls.projectedBytes < 20_000, 'history payloads must not travel in list metadata');
  f.calls.reads.length = 0;
  const second = await service.listTasks('relay', {
    contextId: 'context', status: TaskState.TASK_STATE_COMPLETED, pageSize: 2, pageToken: first.nextPageToken,
  });
  assert.deepEqual(second.tasks.map(task => task.id), ['task-47', 'task-46']);
  assert.equal(f.calls.reads.length, 2, 'upgraded legacy record needs no repeated payload read');
  await assert.rejects(service.listTasks('other-relay', {
    contextId: 'context', pageSize: 2,
  }), /caller does not own task/);
});

test('due Message queries do not transfer historical payload and reject stale candidates', async () => {
  const store = Object.create(AzureTablePeerStore.prototype);
  store.content = new TransientContent();
  store.dueReadLogAfter = {};
  const projected = [];
  let pointReads = 0;
  const { MessageDue } = await import('../dist/message-due.js');
  store.due = new MessageDue({
    listEntities({ queryOptions }) {
      projected.push(queryOptions);
      return {async *byPage() { yield [{ messageId: 'message', rowKey: 'stale' }]; }};
    },
    async deleteEntity() {},
  });
  store.messages = {
    async getEntity() {
      pointReads++;
      return { messageId: 'message', key: messageKey('message'), etag: 'after',
        acceptedAt: new Date(0), expiresAt: new Date(2_000), nextAttemptAt: new Date(100),
        leaseUntil: new Date(0), status: 'delivered' };
    },
  };
  assert.deepEqual(await store.listDueMessages(1_000, 25), []);
  assert.equal(pointReads, 1);
  assert.ok(!projected[0].select.includes('payloadJson'));
});
