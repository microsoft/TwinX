// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { MessageDue } from '../dist/message-due.js';
import { AzureTablePeerStore } from '../dist/table-store.js';

function fixture() {
  const rows = new Map(), messages = new Map();
  const counts = { scans: 0, points: 0, writes: 0, rangeReads: 0 };
  const error = statusCode => Object.assign(new Error('table'), {statusCode});
  const table = {
    async createTable() {},
    async upsertEntity(row) { counts.writes++; rows.set(row.rowKey, row); },
    async deleteEntity(_pk, key) { counts.writes++; if (!rows.delete(key)) throw error(404); },
    async getEntity(_pk, key) { if (!rows.has(key)) throw error(404); return rows.get(key); },
    listEntities({queryOptions: {filter}}) {
      assert.match(filter, /^PartitionKey eq 'active' and RowKey lt '/);
      counts.rangeReads++;
      const cutoff = filter.split("'")[3];
      const after = filter.split("'")[5] ?? '';
      return {async *byPage({maxPageSize}) {
        yield [...rows.values()].filter(r => r.partitionKey === 'active' && r.rowKey < cutoff && r.rowKey > after)
          .sort((a,b) => a.rowKey.localeCompare(b.rowKey)).slice(0,maxPageSize);
      }};
    },
  };
  const due = new MessageDue(table);
  const store = Object.create(AzureTablePeerStore.prototype);
  Object.assign(store, { due, dueReadLogAfter: {},
    getMessage: async id => { counts.points++; return messages.get(id); },
    messages: {listEntities() { counts.scans++; throw Error('history scan on hot path'); }},
  });
  return { due, rows, messages, store, counts, table };
}
const msg = (i, time = 10) => ({key: `hash-${i}`, messageId: `message-${i}`, status:'pending',
  attemptCount:0, nextAttemptAtMs:time, leaseUntilMs:0, etag:'v1'});

test('undeletable stale pointers do not block valid neighbors or the following page', async () => {
  const f=fixture(), first=msg(1), stale=msg(2), later=msg(3);
  for (const m of [first,stale,later]) {
    f.messages.set(m.messageId,m);
    await f.due.sync(m);
  }
  f.messages.set(stale.messageId,{...stale,status:'delivered'});
  f.table.deleteEntity=async () => { throw Object.assign(new Error('denied'),{statusCode:403}); };
  assert.deepEqual(await f.store.listDueMessages(10,2),[first]);
  assert.deepEqual(await f.store.listDueMessages(10,2),[later]);
  assert.deepEqual(await f.store.listDueMessages(10,2),[first]);
});

test('indexed tick costs one pointer query plus at most one point read per candidate, independent of history', async () => {
  for (const history of [10_000,100_000]) {
    const f = fixture();
    for (let i=0;i<history;i++) {
      const m = {...msg(i), status:'delivered'};
      f.messages.set(m.messageId,m);
    }
    for (let i=0;i<30;i++) {
      const m=msg(history+i,100+i); f.messages.set(m.messageId,m); await f.due.sync(m);
    }
    assert.deepEqual(await f.store.listDueMessages(99,25),[]);
    assert.equal(f.counts.points,0);
    assert.equal((await f.store.listDueMessages(102,25)).length,3);
    assert.equal(f.counts.points,3);
    assert.equal((await f.store.listDueMessages(200,25)).length,25);
    assert.equal(f.counts.points,28); assert.equal(f.counts.scans,0);
    assert.equal(f.counts.rangeReads,3);
  }
});

test('one successful attempt takes four pointer writes and leaves no active row', async () => {
  const f=fixture(), m=msg(1), lease={...m,status:'delivering',attemptCount:1,leaseUntilMs:40};
  await f.due.sync(m);
  await f.due.sync(lease,m);
  await f.due.sync({...lease,status:'delivered'},lease);
  assert.equal(f.counts.writes,4);
  assert.equal(f.rows.size,0);
});

test('stale pointers after interrupted claim/retry/finish are repaired without starting early or redelivering', async () => {
  const f=fixture(), pending=msg(1);
  await f.due.sync(pending);
  const claimed={...pending,status:'delivering',attemptCount:1,leaseUntilMs:40};
  f.messages.set(claimed.messageId,claimed); // claim committed, pointer move did not
  assert.deepEqual(await f.store.listDueMessages(10,25),[]);
  assert.equal(f.rows.size,1);
  assert.deepEqual(await f.store.listDueMessages(39,25),[]);
  assert.deepEqual(await f.store.listDueMessages(40,25),[claimed]);
  const retry={...claimed,status:'pending',nextAttemptAtMs:70};
  f.messages.set(retry.messageId,retry); await f.due.sync(retry,claimed);
  assert.deepEqual(await f.store.listDueMessages(69,25),[]);
  assert.deepEqual(await f.store.listDueMessages(70,25),[retry]);
  f.messages.set(retry.messageId,{...retry,status:'delivered'});
  assert.deepEqual(await f.store.listDueMessages(71,25),[]); assert.equal(f.rows.size,0);
});

test('startup retries interrupted backfill and skips it after a complete sweep', async () => {
  const f=fixture(), m=msg(1); f.messages.set(m.messageId,m);
  let scans=0;
  const source={listEntities({queryOptions:{select}}) {
    scans++;
    assert.ok(!select.includes('payloadJson'));
    return { async *byPage({maxPageSize}) {
      assert.equal(maxPageSize,100);
      yield [];
      yield [{...m,nextAttemptAt:new Date(10),leaseUntil:new Date(0)}];
      if (scans===1) throw Error('interrupted');
    }};
  }};
  await assert.rejects(f.due.initialize(source),/interrupted/);
  assert.equal(f.rows.size,1);
  await f.due.initialize(source);
  await f.due.initialize(source);
  assert.equal(scans,2);
  assert.equal(f.rows.size,2); // one active pointer and the completion marker
  assert.deepEqual(await f.store.listDueMessages(10,25),[m]);
});
