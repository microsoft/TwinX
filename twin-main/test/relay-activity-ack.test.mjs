// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { setImmediate as flush } from 'node:timers/promises';
import { migrate, openDb } from '../dist/db.js';
import { ActivityReceipts } from '../dist/repo/activity-receipts.js';
import { RelayClient as Inner } from '../dist/relay/client.js';
import { RelayClient } from '../dist/relay-client.js';

const message = { id: 'message', deliveryId: 'first', receivedAt: new Date().toISOString(),
  activity: { type: 'message', conversation: { id: 'chat', tenantId: 'tenant' } } };

function fixture(t) {
  const db = openDb(':memory:');
  migrate(db);
  t.after(() => db.close());
  return db;
}

function receiver(db, onActivity, bot = 'bot') {
  const activityReceipts = new ActivityReceipts(db, bot);
  const inner = new Inner({ botAppId: bot });
  new RelayClient({ inner, activityReceipts, onActivity, log: () => {} });
  return { storeId: activityReceipts.storeId, inner,
    receive: a => new Promise(resolve => inner.emit('activity', a, resolve)) };
}

test('concurrent redelivery waits for admission; lost ACK after admission survives receiver recreation', async t => {
  const db = fixture(t);
  const gate = Promise.withResolvers();
  let calls = 0;
  const handle = () => { calls++; return gate.promise; };
  const first = receiver(db, handle);
  const replies = [];
  const attempts = [first.receive(message), first.receive(message)].map(p => p.then(r => replies.push(r)));
  await flush();
  assert.equal(calls, 1);
  assert.deepEqual(replies, []);
  gate.resolve();
  await Promise.all(attempts);
  assert.deepEqual(replies, [{ ok: true }, { ok: true }]);
  const next = receiver(db, handle);
  assert.equal(next.storeId, first.storeId);
  assert.deepEqual(await next.receive({ ...message, deliveryId: 'another' }), { ok: true });
  assert.equal(calls, 1);
  for (const conversation of [{ id: 'other', tenantId: 'tenant' }, { id: 'chat', tenantId: 'another' }]) {
    await next.receive({ ...message, activity: { ...message.activity, conversation } });
  }
  await receiver(db, handle, 'other-bot').receive(message);
  assert.equal(calls, 4);
});

test('rejection permits retry; legacy sends and distinct reaction changes are not swallowed', async t => {
  const db = fixture(t);
  let calls = 0;
  const { receive, inner } = receiver(db, () => { if (++calls === 1) throw new Error('admission failed'); });
  assert.deepEqual(await receive(message), { ok: false });
  assert.deepEqual(await receive(message), { ok: true });
  const reaction = { ...message, activity: { ...message.activity, type: 'messageReaction' } };
  await receive(reaction);
  await receive(reaction);
  await receive({ ...reaction, deliveryId: 'removed' });
  assert.equal(calls, 4);
  inner.emit('activity', { ...message, deliveryId: undefined });
  assert.equal(calls, 5);
});

test('a failed receipt write withholds ACK and retries the write, not the handler', async t => {
  const db = fixture(t);
  let calls = 0;
  const { receive } = receiver(db, () => { calls++; });
  db.exec(`CREATE TRIGGER fail_receipt BEFORE INSERT ON seen_activities
    BEGIN SELECT RAISE(ABORT, 'receipt unavailable'); END`);
  assert.deepEqual(await receive(message), { ok: false });
  db.exec('DROP TRIGGER fail_receipt');
  assert.deepEqual(await receive(message), { ok: true });
  assert.equal(calls, 1);
});
