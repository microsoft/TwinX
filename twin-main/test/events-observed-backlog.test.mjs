// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { openDb, migrate } from '../dist/db.js';
import { EventsRepo } from '../dist/repo/events.js';
import { renderThreadBacklog } from '../dist/agent/orchestrator.js';

const thread = '19:example@thread.tacv2;messageid=1';

function fixture(t) {
  const db = openDb(':memory:');
  t.after(() => db.close());
  migrate(db);
  const events = new EventsRepo(db);
  let ts = Date.UTC(2026, 0, 1, 9);
  const append = (text, overrides = {}) => events.append({
    conversationId: thread, ts: ts += 60_000, source: 'user', actorKind: 'user',
    actorName: 'Alex', kind: 'message', text, fedToModel: 0, raw: {}, ...overrides,
  });
  return { events, append };
}

test('catch-up filters before counting and limiting, and only marks selected messages delivered', t => {
  const { events, append } = fixture(t);
  const older = append('Older message');
  const image = append('[image: diagram.png]');
  const fallback = append('[image]');
  const action = append('(submitted a card action)');
  const reply = append('Real\n  reply');
  const untouched = [
    ...['messageCheck', 'authorizationRecord', 'authorizationConfiguration', 'authorizationSession',
      'nativeScheduleOrigin', 'sessionResumed', 'peerReceipt', 'diagnosticSource', 'peerDeliveryFailed']
      .map(kind => append('Audit text', { source: 'system', actorKind: 'system', kind })),
    append('Twin: running', { source: 'bot', actorKind: 'bot', kind: 'botPosted' }),
    append(undefined), append(''), append(' \r\n\t '), append('\u00a0\u3000'),
    append('Canceled', { deliveryStatus: 'canceled' }),
    append('Other thread', { conversationId: '19:example@thread.tacv2;messageid=2' }),
  ];
  append('Already seen', { fedToModel: 1 });
  const { rows, total } = events.listUndelivered(thread, 4);
  assert.equal(total, 5);
  assert.deepEqual(rows.map(row => row.id), [image.id, fallback.id, action.id, reply.id]);
  const rendered = renderThreadBacklog(rows, total);
  assert.match(rendered, /showing the latest 4; 1 older omitted/);
  assert.match(rendered, /\[09:05\] Alex: Real reply\n<<\/THREAD-CATCHUP>>$/);
  const late = append('Arrived after snapshot');
  assert.equal(events.markDelivered(rows.map(row => row.id)), 4);
  for (const row of untouched) assert.equal(events.get(row.id).fedToModel, 0);
  assert.deepEqual(events.listUndelivered(thread).rows.map(row => row.id), [older.id, late.id]);
});

test('catch-up rendering rejects non-message and empty rows even when passed directly', t => {
  const { append } = fixture(t);
  const noise = [append('Progress', { kind: 'botPosted' }), append(undefined), append('\t \n')];
  assert.equal(renderThreadBacklog(noise, noise.length), '');
  const rows = [...noise, append('[image: diagram.png]')];
  assert.equal(renderThreadBacklog(rows, rows.length), [
    '<<THREAD-CATCHUP>>',
    'Messages posted in this thread since you were last addressed, oldest first:',
    '[09:04] Alex: [image: diagram.png]',
    '<</THREAD-CATCHUP>>',
  ].join('\n'));
});
