// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Headless tests for the conversationUpdate `from` enrichment (issue #71).
//
// Dependency-free: Node's built-in test runner against the COMPILED output in
// dist/. No Azure / AAD / live connector — a fake ConnectorClient stands in for
// getConversationMember. Run with `npm test` (which builds first) or, after a
// build, `node --test test/`.
//
// Covers:
//   - conversationUpdate resolves from.aadObjectId + name via getConversationMember
//   - a connector that returns no oid leaves the oid unset (fail-closed) but
//     still stamps a name when present
//   - no connector → no throw, `from` untouched
//   - an already-complete `from` skips the connector call entirely
//   - conversationUpdate never mints an attachment token (image logic is
//     message-only)
//   - a plain message without images/mentions returns an empty result

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { enrichInboundActivity } from '../dist/relay/enrich.js';

function fakeConnector(member) {
  const calls = [];
  return {
    calls,
    getConversationMember: async (userId, convId) => {
      calls.push({ userId, convId });
      return member;
    },
  };
}

function convUpdate(from) {
  return {
    type: 'conversationUpdate',
    conversation: { id: '19:abc@thread.v2' },
    from,
    recipient: { id: 'bot-1' },
    membersAdded: [{ id: 'bot-1' }],
  };
}

test('conversationUpdate: resolves from.aadObjectId + name via getConversationMember', async () => {
  const conn = fakeConnector({ id: '29:user', aadObjectId: 'oid-OWNER', name: 'Xiaopan Luo' });
  const act = convUpdate({ id: '29:user' });
  const res = await enrichInboundActivity(act, conn, {});
  assert.equal(act.from.aadObjectId, 'oid-OWNER', 'real AAD oid stamped onto from');
  assert.equal(act.from.name, 'Xiaopan Luo', 'display name stamped onto from');
  assert.equal(conn.calls.length, 1);
  assert.equal(conn.calls[0].userId, '29:user');
  assert.equal(conn.calls[0].convId, '19:abc@thread.v2');
  assert.equal(res.attachmentToken, undefined, 'no attachment token for conversationUpdate');
});

test('conversationUpdate: connector with no aadObjectId leaves oid unset (fail-closed)', async () => {
  const conn = fakeConnector({ id: '29:user', name: 'Some One' });
  const act = convUpdate({ id: '29:user' });
  await enrichInboundActivity(act, conn, {});
  assert.equal(act.from.aadObjectId, undefined, 'unresolved oid stays absent → twin-main fails closed');
  assert.equal(act.from.name, 'Some One', 'name still stamped when available');
});

test('conversationUpdate: no connector → no throw, from untouched', async () => {
  const act = convUpdate({ id: '29:user' });
  const res = await enrichInboundActivity(act, undefined, {});
  assert.equal(act.from.aadObjectId, undefined);
  assert.equal(act.from.name, undefined);
  assert.equal(res.attachmentToken, undefined);
});

test('conversationUpdate: an already-complete from skips the connector call', async () => {
  const conn = fakeConnector({ aadObjectId: 'SHOULD-NOT-BE-USED', name: 'nope' });
  const act = convUpdate({ id: '29:user', aadObjectId: 'oid-1', name: 'Already Known' });
  await enrichInboundActivity(act, conn, {});
  assert.equal(conn.calls.length, 0, 'no resolution needed when oid + name already present');
  assert.equal(act.from.aadObjectId, 'oid-1');
  assert.equal(act.from.name, 'Already Known');
});

test('message activity without images/mentions returns an empty result and does not throw', async () => {
  const conn = fakeConnector({});
  const act = { type: 'message', conversation: { id: '19:c@thread.v2' }, text: 'hi', from: { id: '29:u' } };
  const res = await enrichInboundActivity(act, conn, {});
  assert.equal(res.attachmentToken, undefined);
  assert.equal(conn.calls.length, 0, 'no mentions → no member lookups');
});
