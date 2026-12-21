// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import Database from 'better-sqlite3';
import { migrate } from '../dist/db.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { InactiveConversations } from '../dist/inactive-conversations.js';

const DAY = 86_400_000;
const NOW = Date.UTC(2026, 4, 1);
const OLD = NOW - 35 * DAY;

function fixture(t) {
  const db = new Database(':memory:');
  migrate(db);
  t.after(() => db.close());
  const conversations = new ConversationsRepo(db);
  const service = new InactiveConversations({
    conversations,
    busyConversationIds: () => [],
  });
  const age = (id, ts) => {
    db.prepare('UPDATE conversations SET first_seen_at = ?, last_event_at = ? WHERE id = ?').run(ts, ts, id);
  };
  const seed = (id, kind, ts) => {
    conversations.upsertOnActivity({ id, kind, serviceUrl: 'https://smba.example/' });
    age(id, ts);
  };
  return { db, conversations, service, seed, age };
}

test('owner 1:1 personal scope (including twin.personal.* and threads) is exempt from inactivity auto-disable while non-owner 1:1, groups, channels and manual disable keep working', t => {
  const { conversations, service, seed, age } = fixture(t);
  const TENANT_ID = '00000000-0000-0000-0000-000000000001';
  const BOT_ID = '00000000-0000-0000-0000-000000000002';
  const OWNER_ID = '00000000-0000-0000-0000-000000000003';
  const OTHER_USER_ID = '00000000-0000-0000-0000-000000000004';
  conversations.setOwnerOid(OWNER_ID);

  // 1. Owner 1:1 with personalIdentity (twin.personal.* scope + native personal child thread)
  conversations.upsertOnActivity({
    id: 'a:owner-session-1', kind: 'personal', serviceUrl: 'https://smba.example/',
    tenantId: TENANT_ID,
    personalIdentity: { tenantId: TENANT_ID, botAppId: BOT_ID, userId: OWNER_ID },
  });
  const ownerScope = conversations.configScopeId('a:owner-session-1');
  conversations.recordChatAddress('a:owner-session-1', '19:owner_bot@unq.gbl.spaces');
  const ownerThread = conversations.createChatThread('a:owner-session-1', '19:owner_bot@unq.gbl.spaces', '100', 'Owner thread');
  age('a:owner-session-1', OLD);
  age(ownerScope, OLD);
  age(ownerThread.id, OLD);

  // 2. Legacy unscoped Owner 1:1 identified via added_by_oid
  seed('a:owner-legacy', 'personal', OLD);
  conversations.markBotAdded('a:owner-legacy', { addedByOid: OWNER_ID, addedByName: 'Owner', isOwner: true });
  age('a:owner-legacy', OLD);

  // 3. Non-owner 1:1 with personalIdentity (MUST still be auto-disabled)
  conversations.upsertOnActivity({
    id: 'a:other-user-1', kind: 'personal', serviceUrl: 'https://smba.example/',
    tenantId: TENANT_ID,
    personalIdentity: { tenantId: TENANT_ID, botAppId: BOT_ID, userId: OTHER_USER_ID },
  });
  const otherScope = conversations.configScopeId('a:other-user-1');
  age('a:other-user-1', OLD);
  age(otherScope, OLD);

  // 4. Unidentified personal chat, group chat, and channel (ALL MUST still be auto-disabled)
  seed('a:unknown-personal', 'personal', OLD);
  seed('19:old-group@thread.v2', 'groupChat', OLD);
  const oldChannel = '19:old-channel@thread.tacv2';
  seed(`${oldChannel};messageid=1`, 'channel', OLD);
  age(oldChannel, OLD);

  const disabledIds = service.sweep(NOW).map(r => r.id).sort();
  assert.deepEqual(disabledIds, [
    oldChannel,
    '19:old-group@thread.v2',
    'a:unknown-personal',
    otherScope,
  ].sort());

  // Owner 1:1 scopes & threads remain enabled
  assert.equal(conversations.getEffective('a:owner-session-1').enabled, 1);
  assert.equal(conversations.getEffective(ownerThread.id).enabled, 1);
  assert.equal(conversations.get(ownerScope).enabled, 1);
  assert.equal(conversations.getEffective('a:owner-legacy').enabled, 1);

  // Non-owner 1:1, group, and channel are disabled
  assert.equal(conversations.getEffective('a:other-user-1').enabled, 0);
  assert.equal(conversations.getEffective('a:unknown-personal').enabled, 0);
  assert.equal(conversations.getEffective('19:old-group@thread.v2').enabled, 0);
  assert.equal(conversations.getEffective(`${oldChannel};messageid=1`).enabled, 0);

  // Manual disable of Owner 1:1 still works
  conversations.setEnabled(ownerScope, false);
  assert.equal(conversations.getEffective('a:owner-session-1').enabled, 0);
  assert.equal(conversations.getEffective(ownerThread.id).enabled, 0);
});
