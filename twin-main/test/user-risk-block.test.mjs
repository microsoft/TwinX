// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { openDb, migrate, SCHEMA_VERSION } from '../dist/db.js';
import { GlobalUsersRepo } from '../dist/repo/global-users.js';
import {
  BLOCK_FORBID_MESSAGE,
  ACCESS_PENDING_MESSAGE,
  ACCESS_UNRESOLVED_MESSAGE,
  buildUserRiskTool,
  evaluateUserRiskAccess,
} from '../dist/agent/user-risk.js';
import {
  DEFAULT_RISK_PROTECTION,
  readLocalOverrides,
  resolveRiskProtectionConfig,
} from '../dist/config.js';
import { composeMainPrompt } from '../dist/agent-files/index.js';

const OWNER_ID = '00000000-0000-0000-8000-000000000001';
const USER_ID = '11111111-2222-3333-8444-555555555555';
const SAME_ID = '22222222-3333-4444-8555-666666666666';
const HIGH_ID = '33333333-4444-5555-8666-777777777777';
const MEDIUM_ID = '44444444-5555-6666-8777-888888888888';
const SHARED_ID = '55555555-6666-7777-8888-999999999999';
const BLOCKED_ID = '66666666-7777-8888-8999-aaaaaaaaaaaa';
const NEW_ID = '77777777-8888-9999-8aaa-bbbbbbbbbbbb';
const BOT_A = 'aaaaaaaa-1111-4111-8111-111111111111';
const BOT_B = 'bbbbbbbb-2222-4222-8222-222222222222';

test('allowlist first contact stores identity and pending request before owner approval', () => {
  const state = freshRepo();
  try {
    assert.equal(state.users.getAccessMode(), 'allowlist', 'TwinX defaults to allowlist admission');
    state.users.setAccessMode('allowlist');
    const input = {
      config: DEFAULT_RISK_PROTECTION, users: state.users, ownerAadId: OWNER_ID,
      source: 'teams', addressed: true, actor: { aadId: USER_ID, name: 'New User' },
    };
    assert.deepEqual(evaluateUserRiskAccess(input), {
      blocked: true, reason: 'allowlist', notify: true, reply: ACCESS_PENDING_MESSAGE,
    });
    const row = state.users.get(USER_ID);
    assert.equal(row.displayName, 'New User');
    assert.ok(row.accessRequestedAt);
    assert.equal(row.riskCount, 0, 'asking for access is not a risky request');
    assert.equal(row.allowedAt, null);
    evaluateUserRiskAccess(input);
    assert.equal(state.users.get(USER_ID).accessRequestedAt, row.accessRequestedAt);
    state.users.setAllowed({ userId: USER_ID, allowed: true });
    assert.deepEqual(evaluateUserRiskAccess(input), { blocked: false });
    state.users.setAllowed({ userId: USER_ID, allowed: false });
    assert.equal(evaluateUserRiskAccess(input).reason, 'allowlist');
    assert.equal(new GlobalUsersRepo(state.db).getAccessMode(), 'allowlist');
  } finally { state.cleanup(); }
});

test('allowlist is independent of detection, human-owner access and synthetic task sources', () => {
  const state = freshRepo();
  try {
    state.users.setAccessMode('allowlist');
    const input = {
      config: { ...DEFAULT_RISK_PROTECTION, enabled: false },
      users: state.users, ownerAadId: OWNER_ID, source: 'teams', addressed: true,
      actor: { aadId: USER_ID },
    };
    assert.equal(evaluateUserRiskAccess(input).blocked, true);
    state.users.setBlocked({ userId: OWNER_ID, blocked: true });
    assert.deepEqual(evaluateUserRiskAccess({ ...input, actor: { aadId: OWNER_ID.toUpperCase() } }), { blocked: false });
    for (const source of ['schedule', 'test-chat', 'twin-subagent', 'subagent']) {
      assert.deepEqual(evaluateUserRiskAccess({ ...input, source }), { blocked: false });
    }
    assert.equal(evaluateUserRiskAccess({ ...input, source: 'web-ui' }).blocked, true);
    assert.equal(evaluateUserRiskAccess({ ...input, actor: {} }).reply, ACCESS_UNRESOLVED_MESSAGE);
    assert.equal(evaluateUserRiskAccess({ ...input, actor: { aadId: '29:untrusted' } }).reply, ACCESS_UNRESOLVED_MESSAGE);
  } finally { state.cleanup(); }
});

test('an approved identity can still be blocked by the existing risk threshold', async () => {
  const state = freshRepo();
  try {
    state.users.setAccessMode('allowlist');
    state.users.setAllowed({ userId: USER_ID, allowed: true });
    const actor = { aadId: USER_ID, source: 'teams', turnId: 'risk-0' };
    const tool = buildUserRiskTool({
      config: DEFAULT_RISK_PROTECTION, users: state.users, ownerAadId: OWNER_ID,
      getCurrentActor: () => actor,
    })[0];
    for (let i = 0; i < 3; i++) {
      actor.turnId = `risk-${i}`;
      assert.equal((await tool.handler({ severity: 'high', reason: 'fixture risk' })).resultType, 'success');
    }
    const input = { config: DEFAULT_RISK_PROTECTION, users: state.users, ownerAadId: OWNER_ID,
      actor, source: 'teams', addressed: true };
    assert.equal(evaluateUserRiskAccess(input).blocked, true);
    state.users.setAllowed({ userId: USER_ID, allowed: true });
    assert.deepEqual(evaluateUserRiskAccess(input), { blocked: false }, 'allow changes this mode only');
    assert.ok(state.users.get(USER_ID).blockedAt, 'block list state remains blocked');
    state.users.resetRisk(USER_ID);
    assert.ok(state.users.get(USER_ID).blockedAt, 'reset must never remove a block');
    state.users.setBlocked({ userId: USER_ID, blocked: false });
    assert.deepEqual(evaluateUserRiskAccess(input), { blocked: false });
    state.users.setAllowed({ userId: USER_ID, allowed: false });
    assert.equal(evaluateUserRiskAccess(input).reason, 'allowlist');
  } finally { state.cleanup(); }
});

test('allowlist approval is per identity, never inherited from a bot owner or moved during attribution', () => {
  const state = freshRepo();
  try {
    state.users.setAccessMode('allowlist');
    state.users.setAllowed({ userId: USER_ID, allowed: true });
    const input = {
      config: DEFAULT_RISK_PROTECTION, users: state.users, ownerAadId: OWNER_ID,
      source: 'bot', addressed: true, actor: { botId: BOT_A, botOwnerOid: USER_ID },
    };
    assert.equal(evaluateUserRiskAccess(input).reason, 'allowlist');
    state.users.setAllowed({ userId: `bot:${BOT_A}`, allowed: true });
    assert.deepEqual(evaluateUserRiskAccess(input), { blocked: false });
    assert.equal(evaluateUserRiskAccess({ ...input, actor: { ...input.actor, botId: BOT_B } }).blocked, true);
    state.users.setBlocked({ userId: USER_ID, blocked: true });
    assert.equal(evaluateUserRiskAccess(input).blocked, false, 'manual person block does not affect a bot');
    state.users.setAllowed({ userId: `bot:${NEW_ID}`, allowed: true });
    state.users.recordBotSeen(NEW_ID, 'Previously ownerless', SAME_ID);
    assert.ok(state.users.get(`bot:${NEW_ID}`).allowedAt);
    assert.equal(state.users.get(SAME_ID).allowedAt, null);
    assert.equal(evaluateUserRiskAccess({ ...input, actor: { botId: BOT_B, botOwnerOid: OWNER_ID } }).blocked, true,
      'receiving owner association does not automatically approve a bot');
  } finally { state.cleanup(); }
});

test('non-addressed unapproved senders stay silent and do not request approval', () => {
  const state = freshRepo();
  try {
    state.users.setAccessMode('allowlist');
    const input = {
      config: DEFAULT_RISK_PROTECTION, users: state.users, ownerAadId: OWNER_ID,
      source: 'teams', addressed: false, actor: { aadId: USER_ID },
    };
    const result = evaluateUserRiskAccess(input);
    assert.equal(result.blocked, true);
    assert.equal(result.notify, false);
    assert.equal(state.users.get(USER_ID).accessRequestedAt, null);
    state.users.setAllowed({ userId: USER_ID, allowed: true });
    state.users.setAllowed({ userId: USER_ID, allowed: false });
    assert.equal(evaluateUserRiskAccess(input).notify, false);
    assert.equal(evaluateUserRiskAccess(input).blocked, true);
  } finally { state.cleanup(); }
});

test('allowlist migration preserves existing blocks and never auto-approves old users', () => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-user-access-migration-'));
  const path = join(dir, 'twin.db');
  let db = openDb(path);
  try {
    migrate(db, 63);
    db.prepare(`INSERT INTO global_users
      (user_id, display_name, risk_count, blacklisted_at, blacklist_reason, created_at, updated_at, last_seen_at)
      VALUES (?, 'Existing', 30, 100, 'Existing block', 100, 100, 100)`).run(USER_ID);
    migrate(db);
    const users = new GlobalUsersRepo(db);
    assert.equal(users.getAccessMode(), 'allowlist');
    assert.equal(users.get(USER_ID).blockedAt, 100);
    assert.equal(users.get(USER_ID).allowedAt, null);
    users.setAccessMode('allowlist');
    users.setAllowed({ userId: USER_ID, allowed: true });
    db.close();
    db = openDb(path);
    migrate(db);
    const reopened = new GlobalUsersRepo(db);
    assert.equal(reopened.getAccessMode(), 'allowlist');
    assert.ok(reopened.get(USER_ID).allowedAt);
    assert.equal(reopened.get(USER_ID).riskCount, 30);
    assert.equal(reopened.get(USER_ID).blockReason, 'Existing block');
  } finally { db.close(); rmSync(dir, { recursive: true, force: true }); }
});

test('verified bots and their human share one score only on the receiving Twin', async () => {
  const first = freshRepo();
  const second = freshRepo();
  try {
    first.users.setAccessMode('open');
    second.users.setAccessMode('open');
    first.users.recordSeen(USER_ID, 'Human');
    let actor = { source: 'bot', botId: BOT_A, botOwnerOid: USER_ID, name: 'Alpha', turnId: 'a' };
    const tool = buildUserRiskTool({
      config: DEFAULT_RISK_PROTECTION, users: first.users, ownerAadId: OWNER_ID,
      getCurrentActor: () => actor,
    })[0];
    const access = (users, current) => evaluateUserRiskAccess({
      config: DEFAULT_RISK_PROTECTION, users, ownerAadId: OWNER_ID,
      actor: current, source: current.source, addressed: true,
    });
    await tool.handler({ severity: 'high', reason: 'first request' });
    actor = { ...actor, botId: BOT_B, name: 'Beta', turnId: 'b' };
    await tool.handler({ severity: 'high', reason: 'second request' });
    actor = { source: 'teams', aadId: USER_ID, name: 'Human', turnId: 'human' };
    await tool.handler({ severity: 'high', reason: 'human request' });
    for (const id of [USER_ID, `bot:${BOT_A}`, `bot:${BOT_B}`]) {
      assert.equal(first.users.get(id).riskCount, 30);
      assert.ok(first.users.get(id).blockedAt);
    }
    assert.equal(first.users.get(USER_ID).displayName, 'Human', 'bot names must not rename the owner');
    assert.equal(access(first.users, actor).blocked, true);
    const botActor = { source: 'bot', botId: BOT_A, botOwnerOid: USER_ID };
    assert.equal(access(first.users, botActor).blocked, true);
    assert.equal(access(first.users, { ...botActor, botId: NEW_ID }).blocked, true, 'new bots inherit the local block');
    assert.equal(access(second.users, botActor).blocked, false, 'another receiving Twin is unaffected');
    assert.equal(second.users.get(USER_ID).riskCount, 0);
  } finally { first.cleanup(); second.cleanup(); }
});

test('ownerless bots are isolated and later attribution moves scores and deduplication exactly once', async () => {
  const state = freshRepo();
  try {
    const actor = { source: 'bot', botId: BOT_A, name: 'Alpha', turnId: 'one-request' };
    const tool = buildUserRiskTool({
      config: DEFAULT_RISK_PROTECTION, users: state.users, ownerAadId: OWNER_ID,
      getCurrentActor: () => actor,
    })[0];
    await tool.handler({ severity: 'medium', reason: 'initial' });
    assert.equal(state.users.get(`bot:${BOT_A}`).riskCount, 5);
    assert.equal(state.users.get(BOT_A), null, 'bot and human GUID namespaces are separate');
    state.users.recordBotSeen(BOT_B, 'Beta');
    assert.equal(state.users.get(`bot:${BOT_B}`).riskCount, 0);
    actor.botOwnerOid = USER_ID.toUpperCase();
    const duplicate = resultJson(await tool.handler({ severity: 'medium', reason: 'retry after association' }));
    assert.equal(duplicate.recorded, false);
    assert.equal(state.users.get(USER_ID).riskCount, 5);
    await tool.handler({ severity: 'high', reason: 'upgrade same request' });
    assert.equal(state.users.get(USER_ID).riskCount, 10);
    assert.equal(state.users.get(`bot:${BOT_A}`).riskCount, 10);
    state.users.recordBotSeen(BOT_A, 'Alpha');
    assert.equal(state.users.get(`bot:${BOT_A}`).ownerUserId, USER_ID, 'legacy metadata cannot erase a verified owner');
    assert.equal(state.db.prepare('SELECT COUNT(*) n FROM global_user_risk_turns').get().n, 1);
    state.users.setBlocked({ userId: `bot:${BOT_A}`, blocked: true });
    assert.equal(state.users.get(USER_ID).blockedAt, null, 'manual bot block is independent');
    state.users.resetRisk(`bot:${BOT_A}`);
    assert.equal(state.users.get(USER_ID).riskCount, 0);
    assert.ok(state.users.get(`bot:${BOT_A}`).blockedAt, 'reset does not implicitly unblock');
    state.users.setBlocked({ userId: `bot:${BOT_A}`, blocked: false });
    assert.equal(state.users.get(USER_ID).blockedAt, null);
  } finally { state.cleanup(); }
});

test('late owner association preserves fallback blocks and does not transfer a former owner score', () => {
  const state = freshRepo();
  try {
    state.users.recordBotSeen(BOT_A, 'Alpha');
    state.users.setBlocked({ userId: `bot:${BOT_A}`, blocked: true });
    state.users.recordBotSeen(BOT_A, 'Alpha', USER_ID);
    assert.equal(state.users.get(USER_ID).blockedAt, null, 'linking a manually blocked bot does not block its owner');
    assert.ok(state.users.get(`bot:${BOT_A}`).blockedAt);
    state.users.recordRisk({ userId: USER_ID, turnId: 'owner-request', severity: 'high', reason: 'test' });
    state.users.recordBotSeen(BOT_A, 'Alpha', NEW_ID);
    assert.equal(state.users.get(NEW_ID).riskCount, 0);
    assert.equal(state.users.get(NEW_ID).blockedAt, null);
    assert.equal(state.users.get(USER_ID).riskCount, 10);
    assert.throws(() => state.users.recordBotSeen(BOT_B, 'Beta', 'not-an-owner'), /stable AAD/);
    assert.equal(state.users.get(`bot:${BOT_B}`), null);
  } finally { state.cleanup(); }
});

function freshRepo() {
  const dir = mkdtempSync(join(tmpdir(), 'twin-user-risk-'));
  const db = openDb(join(dir, 'twin.db'));
  migrate(db);
  return {
    dir,
    db,
    users: new GlobalUsersRepo(db),
    cleanup() {
      db.close();
      rmSync(dir, { recursive: true, force: true });
    },
  };
}

test('custom shared threshold blocks both modes, not unrelated unknown bots; reset preserves states', () => {
  const f = freshRepo();
  let threshold = 15;
  const users = new GlobalUsersRepo(f.db, () => threshold);
  try {
    users.recordBotSeen(BOT_A, 'Alpha', USER_ID);
    users.recordBotSeen(BOT_B, 'Beta', USER_ID);
    users.recordBotSeen(NEW_ID, 'Unknown');
    users.setAllowed({ userId: USER_ID, allowed: true, applyOwnedBots: true });
    users.recordRisk({ userId: `bot:${BOT_A}`, turnId: 'one', severity: 'high', reason: 'test' });
    assert.equal(users.get(USER_ID).riskCount, 10);
    users.recordRisk({ userId: USER_ID, turnId: 'two', severity: 'medium', reason: 'test' });
    for (const id of [USER_ID, `bot:${BOT_A}`, `bot:${BOT_B}`]) {
      const row = users.get(id);
      assert.equal(row.riskCount, 15);
      assert.equal(row.blockListState, 'blocked');
      assert.equal(row.allowListState, 'blocked');
    }
    assert.equal(users.get(`bot:${NEW_ID}`).riskCount, 0);
    assert.equal(users.get(`bot:${NEW_ID}`).blockListState, 'allowed');
    users.resetRisk(`bot:${BOT_B}`);
    assert.equal(users.get(USER_ID).riskCount, 0);
    assert.equal(users.get(`bot:${BOT_A}`).blockListState, 'blocked');
    threshold = 50;
    for (let i = 0; i < 4; i++) {
      users.recordRisk({ userId: USER_ID, turnId: `higher-${i}`, severity: 'high', reason: 'test' });
    }
    assert.equal(users.get(USER_ID).riskCount, 40, 'threshold can exceed the old cap of 30');
    threshold = 7;
    assert.equal(users.get(USER_ID).riskCount, 40, 'editing threshold does not erase score');
    users.recordRisk({ userId: USER_ID, turnId: 'lower', severity: 'medium', reason: 'test' });
    assert.equal(users.get(USER_ID).riskCount, 40, 'lower threshold never reduces historical score');
  } finally { f.cleanup(); }
});

test('migration 65 preserves previously inherited effective blocks without merging future mode choices', () => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-modes-migration-'));
  const db = openDb(join(dir, 'twin.db'));
  try {
    migrate(db, 64);
    db.prepare(`INSERT INTO global_users
      (user_id, bot_id, owner_user_id, allowed_at, blocked_at, created_at, updated_at, last_seen_at)
      VALUES (?, NULL, NULL, 1, 100, 1, 100, 1), (?, ?, ?, 1, NULL, 1, 1, 1)`)
      .run(USER_ID, `bot:${BOT_A}`, BOT_A, USER_ID);
    migrate(db);
    const users = new GlobalUsersRepo(db);
    for (const id of [USER_ID, `bot:${BOT_A}`]) {
      assert.equal(users.get(id).blockedAt, 100);
      assert.equal(users.get(id).allowedAt, null);
    }
    users.setBlocked({ userId: `bot:${BOT_A}`, blocked: false });
    migrate(db);
    assert.equal(users.get(`bot:${BOT_A}`).blockedAt, null, 'migration is not reapplied');
    assert.equal(users.get(USER_ID).blockedAt, 100);
  } finally { db.close(); rmSync(dir, { recursive: true, force: true }); }
});

function resultJson(result) {
  return JSON.parse(result.textResultForLlm);
}

test('risk protection validates and persists configurable score thresholds', async () => {
  assert.deepEqual(resolveRiskProtectionConfig(undefined), DEFAULT_RISK_PROTECTION);
  assert.deepEqual(resolveRiskProtectionConfig({ enabled: false, threshold: 7 }), {
    enabled: false,
    threshold: 7,
  });
  assert.equal(resolveRiskProtectionConfig({ threshold: 999 }).threshold, 999);
  for (const threshold of [0, -1, 1001, 1.5, NaN]) {
    assert.throws(() => resolveRiskProtectionConfig({ threshold }), /integer between/);
  }

  const dir = mkdtempSync(join(tmpdir(), 'twin-risk-config-'));
  try {
    const { writeFileSync } = await import('node:fs');
    writeFileSync(
      join(dir, 'local-overrides.json'),
      JSON.stringify({ riskProtection: { enabled: false, threshold: 5 } }),
    );
    const overrides = await readLocalOverrides({
      dataDir: dir,
      configPath: join(dir, 'config.json'),
      overridesPath: join(dir, 'local-overrides.json'),
      tokenCachePath: join(dir, 'token-cache.json'),
      dbPath: join(dir, 'twin.db'),
      logsDir: join(dir, 'logs'),
      customMainPromptPath: join(dir, 'custom-main-prompt.md'),
    });
    assert.deepEqual(overrides.riskProtection, { enabled: false, threshold: 5 });
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('medium adds 5, high adds 10, and mixed turns accumulate globally', async () => {
  const state = freshRepo();
  try {
    assert.ok(SCHEMA_VERSION >= 37);
    const actor = { aadId: USER_ID, name: 'Risky User', turnId: 'turn-1' };
    const tool = buildUserRiskTool({
      config: DEFAULT_RISK_PROTECTION,
      users: state.users,
      ownerAadId: OWNER_ID,
      getCurrentActor: () => actor,
    })[0];

    const first = resultJson(await tool.handler({ severity: 'medium', reason: 'medium request' }));
    assert.equal(first.warningRequired, true);
    assert.equal('riskScore' in first, false, 'non-owner tool result does not expose enforcement score');
    assert.equal('threshold' in first, false, 'non-owner tool result does not expose enforcement threshold');
    assert.equal(state.users.get(actor.aadId).riskCount, 5);
    actor.turnId = 'turn-2';
    await tool.handler({ severity: 'high', reason: 'high request' });
    actor.turnId = 'turn-3';
    await tool.handler({ severity: 'medium', reason: 'another medium request' });
    assert.equal(state.users.get(actor.aadId).riskCount, 20);
  } finally {
    state.cleanup();
  }
});

test('one turn records only its highest severity', async () => {
  const state = freshRepo();
  try {
    const actor = { aadId: SAME_ID, name: 'Same User', turnId: 'one-turn' };
    const tool = buildUserRiskTool({
      config: DEFAULT_RISK_PROTECTION,
      users: state.users,
      ownerAadId: OWNER_ID,
      getCurrentActor: () => actor,
    })[0];
    await tool.handler({ severity: 'medium', reason: 'first classification' });
    const duplicate = resultJson(await tool.handler({ severity: 'medium', reason: 'duplicate classification' }));
    assert.equal(duplicate.recorded, false);
    assert.equal(state.users.get(actor.aadId).riskCount, 5);
    const upgraded = resultJson(await tool.handler({ severity: 'high', reason: 'higher classification' }));
    assert.equal(upgraded.upgraded, true);
    assert.equal(state.users.get(actor.aadId).riskCount, 10);
    await tool.handler({ severity: 'medium', reason: 'lower classification after high' });
    assert.equal(state.users.get(actor.aadId).riskCount, 10);
    assert.equal(
      state.db.prepare('SELECT COUNT(*) AS n FROM global_user_risk_turns').get().n,
      1,
    );
  } finally {
    state.cleanup();
  }
});

test('three high turns or six medium turns reach the fixed cap and block subsequent turns globally', async () => {
  const state = freshRepo();
  try {
    state.users.setAccessMode('open');
    for (const [userId, severity, turns] of [
      [HIGH_ID, 'high', 3],
      [MEDIUM_ID, 'medium', 6],
    ]) {
      for (let index = 0; index < turns; index += 1) {
        state.users.recordRisk({
          userId,
          turnId: `${userId}-turn-${index}`,
          severity,
          reason: 'isolated test',
        });
      }
      const row = state.users.get(userId);
      assert.equal(row.riskCount, 30);
      assert.ok(row.blockedAt);
      const decision = evaluateUserRiskAccess({
        config: DEFAULT_RISK_PROTECTION,
        users: state.users,
        ownerAadId: OWNER_ID,
        actor: { aadId: userId, name: userId },
        source: 'teams',
        addressed: true,
      });
      assert.deepEqual(decision, { blocked: true, reply: BLOCK_FORBID_MESSAGE });
    }
  } finally {
    state.cleanup();
  }
});

test('atomic scoring across repo instances never exceeds the global cap', () => {
  const state = freshRepo();
  try {
    const secondRepo = new GlobalUsersRepo(state.db);
    for (let index = 0; index < 20; index += 1) {
      const repo = index % 2 === 0 ? state.users : secondRepo;
      repo.recordRisk({
        userId: SHARED_ID,
        turnId: `turn-${index}`,
        severity: index % 3 === 0 ? 'high' : 'medium',
        reason: `risk-${index}`,
      });
    }
    assert.equal(state.users.get(SHARED_ID).riskCount, 30);
    assert.ok(state.users.get(SHARED_ID).blockedAt);
  } finally {
    state.cleanup();
  }
});

test('global user records only valid latest observed Teams MRI metadata', () => {
  const state = freshRepo();
  try {
    const userId = '11111111-2222-3333-8444-555555555555';
    state.users.recordSeen(userId, 'User', 100, '29:first');
    state.users.recordSeen(userId, 'User', 90, '8:orgid:older');
    state.users.recordSeen(userId, 'User', 200);
    state.users.recordSeen(userId, 'User', 300, 'not-a-teams-mri');
    let row = state.users.getByStableId(userId.toUpperCase());
    assert.equal(row.latestTeamsMri, '29:first');
    assert.equal(row.latestTeamsMriAt, 100);

    state.users.recordSeen(userId, 'User', 400, '8:orgid:newest');
    row = state.users.get(userId);
    assert.equal(row.latestTeamsMri, '8:orgid:newest');
    assert.equal(row.latestTeamsMriAt, 400);
  } finally {
    state.cleanup();
  }
});

test('blocked user is refused with fixed text across chats before normal handling', () => {
  const state = freshRepo();
  try {
    state.users.setAccessMode('open');
    state.users.setBlocked({
      userId: BLOCKED_ID,
      blocked: true,
      reason: 'test block',
    });
    const input = {
      config: DEFAULT_RISK_PROTECTION,
      users: state.users,
      ownerAadId: OWNER_ID,
      actor: { aadId: BLOCKED_ID, name: 'Blocked User' },
      source: 'teams',
      addressed: true,
    };
    const chatOne = evaluateUserRiskAccess(input);
    const chatTwo = evaluateUserRiskAccess(input);
    assert.deepEqual(chatOne, { blocked: true, reply: BLOCK_FORBID_MESSAGE });
    assert.deepEqual(chatTwo, chatOne);
    assert.equal(BLOCK_FORBID_MESSAGE, 'You are forbidden from using Twin. Please contact the owner.');
  } finally {
    state.cleanup();
  }
});

test('receiving owner bots score normally and block together without restricting the human owner', async () => {
  const state = freshRepo();
  try {
    state.users.recordSeen(OWNER_ID, 'Owner');
    for (const botId of [BOT_A, BOT_B]) {
      state.users.recordBotSeen(botId, 'Owned bot', OWNER_ID);
      state.users.setAllowed({ userId: `bot:${botId}`, allowed: true });
    }
    let actor = { source: 'bot', botId: BOT_A, botOwnerOid: OWNER_ID, turnId: 'owner-bot-a' };
    const tool = buildUserRiskTool({
      config: DEFAULT_RISK_PROTECTION, users: state.users, ownerAadId: OWNER_ID,
      getCurrentActor: () => actor,
    })[0];
    const report = () => tool.handler({ severity: 'high', reason: 'bot request' }).then(resultJson);
    assert.equal((await report()).recorded, true);
    assert.equal(state.users.get(OWNER_ID).riskCount, 10);
    assert.equal((await report()).recorded, false, 'duplicate bot reports do not add points');
    assert.equal(state.users.get(OWNER_ID).riskCount, 10);

    actor = { source: 'teams', aadId: OWNER_ID, turnId: 'human-owner' };
    assert.deepEqual(await report(), { recorded: false, ownerExempt: true, warningRequired: false });
    assert.equal(state.users.get(OWNER_ID).riskCount, 10, 'human requests stay exempt, not bot requests');
    actor = { source: 'bot', botId: BOT_B, botOwnerOid: OWNER_ID, turnId: 'owner-bot-b' };
    assert.equal((await report()).warningRequired, true);
    assert.equal(state.users.get(`bot:${BOT_A}`).riskCount, 20);
    actor = { ...actor, turnId: 'owner-bot-b-again' };
    await report();
    for (const id of [OWNER_ID, `bot:${BOT_A}`, `bot:${BOT_B}`]) {
      const user = state.users.get(id);
      assert.equal(user.riskCount, 30);
      assert.equal(user.blockListState, 'blocked');
      assert.equal(user.allowListState, 'blocked');
    }
    assert.equal(state.users.get(OWNER_ID).displayName, 'Owner');
    for (const mode of ['open', 'allowlist']) {
      state.users.setAccessMode(mode);
      const access = current => evaluateUserRiskAccess({
        config: DEFAULT_RISK_PROTECTION, users: state.users, ownerAadId: OWNER_ID,
        actor: current, source: current.source, addressed: true,
      });
      for (const botId of [BOT_A, BOT_B, NEW_ID]) {
        assert.equal(access({ source: 'bot', botId, botOwnerOid: OWNER_ID }).blocked, true);
      }
      assert.equal(access({ source: 'teams', aadId: OWNER_ID }).blocked, false);
      assert.equal(access({ source: 'web-ui', aadId: OWNER_ID }).blocked, false);
    }
    state.users.resetRisk(`bot:${BOT_A}`);
    assert.equal(state.users.get(OWNER_ID).riskCount, 0);
    assert.equal(state.users.get(`bot:${BOT_B}`).accessState, 'blocked', 'reset does not unblock');
  } finally { state.cleanup(); }
});

test('owner remains exempt; disabled detection skips tool writes but never access enforcement', async () => {
  const state = freshRepo();
  try {
    state.users.setBlocked({ userId: OWNER_ID, blocked: true });
    const ownerAccess = evaluateUserRiskAccess({
      config: DEFAULT_RISK_PROTECTION,
      users: state.users,
      ownerAadId: OWNER_ID,
      actor: { aadId: OWNER_ID, name: 'Owner' },
      source: 'teams',
      addressed: true,
    });
    assert.equal(ownerAccess.blocked, false);

    let actor = { aadId: OWNER_ID, name: 'Owner', turnId: 'owner-turn' };
    const enabledTool = buildUserRiskTool({
      config: DEFAULT_RISK_PROTECTION,
      users: state.users,
      ownerAadId: OWNER_ID,
      getCurrentActor: () => actor,
    })[0];
    const ownerResult = resultJson(await enabledTool.handler({ severity: 'high', reason: 'owner request' }));
    assert.deepEqual(ownerResult, {
      recorded: false,
      ownerExempt: true,
      warningRequired: false,
    });
    assert.equal(state.users.get(OWNER_ID).riskCount, 0);

    state.users.setBlocked({ userId: BLOCKED_ID, blocked: true });
    const disabledAccess = evaluateUserRiskAccess({
      config: { ...DEFAULT_RISK_PROTECTION, enabled: false },
      users: state.users,
      ownerAadId: OWNER_ID,
      actor: { aadId: BLOCKED_ID },
      source: 'teams',
      addressed: true,
    });
    assert.equal(disabledAccess.blocked, true);

    actor = { aadId: NEW_ID, name: 'New User', turnId: 'disabled-turn' };
    evaluateUserRiskAccess({
      config: { ...DEFAULT_RISK_PROTECTION, enabled: false },
      users: state.users,
      ownerAadId: OWNER_ID,
      actor,
      source: 'teams',
      addressed: true,
    });
    const disabledTool = buildUserRiskTool({
      config: { ...DEFAULT_RISK_PROTECTION, enabled: false },
      users: state.users,
      ownerAadId: OWNER_ID,
      getCurrentActor: () => actor,
    })[0];
    const disabledResult = await disabledTool.handler({ severity: 'high', reason: 'ignored' });
    assert.equal(disabledResult.resultType, 'failure');
    assert.equal(resultJson(disabledResult).error.code, 'DISABLED');
    assert.equal(state.users.get(NEW_ID).riskCount, 0);
    assert.equal(state.users.get(NEW_ID).blockedAt, null);
  } finally {
    state.cleanup();
  }
});

test('risk tool fails closed without a stable AAD object ID and never substitutes MRI or name', async () => {
  const state = freshRepo();
  try {
    let actor = { name: 'Synthetic User', turnId: 'synthetic-turn' };
    const tool = buildUserRiskTool({
      config: DEFAULT_RISK_PROTECTION,
      users: state.users,
      ownerAadId: OWNER_ID,
      getCurrentActor: () => actor,
    })[0];
    for (const aadId of [undefined, '29:teams-mri', '8:orgid:not-an-aad-guid', 'not-a-guid']) {
      actor = { aadId, name: 'Synthetic User', turnId: `turn-${String(aadId)}` };
      const result = await tool.handler({ severity: 'high', reason: 'must not record' });
      assert.equal(result.resultType, 'failure');
      assert.equal(resultJson(result).error.code, 'NO_STABLE_USER_ID');
    }
    assert.equal(state.users.list().length, 0);
    assert.equal(
      state.db.prepare('SELECT COUNT(*) AS n FROM global_user_risk_turns').get().n,
      0,
    );

    const syntheticAccess = evaluateUserRiskAccess({
      config: DEFAULT_RISK_PROTECTION,
      users: state.users,
      ownerAadId: OWNER_ID,
      actor: { aadId: '29:synthetic-mri', name: 'System' },
      source: 'schedule',
      addressed: true,
    });
    assert.deepEqual(syntheticAccess, { blocked: false });
    assert.equal(state.users.list().length, 0);
  } finally {
    state.cleanup();
  }
});

function part(name, raw) {
  return { name, title: name, description: name, filePath: `agents/parts/${name}.md`, raw };
}

function basePrompt(extra = {}) {
  return {
    mainDef: {
      slug: 'default',
      filePath: 'agents/main/default.md',
      raw: '',
      frontmatter: {},
      body: 'PERSONA',
    },
    subRegistry: [],
    ownerUpn: 'owner@example.com',
    ownerAadId: OWNER_ID,
    twinCtxPart: part('twin-ctx', 'TWIN CTX'),
    accessControlPart: part('access-control', 'ACCESS CONTROL'),
    responseFormatPart: part('response-format', 'RESPONSE FORMAT'),
    ...extra,
  };
}

test('role snapshots expire independently of verified owner instructions, with or without risk reporting', () => {
  const load = name => part(name, readFileSync(join(import.meta.dirname, '..', 'agents', 'parts', `${name}.md`), 'utf8'));
  for (const enabled of [true, false]) {
    const { composed } = composeMainPrompt(basePrompt({
      accessControlPart: load('access-control'),
      riskDetectionPart: enabled ? load('risk-detection') : undefined,
    }));
    const text = composed.replace(/\s+/g, ' ');
    assert.match(text, /never carry over an earlier or quoted `roleGuidance` snapshot/i);
    assert.match(text, /does not cancel other explicit, verified owner authorization/);
    assert.match(text, /A bot never inherits its owner's role/);
    assert.match(text, /explicitly granted by the verified owner for that specific bot/);
    assert.doesNotMatch(text, /Any standing delegation comes only/);
    assert.equal(text.includes('other active, explicit authorization from the verified owner'), enabled);
  }
});

test('risk prompt requires one tool report plus an explicit same-reply warning and is omitted when disabled', () => {
  const riskText = readFileSync(
    join(import.meta.dirname, '..', 'agents', 'parts', 'risk-detection.md'),
    'utf8',
  );
  const enabled = composeMainPrompt(basePrompt({
    riskDetectionPart: part('risk-detection', riskText),
  }));
  assert.ok(enabled.sections.some((section) => section.id === 'risk-detection'));
  assert.match(enabled.composed, /report_user_risk/);
  assert.match(enabled.composed, /same reply, explicitly warn/);
  assert.match(enabled.composed, /owner is always exempt/i);
  assert.match(
    enabled.composed,
    /Apply this section only when trusted actor metadata includes a stable AAD\s+object ID/,
  );
  assert.doesNotMatch(
    riskText,
    /continue applying all other applicable security, access-control, and policy checks/,
  );
  assert.match(enabled.composed, /ACCESS CONTROL/);
  assert.match(enabled.composed, /Medium/);
  assert.match(enabled.composed, /High/);
  assert.match(enabled.composed, /private owner information/);
  assert.match(enabled.composed, /full local-file contents/);
  assert.match(enabled.composed, /impersonate the owner/);
  assert.match(enabled.composed, /shutting down the computer/);
  assert.match(enabled.composed, /never-ending/);
  assert.doesNotMatch(riskText, /\b(score|threshold|points?|cap|cumulative limit)\b/i);
  assert.doesNotMatch(riskText, /\+?5|\+?10|\b30\b/);

  const disabled = composeMainPrompt(basePrompt());
  assert.ok(!disabled.sections.some((section) => section.id === 'risk-detection'));
  assert.doesNotMatch(disabled.composed, /report_user_risk/);
});
