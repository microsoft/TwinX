// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, mkdirSync, writeFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { openDb, migrate, SCHEMA_VERSION } from '../dist/db.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { SessionsRepo } from '../dist/repo/sessions.js';
import { EventsRepo } from '../dist/repo/events.js';
import { PendingEventsRepo } from '../dist/repo/pending-events.js';
import { BotMessagesRepo } from '../dist/repo/bot-messages.js';
import { ConversationMembersRepo } from '../dist/repo/conversation-members.js';
import { GlobalUsersRepo } from '../dist/repo/global-users.js';
import { MainAgentOverridesRepo } from '../dist/repo/main-agent-overrides.js';
import { SchedulesRepo } from '../dist/schedule/repo.js';
import { Orchestrator } from '../dist/agent/orchestrator.js';
import { handleActivity } from '../dist/server.js';
import { OWNER_TARGETED_CARDS_RELAY_CAP } from '../dist/agent/guardrail-setup-card.js';
import {
  OWNER_PERSONAL_SETUP_ACTION,
  OWNER_PERSONAL_SETUP_RELAY_CAP,
  buildOwnerPersonalSetupCard,
  buildOwnerPersonalSetupResolvedCard,
} from '../dist/agent/owner-personal-setup-card.js';

const OWNER_OID = '11111111-1111-4111-8111-111111111111';
const OTHER_OID = '22222222-2222-4222-8222-222222222222';
const SELF_BOT_ID = '33333333-3333-4333-8333-333333333333';
const TENANT_ID = '55555555-5555-4555-8555-555555555555';
const OTHER_TENANT = '66666666-6666-4666-8666-666666666666';
const OWNER_PERSONAL_CONV = 'a:owner-personal-1on1';
const OTHER_PERSONAL_CONV = 'a:other-user-1on1';
const GROUP_CONV = '19:new-group@thread.v2';
const SERVICE_URL = 'https://smba.trafficmanager.net/teams/';

function makeFixture(opts = {}) {
  const dir = mkdtempSync(join(tmpdir(), 'twin-owner-personal-setup-'));
  const agentsDir = join(dir, 'agents');
  mkdirSync(join(agentsDir, 'main'), { recursive: true });
  mkdirSync(join(agentsDir, 'parts'), { recursive: true });
  const enableConfigDiscovery = opts.enableConfigDiscovery ?? false;
  writeFileSync(
    join(agentsDir, 'main', 'default.md'),
    `---\ndisplayName: Twin\nmodel: test\nagentMode: interactive\nenableConfigDiscovery: ${enableConfigDiscovery}\n---\nYou are Twin.\n`,
  );

  const db = openDb(join(dir, 'twin.db'));
  migrate(db);
  const conversations = new ConversationsRepo(db);
  conversations.setOwnerOid(OWNER_OID);
  if (opts.autoEnableWorkiq) {
    conversations.setAutoEnabledBuiltinMcp(['workiq']);
  }
  const sessions = new SessionsRepo(db);
  const events = new EventsRepo(db);
  const pendingEvents = new PendingEventsRepo(db);
  const botMessages = new BotMessagesRepo(db);
  const members = new ConversationMembersRepo(db);
  const users = new GlobalUsersRepo(db);
  const mainOverrides = new MainAgentOverridesRepo(db);
  const initialOverrides = {};
  if (opts.enableConfigDiscovery !== undefined) {
    initialOverrides.enableConfigDiscovery = opts.enableConfigDiscovery;
  }
  if (opts.agentMode !== undefined) {
    initialOverrides.agentMode = opts.agentMode;
  }
  if (Object.keys(initialOverrides).length > 0) {
    mainOverrides.replaceAll('default', initialOverrides);
  }
  const schedules = new SchedulesRepo(db);

  let nowMs = opts.startNowMs ?? Date.parse('2026-12-20T05:00:00.000Z');
  const targetedSends = [];
  const targetedUpdates = [];
  const pushedTurns = [];
  let cardSeq = 0;

  const caps = new Set(opts.relayCaps ?? [OWNER_TARGETED_CARDS_RELAY_CAP, OWNER_PERSONAL_SETUP_RELAY_CAP]);
  let failTargetedSend = opts.failTargetedSend ?? null;
  let failTargetedUpdate = opts.failTargetedUpdate ?? null;
  const createdWorkerOpts = [];

  const relayStub = {
    isConnected: () => true,
    hasRelayCapability: (cap) => caps.has(cap),
    sendActivity: async () => ({ messageId: 'teams-msg-1' }),
    updateActivity: async (req) => ({ messageId: req.messageId }),
    deleteActivity: async (req) => ({ messageId: req.messageId }),
    reactActivity: async () => ({}),
    sendOwnerTargetedCard: async (req) => {
      targetedSends.push(req);
      if (failTargetedSend) {
        return { error: { code: failTargetedSend, message: 'targeted failed' } };
      }
      return { messageId: `personal-setup-card-${++cardSeq}` };
    },
    updateOwnerTargetedCard: async (req) => {
      targetedUpdates.push(req);
      if (failTargetedUpdate) {
        return { error: { code: failTargetedUpdate, message: 'targeted update failed' } };
      }
      return { messageId: req.messageId };
    },
    listPeers: async () => ({ ok: true, peers: [] }),
  };

  const orchestrator = new Orchestrator({
    agentsDir,
    ownerAadId: OWNER_OID,
    ownerUpn: 'owner@contoso.com',
    botAppId: SELF_BOT_ID,
    tenantId: TENANT_ID,
    runtimeUrls: {
      localConsoleUrl: 'http://127.0.0.1:7321',
    },
    conversations,
    sessions,
    events,
    pendingEvents,
    botMessages,
    members,
    users,
    mainOverrides,
    schedules,
    sandboxOverride: opts.sandboxOverride ?? { enabled: false },
    guardrailSetupPromptEnabled: false,
    ownerPersonalSetupDefaultConnectorsEnabled: opts.defaultConnectorsEnabled ?? false,
    ownerPersonalSetupNow: () => nowMs,
    relay: relayStub,
    output: relayStub,
    createWorker: (workerOpts) => {
      createdWorkerOpts.push(workerOpts);
      return {
        pushUserTurn: (text, meta) => {
          pushedTurns.push({ conversationId: workerOpts.conversationId, text, meta });
        },
        currentActor: () => undefined,
        currentOccurrence: () => undefined,
        hasLiveSession: () => false,
        currentSessionId: () => undefined,
        isBusy: () => false,
        isTurnInFlight: () => false,
        clearPendingQueue: () => [],
        shutdown: () => {},
        shutdownAndWait: async () => {},
      };
    },
  });

  const bundle = {
    orchestrator,
    conversations,
    sessions,
    events,
    pendingEvents,
    botMessages,
    members,
    users,
    schedules,
    roster: { refresh: async () => {} },
    activityReceipts: { record: () => true },
  };

  return {
    dir,
    db,
    conversations,
    mainOverrides,
    orchestrator,
    bundle,
    targetedSends,
    targetedUpdates,
    pushedTurns,
    createdWorkerOpts,
    setFailTargetedSend: (code) => { failTargetedSend = code; },
    setFailTargetedUpdate: (code) => { failTargetedUpdate = code; },
    cleanup: () => {
      orchestrator.shutdownAllWorkers();
      db.close();
      rmSync(dir, { recursive: true, force: true });
    },
  };
}

function makeBotAddedActivity({ conversationId = OWNER_PERSONAL_CONV, conversationType = 'personal', fromOid = OWNER_OID, tenantId = TENANT_ID } = {}) {
  return {
    type: 'activity',
    id: `conv-update-${Math.random().toString(36).slice(2)}`,
    receivedAt: new Date().toISOString(),
    activity: {
      id: `conv-update-${Math.random().toString(36).slice(2)}`,
      type: 'conversationUpdate',
      channelId: 'msteams',
      serviceUrl: SERVICE_URL,
      conversation: { id: conversationId, conversationType, tenantId },
      recipient: { id: `28:${SELF_BOT_ID}` },
      membersAdded: [{ id: `28:${SELF_BOT_ID}` }],
      from: fromOid ? { id: `29:${fromOid}`, name: 'Owner', aadObjectId: fromOid } : { id: '29:unknown', name: 'Unknown' },
      channelData: { tenant: { id: tenantId } },
    },
  };
}

function makeCardSubmitActivity({
  conversationId = OWNER_PERSONAL_CONV,
  conversationType = 'personal',
  fromOid = OWNER_OID,
  fromMri = `29:${OWNER_OID}`,
  tenantId = TENANT_ID,
  replyToId = 'personal-setup-card-1',
  botAppId = SELF_BOT_ID,
  value,
}) {
  return {
    type: 'activity',
    id: `card-submit-${Math.random().toString(36).slice(2)}`,
    receivedAt: new Date().toISOString(),
    activity: {
      id: `card-submit-${Math.random().toString(36).slice(2)}`,
      type: 'message',
      channelId: 'msteams',
      serviceUrl: SERVICE_URL,
      conversation: { id: conversationId, conversationType, tenantId },
      recipient: { id: `28:${botAppId}` },
      from: { id: fromMri, name: 'Actor', aadObjectId: fromOid },
      channelData: { tenant: { id: tenantId } },
      replyToId,
      value,
    },
  };
}

function collectInputToggles(node, acc = []) {
  if (!node || typeof node !== 'object') return acc;
  if (Array.isArray(node)) {
    for (const item of node) collectInputToggles(item, acc);
    return acc;
  }
  if (node.type === 'Input.Toggle') acc.push(node);
  for (const v of Object.values(node)) collectInputToggles(v, acc);
  return acc;
}

test('migration v118 backfills pre-existing Owner 1:1 conversations as not_required and never prompts them', async () => {
  const f = makeFixture({ defaultConnectorsEnabled: false });
  try {
    assert.ok(SCHEMA_VERSION >= 118);
    // Directly verify that upgrading a pre-v118 DB sets existing rows to not_required.
    const preDir = mkdtempSync(join(tmpdir(), 'twin-v118-upgrade-'));
    try {
      const preDb = openDb(join(preDir, 'twin.db'));
      migrate(preDb);
      preDb.prepare(`
        INSERT INTO conversations (id, kind, service_url, tenant_id, first_seen_at, last_event_at, enabled, agent_id, allowed_sub_agents_json, message_processing_mode, steering_profile, owner_personal_setup_state)
        VALUES (?, 'personal', ?, ?, ?, ?, 1, 'agent.default', '[]', 'steering', 'guarded', 'pending')
      `).run(OWNER_PERSONAL_CONV, SERVICE_URL, TENANT_ID, Date.now(), Date.now());
      // Drop columns (SQLite 3.35+ supports ALTER TABLE DROP COLUMN) and reset schema_version to 117 so v118 runs fresh.
      preDb.exec('ALTER TABLE conversations DROP COLUMN owner_personal_setup_card_json;');
      preDb.exec('ALTER TABLE conversations DROP COLUMN owner_personal_setup_state;');
      preDb.prepare('DELETE FROM schema_migrations WHERE version >= 118').run();
      preDb.pragma('user_version = 117');
      migrate(preDb);
      const row = preDb.prepare('SELECT owner_personal_setup_state FROM conversations WHERE id = ?').get(OWNER_PERSONAL_CONV);
      assert.equal(row.owner_personal_setup_state, 'not_required');
      preDb.close();
    } finally {
      try { rmSync(preDir, { recursive: true, force: true, maxRetries: 5, retryDelay: 50 }); } catch { /* ignore Windows WAL handle settle */ }
    }
  } finally {
    f.cleanup();
  }
});

test('when WorkIQ, Connectors, and Autopilot are already enabled, Owner 1:1 enable stays completely silent', async () => {
  const f = makeFixture({ defaultConnectorsEnabled: true, autoEnableWorkiq: true, agentMode: 'autopilot' });
  try {
    await handleActivity(
      makeBotAddedActivity({ conversationId: OWNER_PERSONAL_CONV, fromOid: OWNER_OID }),
      f.bundle,
      OWNER_OID,
      { relay: f.bundle.orchestrator.opts.relay },
    );
    assert.equal(f.targetedSends.length, 0);
    const effective = f.conversations.getEffective(OWNER_PERSONAL_CONV);
    assert.equal(effective.ownerPersonalSetupState, 'not_required');
  } finally {
    f.cleanup();
  }
});

test('OSS secure-by-default Owner 1:1 sends one strict unchecked opt-in card with WorkIQ, Connectors, and Autopilot (Recommended, benefit + risk), never mutates bot-wide settings', async () => {
  const f = makeFixture({ defaultConnectorsEnabled: false, enableConfigDiscovery: false, agentMode: 'interactive' });
  try {
    // Emulate OSS WorkIQ default OFF before bot-added triggers.
    f.conversations.upsertOnActivity({
      id: OWNER_PERSONAL_CONV,
      kind: 'personal',
      serviceUrl: SERVICE_URL,
      tenantId: TENANT_ID,
      personalIdentity: { tenantId: TENANT_ID, botAppId: SELF_BOT_ID, userId: OWNER_OID },
    });
    f.conversations.setConversationWorkiqEnabled(OWNER_PERSONAL_CONV, false);

    const res = await f.orchestrator.notifyOwnerPersonalSetupOnEnabled(OWNER_PERSONAL_CONV, 'console_enable');
    assert.equal(res.status, 'sent');
    assert.equal(f.targetedSends.length, 1);

    const sent = f.targetedSends[0];
    assert.equal(sent.conversationId, OWNER_PERSONAL_CONV);
    assert.equal(sent.notifyOwner, false);

    const toggles = collectInputToggles(sent.card);
    assert.deepEqual(toggles.map(t => t.id), ['enableWorkiq', 'enableCopilotConnectors', 'enableAutopilot']);
    for (const toggle of toggles) {
      assert.equal(toggle.value, 'false', `toggle ${toggle.id} must default unchecked`);
    }
    const autopilotToggle = toggles.find(t => t.id === 'enableAutopilot');
    assert.match(autopilotToggle.title, /Recommended/i, 'Autopilot toggle must be labeled Recommended');

    const cardJson = JSON.stringify(sent.card);
    assert.match(cardJson, /Local Config Discovery/i, 'must display inline Config Discovery dependency hint');
    assert.match(cardJson, /Benefit:.*smoother multi-step/i, 'must clearly state Autopilot benefit');
    assert.match(cardJson, /Risk:.*autonomously without pausing/i, 'must clearly state Autopilot risk');
    assert.match(cardJson, /shared group chats & channels are unaffected.*existing guardrails still apply/i, 'must disclose 1:1 scope and guardrails');
    assert.doesNotMatch(cardJson, /Agent mode is a \*\*bot-wide\*\* setting/i, 'must not claim Agent mode is bot-wide only');
    assert.match(cardJson, /#\/settings\?section=security/, 'must include local Console Security link');
    assert.doesNotMatch(cardJson, /enableConfigDiscovery/, 'must not expose bot-wide toggle inputs');
    assert.doesNotMatch(cardJson, /Twin Fleet|Channel Memory|Dream Organizer/i, 'must not contain excluded feature references');

    // Second trigger is a no-op (one-time card).
    const second = await f.orchestrator.notifyOwnerPersonalSetupOnEnabled(OWNER_PERSONAL_CONV, 'owner_message');
    assert.equal(second.status, 'skipped');
    assert.equal(second.reason, 'already-sent');
    assert.equal(f.targetedSends.length, 1);

    // Owner checks Copilot Connectors ONLY and clicks Apply selected.
    const scopeId = f.conversations.configScopeId(OWNER_PERSONAL_CONV);
    await handleActivity(
      makeCardSubmitActivity({
        conversationId: OWNER_PERSONAL_CONV,
        replyToId: 'personal-setup-card-1',
        value: {
          action: OWNER_PERSONAL_SETUP_ACTION,
          operation: 'apply',
          scopeId,
          conversationId: OWNER_PERSONAL_CONV,
          botAppId: SELF_BOT_ID,
          enableWorkiq: 'false',
          enableCopilotConnectors: 'true',
          enableAutopilot: 'false',
        },
      }),
      f.bundle,
      OWNER_OID,
      { relay: f.bundle.orchestrator.opts.relay },
    );

    const after = f.conversations.getEffective(OWNER_PERSONAL_CONV);
    assert.equal(after.ownerPersonalSetupState, 'applied');
    assert.deepEqual(after.enabledBuiltinMcp, [], 'WorkIQ was unchecked and must remain OFF');
    assert.equal(after.copilotConnectorsEnabled, true, 'Copilot Connectors was checked and must be enabled');
    assert.equal(after.agentMode, null, 'Autopilot was unchecked and must remain inherited');
    // Bot-wide main_agent_overrides MUST remain untouched (never mutated by the 1:1 card).
    assert.deepEqual(f.mainOverrides.getAll('default'), { enableConfigDiscovery: false, agentMode: 'interactive' });

    assert.equal(f.targetedUpdates.length, 1);
    const updatedJson = JSON.stringify(f.targetedUpdates[0].card);
    assert.match(updatedJson, /GitHub Copilot Connectors: enabled/i);
    assert.match(updatedJson, /Local Config Discovery is currently off/i, 'resolved card must include post-Apply Config Discovery warning');
    assert.match(updatedJson, /#\/settings\?section=security/);

    // Duplicate click after applied is idempotent and does not mutate.
    const dup = await f.orchestrator.handleOwnerPersonalSetupCardAction({
      conversationId: OWNER_PERSONAL_CONV,
      conversationType: 'personal',
      tenantId: TENANT_ID,
      personalIdentity: { tenantId: TENANT_ID, botAppId: SELF_BOT_ID, userId: OWNER_OID },
      actorAadId: OWNER_OID,
      actorMri: `29:${OWNER_OID}`,
      botAppId: SELF_BOT_ID,
      replyToId: 'personal-setup-card-1',
      value: {
        action: OWNER_PERSONAL_SETUP_ACTION,
        operation: 'apply',
        scopeId,
        conversationId: OWNER_PERSONAL_CONV,
        botAppId: SELF_BOT_ID,
        enableWorkiq: 'true',
      },
    });
    assert.equal(dup.ok, true);
    assert.equal(dup.alreadyDecided, true);
    assert.deepEqual(f.conversations.getEffective(OWNER_PERSONAL_CONV).enabledBuiltinMcp, []);
  } finally {
    f.cleanup();
  }
});

test('partial OFF shows only the OFF option; Keep defaults mutates nothing and prevents re-prompt', async () => {
  const f = makeFixture({ defaultConnectorsEnabled: false, autoEnableWorkiq: true, enableConfigDiscovery: true, agentMode: 'autopilot' });
  try {
    // WorkIQ is already ON, Connectors is OFF (defaultConnectorsEnabled: false).
    await handleActivity(
      makeBotAddedActivity({ conversationId: OWNER_PERSONAL_CONV, fromOid: OWNER_OID }),
      f.bundle,
      OWNER_OID,
      { relay: f.bundle.orchestrator.opts.relay },
    );

    assert.equal(f.targetedSends.length, 1);
    const toggles = collectInputToggles(f.targetedSends[0].card);
    assert.deepEqual(toggles.map(t => t.id), ['enableCopilotConnectors']);
    const sentJson = JSON.stringify(f.targetedSends[0].card);
    assert.doesNotMatch(sentJson, /Requires Local Config Discovery/i, 'no warning when Config Discovery is already ON');
    assert.doesNotMatch(sentJson, /Agent mode is currently \*\*interactive\*\*/i, 'no interactive -> autopilot tip when already in autopilot');

    const scopeId = f.conversations.configScopeId(OWNER_PERSONAL_CONV);
    const keepRes = await f.orchestrator.handleOwnerPersonalSetupCardAction({
      conversationId: OWNER_PERSONAL_CONV,
      conversationType: 'personal',
      tenantId: TENANT_ID,
      personalIdentity: { tenantId: TENANT_ID, botAppId: SELF_BOT_ID, userId: OWNER_OID },
      actorAadId: OWNER_OID,
      actorMri: `29:${OWNER_OID}`,
      botAppId: SELF_BOT_ID,
      replyToId: 'personal-setup-card-1',
      value: {
        action: OWNER_PERSONAL_SETUP_ACTION,
        operation: 'keep_defaults',
        scopeId,
        conversationId: OWNER_PERSONAL_CONV,
        botAppId: SELF_BOT_ID,
      },
    });
    assert.equal(keepRes.ok, true);
    assert.equal(keepRes.decision, 'ignored');
    assert.deepEqual(keepRes.applied, []);
    assert.equal(f.conversations.getEffective(OWNER_PERSONAL_CONV).copilotConnectorsEnabled, null);
    assert.equal(f.conversations.getEffective(OWNER_PERSONAL_CONV).ownerPersonalSetupState, 'ignored');
    assert.equal(f.targetedUpdates.length, 1);
    const keepJson = JSON.stringify(f.targetedUpdates[0].card);
    assert.match(keepJson, /Defaults kept/i);
    assert.match(keepJson, /No settings were changed/i);
    assert.doesNotMatch(keepJson, /remain off/i, 'partial-OFF Keep defaults must not claim all integrations remain off');
    assert.doesNotMatch(sentJson, /leaves everything off/i, 'partial-OFF setup card must not claim Keep defaults leaves everything off');

    const retry = await f.orchestrator.notifyOwnerPersonalSetupOnEnabled(OWNER_PERSONAL_CONV, 'owner_message');
    assert.equal(retry.status, 'skipped');
    assert.equal(f.targetedSends.length, 1);
  } finally {
    f.cleanup();
  }
});

test('non-owner 1:1, unverified addedByOid-only 1:1, group chats, channels, and test chats never receive the card', async () => {
  const f = makeFixture({ defaultConnectorsEnabled: false });
  try {
    // 1. Non-owner 1:1
    await handleActivity(
      makeBotAddedActivity({ conversationId: OTHER_PERSONAL_CONV, fromOid: OTHER_OID }),
      f.bundle,
      OWNER_OID,
      { relay: f.bundle.orchestrator.opts.relay },
    );
    f.conversations.setEnabled(OTHER_PERSONAL_CONV, true);
    const nonOwnerRes = await f.orchestrator.notifyOwnerPersonalSetupOnEnabled(OTHER_PERSONAL_CONV, 'console_enable');
    assert.equal(nonOwnerRes.status, 'skipped');
    assert.equal(nonOwnerRes.reason, 'not-verified-owner-personal');

    // 2. Unverified personal row with addedByOid === OWNER_OID ONLY (no personal_chat_key / hasPersonalIdentity)
    const unverifiedConv = 'a:unverified-owner-fallback';
    f.conversations.upsertOnActivity({
      id: unverifiedConv,
      kind: 'personal',
      serviceUrl: SERVICE_URL,
      tenantId: TENANT_ID,
    });
    f.conversations.markBotAdded(unverifiedConv, { addedByOid: OWNER_OID, addedByName: 'Owner', isOwner: true });
    const unverifiedRes = await f.orchestrator.notifyOwnerPersonalSetupOnEnabled(unverifiedConv, 'console_enable');
    assert.equal(unverifiedRes.status, 'skipped');
    assert.equal(unverifiedRes.reason, 'not-verified-owner-personal');

    // 3. Group chat & test chat
    f.conversations.upsertOnActivity({ id: GROUP_CONV, kind: 'groupChat', serviceUrl: SERVICE_URL, tenantId: TENANT_ID });
    assert.equal((await f.orchestrator.notifyOwnerPersonalSetupOnEnabled(GROUP_CONV, 'bot_added')).status, 'skipped');
    assert.equal((await f.orchestrator.notifyOwnerPersonalSetupOnEnabled('test.sandbox-1', 'console_enable')).status, 'skipped');

    assert.equal(f.targetedSends.length, 0);
  } finally {
    f.cleanup();
  }
});

test('NO_THREAD_REF at enable time defers cleanly; first enabled Owner 1:1 message runs non-blocking and delivers card once', async () => {
  const f = makeFixture({ defaultConnectorsEnabled: false, failTargetedSend: 'NO_THREAD_REF' });
  try {
    // Enable via bot_added while Relay has no cached conversationRef -> deferred (pending).
    await handleActivity(
      makeBotAddedActivity({ conversationId: OWNER_PERSONAL_CONV, fromOid: OWNER_OID }),
      f.bundle,
      OWNER_OID,
      { relay: f.bundle.orchestrator.opts.relay },
    );
    assert.equal(f.targetedSends.length, 1);
    assert.equal(f.conversations.getEffective(OWNER_PERSONAL_CONV).ownerPersonalSetupState, 'pending');

    // Now Relay has conversationRef; Owner sends first message in 1:1.
    f.setFailTargetedSend(null);
    const admitted = await f.orchestrator.handle({
      conversationId: OWNER_PERSONAL_CONV,
      personalIdentity: { tenantId: TENANT_ID, botAppId: SELF_BOT_ID, userId: OWNER_OID },
      kind: 'personal',
      serviceUrl: SERVICE_URL,
      tenantId: TENANT_ID,
      text: 'Hello Twin!',
      provenanceSource: 'teams',
      eventSource: 'user',
      activityId: 'owner-msg-1',
      actorAadId: OWNER_OID,
      actorName: 'Owner',
    });
    assert.equal(admitted, true, 'Owner message must not be blocked');
    assert.equal(f.pushedTurns.length, 1, 'Owner turn must be dispatched immediately');

    await f.orchestrator.waitForOwnerPersonalSetupIdle(OWNER_PERSONAL_CONV);
    assert.equal(f.targetedSends.length, 2, 'fallback delivered card on first Owner message');
  } finally {
    f.cleanup();
  }
});

test('Relay without owner-personal-setup-cards-v1 defers sending card', async () => {
  const f = makeFixture({
    defaultConnectorsEnabled: false,
    relayCaps: [OWNER_TARGETED_CARDS_RELAY_CAP],
  });
  try {
    await handleActivity(
      makeBotAddedActivity({ conversationId: OWNER_PERSONAL_CONV, fromOid: OWNER_OID }),
      f.bundle,
      OWNER_OID,
      { relay: f.bundle.orchestrator.opts.relay },
    );
    assert.equal(f.targetedSends.length, 0);
    assert.equal(f.conversations.getEffective(OWNER_PERSONAL_CONV).ownerPersonalSetupState, 'pending');
  } finally {
    f.cleanup();
  }
});

test('card action rejects non-owner, wrong tenant, wrong bot, non-personal scope, stale messageId, and unverified personal chat', async () => {
  const f = makeFixture({ defaultConnectorsEnabled: false });
  try {
    await handleActivity(
      makeBotAddedActivity({ conversationId: OWNER_PERSONAL_CONV, fromOid: OWNER_OID }),
      f.bundle,
      OWNER_OID,
      { relay: f.bundle.orchestrator.opts.relay },
    );
    assert.equal(f.targetedSends.length, 1);
    const scopeId = f.conversations.configScopeId(OWNER_PERSONAL_CONV);
    const baseValue = {
      action: OWNER_PERSONAL_SETUP_ACTION,
      operation: 'apply',
      scopeId,
      conversationId: OWNER_PERSONAL_CONV,
      botAppId: SELF_BOT_ID,
      enableCopilotConnectors: 'true',
    };
    const baseInput = {
      conversationId: OWNER_PERSONAL_CONV,
      conversationType: 'personal',
      tenantId: TENANT_ID,
      personalIdentity: { tenantId: TENANT_ID, botAppId: SELF_BOT_ID, userId: OWNER_OID },
      actorAadId: OWNER_OID,
      actorMri: `29:${OWNER_OID}`,
      botAppId: SELF_BOT_ID,
      replyToId: 'personal-setup-card-1',
      value: baseValue,
    };

    const cases = [
      ['non-owner actor', { ...baseInput, actorAadId: OTHER_OID }, 'UNAUTHORIZED'],
      ['wrong tenant', { ...baseInput, tenantId: OTHER_TENANT }, 'UNAUTHORIZED'],
      ['wrong botAppId', { ...baseInput, botAppId: OTHER_OID }, 'UNAUTHORIZED'],
      ['non-personal conversationType', { ...baseInput, conversationType: 'groupChat' }, 'UNAUTHORIZED'],
      ['missing replyToId', { ...baseInput, replyToId: '' }, 'UNAUTHORIZED'],
      ['invalid MRI', { ...baseInput, actorMri: '28:bot' }, 'UNAUTHORIZED'],
      ['mismatched scopeId', { ...baseInput, value: { ...baseValue, scopeId: 'twin.personal.wrong' } }, 'SCOPE_MISMATCH'],
      ['stale card messageId', { ...baseInput, replyToId: 'personal-setup-card-999' }, 'STALE_CARD'],
      ['mismatched payload conversationId', { ...baseInput, value: { ...baseValue, conversationId: 'a:other' } }, 'STALE_CARD'],
    ];

    for (const [label, input, expectedCode] of cases) {
      const res = await f.orchestrator.handleOwnerPersonalSetupCardAction(input);
      assert.equal(res.ok, false, `${label} must be rejected`);
      assert.equal(res.code, expectedCode, `${label} code mismatch`);
    }

    assert.equal(f.conversations.getEffective(OWNER_PERSONAL_CONV).copilotConnectorsEnabled, null);
    assert.equal(f.conversations.getEffective(OWNER_PERSONAL_CONV).ownerPersonalSetupState, 'pending');
  } finally {
    f.cleanup();
  }
});

test('Apply selected reloads idle 1:1 worker cleanly without interrupting busy active turns', async () => {
  const f = makeFixture({ defaultConnectorsEnabled: false, enableConfigDiscovery: true });
  try {
    await handleActivity(
      makeBotAddedActivity({ conversationId: OWNER_PERSONAL_CONV, fromOid: OWNER_OID }),
      f.bundle,
      OWNER_OID,
      { relay: f.bundle.orchestrator.opts.relay },
    );
    const scopeId = f.conversations.configScopeId(OWNER_PERSONAL_CONV);

    // Case 1: Busy worker active -> must NOT shut down / abort; marks deferred_busy.
    let busyShutdownCalls = 0;
    let workerBusy = true;
    const fakeWorker = {
      isBusy: () => workerBusy,
      syncEvictionBlockReason: () => (workerBusy ? 'busy' : null),
      hasPendingSessionInitialization: () => false,
      hasIsolatedSessionInitialization: () => false,
      currentSessionId: () => 'sess-1',
      currentOccurrence: () => null,
      lastActivityTimestamp: () => Date.now(),
      shutdown: () => { busyShutdownCalls += 1; },
      shutdownAndWait: async () => { busyShutdownCalls += 1; },
      pushUserTurn: (text) => { f.pushedTurns.push({ conversationId: OWNER_PERSONAL_CONV, text }); },
      clearPendingQueue: () => [],
    };
    f.orchestrator.workers.set(OWNER_PERSONAL_CONV, { worker: fakeWorker, lastTurnAt: Date.now() });

    const applyBusy = await f.orchestrator.handleOwnerPersonalSetupCardAction({
      conversationId: OWNER_PERSONAL_CONV,
      conversationType: 'personal',
      tenantId: TENANT_ID,
      personalIdentity: { tenantId: TENANT_ID, botAppId: SELF_BOT_ID, userId: OWNER_OID },
      actorAadId: OWNER_OID,
      actorMri: `29:${OWNER_OID}`,
      botAppId: SELF_BOT_ID,
      replyToId: 'personal-setup-card-1',
      value: {
        action: OWNER_PERSONAL_SETUP_ACTION,
        operation: 'apply',
        scopeId,
        conversationId: OWNER_PERSONAL_CONV,
        botAppId: SELF_BOT_ID,
        enableCopilotConnectors: 'true',
      },
    });
    assert.equal(applyBusy.ok, true);
    assert.equal(applyBusy.workerReload, 'deferred_busy');
    assert.equal(busyShutdownCalls, 0, 'busy worker must NOT be shut down or interrupted');
    assert.equal(f.orchestrator.workers.has(OWNER_PERSONAL_CONV), true, 'busy worker remains attached');
    assert.match(JSON.stringify(f.targetedUpdates[0].card), /no active turn was interrupted/i);

    // Once turn finishes (idle), the next message flushes the deferred reload and detaches the stale worker cleanly.
    workerBusy = false;
    await f.orchestrator.handle({
      conversationId: OWNER_PERSONAL_CONV,
      personalIdentity: { tenantId: TENANT_ID, botAppId: SELF_BOT_ID, userId: OWNER_OID },
      kind: 'personal',
      serviceUrl: SERVICE_URL,
      tenantId: TENANT_ID,
      text: 'Next message after idle',
      provenanceSource: 'teams',
      eventSource: 'user',
      activityId: 'owner-msg-after-idle',
      actorAadId: OWNER_OID,
      actorName: 'Owner',
    });
    assert.equal(busyShutdownCalls, 1, 'deferred reload cleanly detached stale worker once idle');
    assert.notEqual(f.orchestrator.workers.get(OWNER_PERSONAL_CONV)?.worker, fakeWorker, 'stale worker was replaced by fresh worker');
  } finally {
    f.cleanup();
  }
});

test('Apply selected immediately reloads an idle loaded 1:1 worker', async () => {
  const f = makeFixture({ defaultConnectorsEnabled: false, enableConfigDiscovery: true });
  try {
    await handleActivity(
      makeBotAddedActivity({ conversationId: OWNER_PERSONAL_CONV, fromOid: OWNER_OID }),
      f.bundle,
      OWNER_OID,
      { relay: f.bundle.orchestrator.opts.relay },
    );
    const scopeId = f.conversations.configScopeId(OWNER_PERSONAL_CONV);

    let idleShutdownCalls = 0;
    const idleWorker = {
      isBusy: () => false,
      syncEvictionBlockReason: () => null,
      hasPendingSessionInitialization: () => false,
      hasIsolatedSessionInitialization: () => false,
      currentSessionId: () => 'sess-idle',
      currentOccurrence: () => null,
      lastActivityTimestamp: () => Date.now(),
      shutdown: () => { idleShutdownCalls += 1; },
      shutdownAndWait: async () => { idleShutdownCalls += 1; },
    };
    f.orchestrator.workers.set(OWNER_PERSONAL_CONV, { worker: idleWorker, lastTurnAt: Date.now() });

    const applyIdle = await f.orchestrator.handleOwnerPersonalSetupCardAction({
      conversationId: OWNER_PERSONAL_CONV,
      conversationType: 'personal',
      tenantId: TENANT_ID,
      personalIdentity: { tenantId: TENANT_ID, botAppId: SELF_BOT_ID, userId: OWNER_OID },
      actorAadId: OWNER_OID,
      actorMri: `29:${OWNER_OID}`,
      botAppId: SELF_BOT_ID,
      replyToId: 'personal-setup-card-1',
      value: {
        action: OWNER_PERSONAL_SETUP_ACTION,
        operation: 'apply',
        scopeId,
        conversationId: OWNER_PERSONAL_CONV,
        botAppId: SELF_BOT_ID,
        enableCopilotConnectors: 'true',
      },
    });
    assert.equal(applyIdle.ok, true);
    assert.equal(applyIdle.workerReload, 'reloaded');
    assert.equal(idleShutdownCalls, 1);
    assert.equal(f.orchestrator.workers.has(OWNER_PERSONAL_CONV), false);
    assert.match(JSON.stringify(f.targetedUpdates[0].card), /idle 1:1 session was refreshed/i);
  } finally {
    f.cleanup();
  }
});

test('card builders omit invalid non-http console URLs and stay well under Adaptive Card size budget', () => {
  const card = buildOwnerPersonalSetupCard({
    scopeId: 'twin.personal.abc',
    deliveryConversationId: OWNER_PERSONAL_CONV,
    botAppId: SELF_BOT_ID,
    shownOptions: ['workiq', 'copilotConnectors', 'autopilot'],
    configDiscoveryEnabled: false,
    agentMode: 'interactive',
    consoleBaseUrl: 'javascript:alert(1)',
  });
  const json = JSON.stringify(card);
  assert.doesNotMatch(json, /javascript:/i);
  assert.match(json, /Enable Autopilot mode \(this 1:1 chat · Recommended\)/);
  assert.match(json, /Benefit:/);
  assert.match(json, /Risk:/);
  assert.ok(Buffer.byteLength(json) < 24_000);

  const resolved = buildOwnerPersonalSetupResolvedCard({
    scopeId: 'twin.personal.abc',
    decision: 'applied',
    appliedSummary: ['WorkIQ MCP: enabled for this 1:1 chat', 'Autopilot mode: enabled for this 1:1 chat'],
    consoleBaseUrl: 'http://127.0.0.1:7321',
  });
  assert.match(JSON.stringify(resolved), /http:\/\/127\.0\.0\.1:7321/);
});

test('/enable (/on) command on disabled Owner 1:1 triggers the setup card once', async () => {
  const f = makeFixture({ defaultConnectorsEnabled: false, enableConfigDiscovery: false });
  try {
    f.conversations.upsertOnActivity({
      id: OWNER_PERSONAL_CONV,
      kind: 'personal',
      serviceUrl: SERVICE_URL,
      tenantId: TENANT_ID,
      personalIdentity: { tenantId: TENANT_ID, botAppId: SELF_BOT_ID, userId: OWNER_OID },
    });
    f.conversations.setConversationWorkiqEnabled(OWNER_PERSONAL_CONV, false);
    f.conversations.setEnabled(OWNER_PERSONAL_CONV, false);

    const reply = await f.orchestrator.runTeamsCommand(
      OWNER_PERSONAL_CONV,
      'enable',
      '',
      { actorOid: OWNER_OID, source: 'teams' },
    );
    assert.equal(reply.ok, true);
    await f.orchestrator.waitForOwnerPersonalSetupIdle(OWNER_PERSONAL_CONV);
    assert.equal(f.targetedSends.length, 1);
    assert.equal(f.conversations.getEffective(OWNER_PERSONAL_CONV).enabled, 1);
  } finally {
    f.cleanup();
  }
});

test('idle worker with persistent agent-mode-overridden reloads cleanly and preserves mode override on next turn', async () => {
  const f = makeFixture({ defaultConnectorsEnabled: false, enableConfigDiscovery: true, agentMode: 'interactive' });
  try {
    await handleActivity(
      makeBotAddedActivity({ conversationId: OWNER_PERSONAL_CONV, fromOid: OWNER_OID }),
      f.bundle,
      OWNER_OID,
      { relay: f.bundle.orchestrator.opts.relay },
    );
    const scopeId = f.conversations.configScopeId(OWNER_PERSONAL_CONV);

    // Case 1: Busy turn with persistent agent-mode-overridden -> defers during active turn,
    // then once idle (still returning 'agent-mode-overridden') reloads and preserves mode on next turn.
    let shutdownCalls = 0;
    let workerBusy = true;
    const modeSnapshot = { agentMode: 'plan', initialAgentMode: 'interactive', modeBeforePlan: 'autopilot' };
    const overriddenWorker = {
      isBusy: () => workerBusy,
      syncEvictionBlockReason: () => (workerBusy ? 'busy' : 'agent-mode-overridden'),
      currentAgentModeOverride: () => modeSnapshot,
      hasPendingSessionInitialization: () => false,
      hasIsolatedSessionInitialization: () => false,
      currentSessionId: () => 'sess-plan',
      currentOccurrence: () => null,
      lastActivityTimestamp: () => Date.now(),
      shutdown: () => { shutdownCalls += 1; },
      shutdownAndWait: async () => { shutdownCalls += 1; },
      pushUserTurn: (text) => { f.pushedTurns.push({ conversationId: OWNER_PERSONAL_CONV, text }); },
      clearPendingQueue: () => [],
    };
    f.orchestrator.workers.set(OWNER_PERSONAL_CONV, { worker: overriddenWorker, lastTurnAt: Date.now() });

    const applyBusy = await f.orchestrator.handleOwnerPersonalSetupCardAction({
      conversationId: OWNER_PERSONAL_CONV,
      conversationType: 'personal',
      tenantId: TENANT_ID,
      personalIdentity: { tenantId: TENANT_ID, botAppId: SELF_BOT_ID, userId: OWNER_OID },
      actorAadId: OWNER_OID,
      actorMri: `29:${OWNER_OID}`,
      botAppId: SELF_BOT_ID,
      replyToId: 'personal-setup-card-1',
      value: {
        action: OWNER_PERSONAL_SETUP_ACTION,
        operation: 'apply',
        scopeId,
        conversationId: OWNER_PERSONAL_CONV,
        botAppId: SELF_BOT_ID,
        enableCopilotConnectors: 'true',
      },
    });
    assert.equal(applyBusy.ok, true);
    assert.equal(applyBusy.workerReload, 'deferred_busy');
    assert.equal(shutdownCalls, 0);

    // Active turn finishes, but persistent 'agent-mode-overridden' remains.
    workerBusy = false;
    await f.orchestrator.handle({
      conversationId: OWNER_PERSONAL_CONV,
      personalIdentity: { tenantId: TENANT_ID, botAppId: SELF_BOT_ID, userId: OWNER_OID },
      kind: 'personal',
      serviceUrl: SERVICE_URL,
      tenantId: TENANT_ID,
      text: 'Next turn with persistent mode override',
      provenanceSource: 'teams',
      eventSource: 'user',
      activityId: 'owner-msg-mode-override',
      actorAadId: OWNER_OID,
      actorName: 'Owner',
    });
    assert.equal(shutdownCalls, 1, 'stale worker must reload even when syncEvictionBlockReason is agent-mode-overridden');
    assert.equal(f.createdWorkerOpts.length, 1);
    assert.equal(f.createdWorkerOpts[0].copilotConnectorsEnabled, true, 'fresh worker receives enabled Connectors setting');
    assert.deepEqual(f.createdWorkerOpts[0].preservedAgentModeOverride, modeSnapshot, 'fresh worker preserves runtime mode override');
  } finally {
    f.cleanup();
  }
});

test('resolved { error } from updateOwnerTargetedCard keeps state persisted and recovers idempotently on re-click', async () => {
  const f = makeFixture({ defaultConnectorsEnabled: false, enableConfigDiscovery: true, failTargetedUpdate: 'DELIVERY_UNCERTAIN' });
  try {
    await handleActivity(
      makeBotAddedActivity({ conversationId: OWNER_PERSONAL_CONV, fromOid: OWNER_OID }),
      f.bundle,
      OWNER_OID,
      { relay: f.bundle.orchestrator.opts.relay },
    );
    const scopeId = f.conversations.configScopeId(OWNER_PERSONAL_CONV);
    const actionInput = {
      conversationId: OWNER_PERSONAL_CONV,
      conversationType: 'personal',
      tenantId: TENANT_ID,
      personalIdentity: { tenantId: TENANT_ID, botAppId: SELF_BOT_ID, userId: OWNER_OID },
      actorAadId: OWNER_OID,
      actorMri: `29:${OWNER_OID}`,
      botAppId: SELF_BOT_ID,
      replyToId: 'personal-setup-card-1',
      value: {
        action: OWNER_PERSONAL_SETUP_ACTION,
        operation: 'apply',
        scopeId,
        conversationId: OWNER_PERSONAL_CONV,
        botAppId: SELF_BOT_ID,
        enableCopilotConnectors: 'true',
      },
    };

    const first = await f.orchestrator.handleOwnerPersonalSetupCardAction(actionInput);
    assert.equal(first.ok, true);
    assert.equal(f.conversations.getEffective(OWNER_PERSONAL_CONV).ownerPersonalSetupState, 'applied');
    assert.equal(f.conversations.getEffective(OWNER_PERSONAL_CONV).copilotConnectorsEnabled, true);
    assert.equal(f.targetedUpdates.length, 1);

    // Relay update now succeeds; user re-clicks the un-updated card -> idempotent recovery updates card in place.
    f.setFailTargetedUpdate(null);
    const second = await f.orchestrator.handleOwnerPersonalSetupCardAction(actionInput);
    assert.equal(second.ok, true);
    assert.equal(second.alreadyDecided, true);
    assert.equal(f.targetedUpdates.length, 2);
    assert.match(JSON.stringify(f.targetedUpdates[1].card), /1:1 chat settings updated/i);
  } finally {
    f.cleanup();
  }
});

test('Apply selected enabling Autopilot persists strictly to Owner 1:1, skips stale mode snapshot on busy-deferred reload, and never alters bot-wide default', async () => {
  const f = makeFixture({ defaultConnectorsEnabled: true, autoEnableWorkiq: true, enableConfigDiscovery: true, agentMode: 'interactive' });
  try {
    f.conversations.upsertOnActivity({ id: GROUP_CONV, kind: 'groupChat', serviceUrl: SERVICE_URL, tenantId: TENANT_ID });

    await handleActivity(
      makeBotAddedActivity({ conversationId: OWNER_PERSONAL_CONV, fromOid: OWNER_OID }),
      f.bundle,
      OWNER_OID,
      { relay: f.bundle.orchestrator.opts.relay },
    );
    assert.equal(f.targetedSends.length, 1);
    const toggles = collectInputToggles(f.targetedSends[0].card);
    assert.deepEqual(toggles.map(t => t.id), ['enableAutopilot']);
    const scopeId = f.conversations.configScopeId(OWNER_PERSONAL_CONV);

    let shutdownCalls = 0;
    let workerBusy = true;
    const staleSnapshot = { agentMode: 'plan', initialAgentMode: 'interactive', modeBeforePlan: 'interactive' };
    const overriddenWorker = {
      isBusy: () => workerBusy,
      syncEvictionBlockReason: () => (workerBusy ? 'busy' : 'agent-mode-overridden'),
      currentAgentModeOverride: () => staleSnapshot,
      hasPendingSessionInitialization: () => false,
      hasIsolatedSessionInitialization: () => false,
      currentSessionId: () => 'sess-plan-race',
      currentOccurrence: () => null,
      lastActivityTimestamp: () => Date.now(),
      shutdown: () => { shutdownCalls += 1; },
      shutdownAndWait: async () => { shutdownCalls += 1; },
      pushUserTurn: (text) => { f.pushedTurns.push({ conversationId: OWNER_PERSONAL_CONV, text }); },
      clearPendingQueue: () => [],
    };
    f.orchestrator.workers.set(OWNER_PERSONAL_CONV, { worker: overriddenWorker, lastTurnAt: Date.now() });

    const applyRes = await f.orchestrator.handleOwnerPersonalSetupCardAction({
      conversationId: OWNER_PERSONAL_CONV,
      conversationType: 'personal',
      tenantId: TENANT_ID,
      personalIdentity: { tenantId: TENANT_ID, botAppId: SELF_BOT_ID, userId: OWNER_OID },
      actorAadId: OWNER_OID,
      actorMri: `29:${OWNER_OID}`,
      botAppId: SELF_BOT_ID,
      replyToId: 'personal-setup-card-1',
      value: {
        action: OWNER_PERSONAL_SETUP_ACTION,
        operation: 'apply',
        scopeId,
        conversationId: OWNER_PERSONAL_CONV,
        botAppId: SELF_BOT_ID,
        enableAutopilot: 'true',
      },
    });
    assert.equal(applyRes.ok, true);
    assert.equal(applyRes.workerReload, 'deferred_busy');
    assert.deepEqual(applyRes.applied, ['Autopilot mode: enabled for this 1:1 chat']);
    assert.equal(f.conversations.getEffective(OWNER_PERSONAL_CONV).agentMode, 'autopilot');
    assert.equal(f.conversations.getEffective(GROUP_CONV).agentMode, null, 'shared group chat remains untouched');
    assert.deepEqual(f.mainOverrides.getAll('default'), { enableConfigDiscovery: true, agentMode: 'interactive' });

    workerBusy = false;
    await f.orchestrator.handle({
      conversationId: OWNER_PERSONAL_CONV,
      personalIdentity: { tenantId: TENANT_ID, botAppId: SELF_BOT_ID, userId: OWNER_OID },
      kind: 'personal',
      serviceUrl: SERVICE_URL,
      tenantId: TENANT_ID,
      text: 'Next turn after enabling autopilot',
      provenanceSource: 'teams',
      eventSource: 'user',
      activityId: 'owner-msg-autopilot-after-idle',
      actorAadId: OWNER_OID,
      actorName: 'Owner',
    });
    assert.equal(shutdownCalls, 1);
    assert.equal(f.createdWorkerOpts.length, 1);
    assert.equal(f.createdWorkerOpts[0].agentMode, 'autopilot');
    assert.equal(f.createdWorkerOpts[0].preservedAgentModeOverride, undefined, 'old /plan snapshot must NOT overwrite newly persisted autopilot');
  } finally {
    f.cleanup();
  }
});

test('Owner 1:1 already overridden to autopilot does not offer enableAutopilot on the setup card', async () => {
  const f = makeFixture({ defaultConnectorsEnabled: true, autoEnableWorkiq: true, enableConfigDiscovery: true, agentMode: 'interactive' });
  try {
    f.conversations.upsertOnActivity({
      id: OWNER_PERSONAL_CONV,
      kind: 'personal',
      serviceUrl: SERVICE_URL,
      tenantId: TENANT_ID,
      personalIdentity: { tenantId: TENANT_ID, botAppId: SELF_BOT_ID, userId: OWNER_OID },
    });
    f.conversations.setAgentMode(OWNER_PERSONAL_CONV, 'autopilot');

    const res = await f.orchestrator.notifyOwnerPersonalSetupOnEnabled(OWNER_PERSONAL_CONV, 'console_enable');
    assert.equal(res.status, 'skipped');
    assert.equal(res.reason, 'all-options-enabled');
    assert.equal(f.targetedSends.length, 0);
  } finally {
    f.cleanup();
  }
});

test('shutdownWorkerDetailed clears preservedPersonalSetupModeOverrides and deferred reload even when no worker is loaded', async () => {
  const f = makeFixture({ defaultConnectorsEnabled: false, autoEnableWorkiq: true, enableConfigDiscovery: true, agentMode: 'interactive' });
  try {
    await handleActivity(
      makeBotAddedActivity({ conversationId: OWNER_PERSONAL_CONV, fromOid: OWNER_OID }),
      f.bundle,
      OWNER_OID,
      { relay: f.bundle.orchestrator.opts.relay },
    );
    const scopeId = f.conversations.configScopeId(OWNER_PERSONAL_CONV);

    const modeSnapshot = { agentMode: 'plan', initialAgentMode: 'interactive', modeBeforePlan: 'interactive' };
    f.orchestrator.workers.set(OWNER_PERSONAL_CONV, {
      worker: {
        isBusy: () => false,
        syncEvictionBlockReason: () => 'agent-mode-overridden',
        currentAgentModeOverride: () => modeSnapshot,
        hasPendingSessionInitialization: () => false,
        hasIsolatedSessionInitialization: () => false,
        currentSessionId: () => 'sess-1',
        currentOccurrence: () => null,
        lastActivityTimestamp: () => Date.now(),
        shutdown: () => {},
        shutdownAndWait: async () => {},
      },
      lastTurnAt: Date.now(),
    });
    const applied = await f.orchestrator.handleOwnerPersonalSetupCardAction({
      conversationId: OWNER_PERSONAL_CONV,
      conversationType: 'personal',
      tenantId: TENANT_ID,
      personalIdentity: { tenantId: TENANT_ID, botAppId: SELF_BOT_ID, userId: OWNER_OID },
      actorAadId: OWNER_OID,
      actorMri: `29:${OWNER_OID}`,
      botAppId: SELF_BOT_ID,
      replyToId: 'personal-setup-card-1',
      value: {
        action: OWNER_PERSONAL_SETUP_ACTION,
        operation: 'apply',
        scopeId,
        conversationId: OWNER_PERSONAL_CONV,
        botAppId: SELF_BOT_ID,
        enableCopilotConnectors: 'true',
      },
    });
    assert.equal(applied.workerReload, 'reloaded');
    assert.equal(f.orchestrator.workers.has(OWNER_PERSONAL_CONV), false);

    f.conversations.setAgentMode(OWNER_PERSONAL_CONV, 'autopilot');
    const restartRes = await f.orchestrator.shutdownWorkerDetailed(OWNER_PERSONAL_CONV);
    assert.equal(restartRes.hadRunningWorker, false);

    await f.orchestrator.handle({
      conversationId: OWNER_PERSONAL_CONV,
      personalIdentity: { tenantId: TENANT_ID, botAppId: SELF_BOT_ID, userId: OWNER_OID },
      kind: 'personal',
      serviceUrl: SERVICE_URL,
      tenantId: TENANT_ID,
      text: 'Hello after Console Save & Restart',
      provenanceSource: 'teams',
      eventSource: 'user',
      activityId: 'owner-msg-console-restart',
      actorAadId: OWNER_OID,
      actorName: 'Owner',
    });
    assert.equal(f.createdWorkerOpts.length, 1);
    assert.equal(f.createdWorkerOpts[0].agentMode, 'autopilot');
    assert.equal(f.createdWorkerOpts[0].preservedAgentModeOverride, undefined);
  } finally {
    f.cleanup();
  }
});

test('slash-command path (runTeamsCommand) flushes deferred reload without preserving stale mode when Autopilot was applied', async () => {
  const f = makeFixture({ defaultConnectorsEnabled: true, autoEnableWorkiq: true, enableConfigDiscovery: true, agentMode: 'interactive' });
  try {
    await handleActivity(
      makeBotAddedActivity({ conversationId: OWNER_PERSONAL_CONV, fromOid: OWNER_OID }),
      f.bundle,
      OWNER_OID,
      { relay: f.bundle.orchestrator.opts.relay },
    );
    f.bundle.sessions.upsert(OWNER_PERSONAL_CONV, 'sess-cmd-1');
    const scopeId = f.conversations.configScopeId(OWNER_PERSONAL_CONV);

    let workerBusy = true;
    let shutdownCalls = 0;
    const staleSnapshot = { agentMode: 'plan', initialAgentMode: 'interactive', modeBeforePlan: 'interactive' };
    f.orchestrator.workers.set(OWNER_PERSONAL_CONV, {
      worker: {
        isBusy: () => workerBusy,
        syncEvictionBlockReason: () => (workerBusy ? 'busy' : 'agent-mode-overridden'),
        currentAgentModeOverride: () => staleSnapshot,
        hasPendingSessionInitialization: () => false,
        hasIsolatedSessionInitialization: () => false,
        currentSessionId: () => 'sess-cmd-1',
        currentOccurrence: () => null,
        lastActivityTimestamp: () => Date.now(),
        shutdown: () => { shutdownCalls += 1; },
        shutdownAndWait: async () => { shutdownCalls += 1; },
      },
      lastTurnAt: Date.now(),
    });

    const applyRes = await f.orchestrator.handleOwnerPersonalSetupCardAction({
      conversationId: OWNER_PERSONAL_CONV,
      conversationType: 'personal',
      tenantId: TENANT_ID,
      personalIdentity: { tenantId: TENANT_ID, botAppId: SELF_BOT_ID, userId: OWNER_OID },
      actorAadId: OWNER_OID,
      actorMri: `29:${OWNER_OID}`,
      botAppId: SELF_BOT_ID,
      replyToId: 'personal-setup-card-1',
      value: {
        action: OWNER_PERSONAL_SETUP_ACTION,
        operation: 'apply',
        scopeId,
        conversationId: OWNER_PERSONAL_CONV,
        botAppId: SELF_BOT_ID,
        enableAutopilot: 'true',
      },
    });
    assert.equal(applyRes.workerReload, 'deferred_busy');

    const spawned = [];
    f.orchestrator.opts.createWorker = (workerOpts) => {
      spawned.push(workerOpts);
      return {
        warmUp: async () => {},
        runCommand: async () => ({ ok: true, text: 'ok' }),
        isBusy: () => false,
        hasLiveSession: () => true,
        currentSessionId: () => 'sess-cmd-1',
        shutdown: () => {},
        shutdownAndWait: async () => {},
      };
    };

    workerBusy = false;
    const cmdRes = await f.orchestrator.runTeamsCommand(
      OWNER_PERSONAL_CONV,
      'context',
      '',
      { actorOid: OWNER_OID, source: 'teams' },
    );
    assert.equal(cmdRes.ok, true);
    assert.equal(shutdownCalls, 1);
    assert.equal(spawned.length, 1);
    assert.equal(spawned[0].agentMode, 'autopilot');
    assert.equal(spawned[0].preservedAgentModeOverride, undefined);
  } finally {
    f.cleanup();
  }
});
