// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, mkdirSync, writeFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { openDb, migrate } from '../dist/db.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { SessionsRepo } from '../dist/repo/sessions.js';
import { EventsRepo } from '../dist/repo/events.js';
import { PendingEventsRepo } from '../dist/repo/pending-events.js';
import { BotMessagesRepo } from '../dist/repo/bot-messages.js';
import { ConversationMembersRepo } from '../dist/repo/conversation-members.js';
import { GlobalUsersRepo } from '../dist/repo/global-users.js';
import { MainAgentOverridesRepo } from '../dist/repo/main-agent-overrides.js';
import { SchedulesRepo } from '../dist/schedule/repo.js';
import { MessageChecks } from '../dist/agent/message-checks.js';
import { ExternalToolPolicy } from '../dist/agent/external-tool-gate.js';
import { Orchestrator } from '../dist/agent/orchestrator.js';
import { resolveWorkingHoursConfig } from '../dist/config.js';
import {
  GUARDRAIL_SETUP_ACTION,
  GUARDRAIL_SETUP_RELAY_CAP,
  MAX_INTRO_MESSAGE_LENGTH,
  OWNER_TARGETED_CARDS_RELAY_CAP,
  buildDefaultIntroMessage,
  buildGuardrailSetupCard,
  buildSpaceIntroActivity,
  resolveIntroMessageText,
} from '../dist/agent/guardrail-setup-card.js';

const OWNER_OID = '11111111-1111-4111-8111-111111111111';
const OTHER_OID = '22222222-2222-4222-8222-222222222222';
const SELF_BOT_ID = '33333333-3333-4333-8333-333333333333';
const TENANT_ID = '55555555-5555-4555-8555-555555555555';
const CHANNEL_ROOT = '19:new-channel@thread.tacv2';
const CHANNEL_THREAD_1 = `${CHANNEL_ROOT};messageid=1700000001000`;
const CHANNEL_THREAD_2 = `${CHANNEL_ROOT};messageid=1700000002000`;
const CHANNEL_THREAD_3 = `${CHANNEL_ROOT};messageid=1700000003000`;
const SERVICE_URL = 'https://smba.trafficmanager.net/teams/';

function makeFixture(opts = {}) {
  const dir = mkdtempSync(join(tmpdir(), 'twinx-guardrail-agent-mode-'));
  const agentsDir = join(dir, 'agents');
  mkdirSync(join(agentsDir, 'main'), { recursive: true });
  mkdirSync(join(agentsDir, 'parts'), { recursive: true });
  writeFileSync(
    join(agentsDir, 'main', 'default.md'),
    `---\ndisplayName: Twin\nmodel: test\nagentMode: ${opts.defaultAgentMode ?? 'interactive'}\n---\nYou are Twin.\n`,
  );

  const db = openDb(join(dir, 'twin.db'));
  migrate(db);
  const conversations = new ConversationsRepo(db);
  const sessions = new SessionsRepo(db);
  const events = new EventsRepo(db);
  const pendingEvents = new PendingEventsRepo(db);
  const botMessages = new BotMessagesRepo(db);
  const members = new ConversationMembersRepo(db);
  const users = new GlobalUsersRepo(db);
  users.setAllowed({ userId: OTHER_OID, allowed: true, displayName: 'Alice' });
  const mainOverrides = new MainAgentOverridesRepo(db);
  if (opts.defaultAgentMode) {
    mainOverrides.replaceAll('default', { agentMode: opts.defaultAgentMode });
  }
  const schedules = new SchedulesRepo(db);
  const messageChecks = new MessageChecks(events, { mode: 'off' }, undefined, async () => {});
  const externalToolPolicy = new ExternalToolPolicy(join(dir, 'external-tool-policy.json'));
  if (opts.externalToolPolicyEnabled) {
    externalToolPolicy.set('none', undefined, true);
  }

  const targetedSends = [];
  const targetedUpdates = [];
  const sentActivities = [];
  let cardSeq = 0;
  const caps = new Set([OWNER_TARGETED_CARDS_RELAY_CAP, GUARDRAIL_SETUP_RELAY_CAP]);
  const relayStub = {
    isConnected: () => true,
    hasRelayCapability: (cap) => caps.has(cap),
    sendActivity: async (req) => {
      sentActivities.push(req);
      if (opts.onSendActivity) return opts.onSendActivity(req);
      return { messageId: `msg-${sentActivities.length}` };
    },
    updateActivity: async (req) => ({ messageId: req.messageId }),
    deleteActivity: async (req) => ({ messageId: req.messageId }),
    reactActivity: async () => ({}),
    sendOwnerTargetedCard: async (req) => {
      targetedSends.push(req);
      return { messageId: `targeted-card-${++cardSeq}` };
    },
    updateOwnerTargetedCard: async (req) => {
      targetedUpdates.push(req);
      if (opts.onTargetedUpdate) return opts.onTargetedUpdate(req);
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
      relayPortalUrl: 'https://relay.example.test/portal',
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
    messageChecks,
    externalToolPolicy,
    riskProtection: { enabled: false, threshold: 30 },
    workingHours: resolveWorkingHoursConfig({ enabled: false }),
    sandboxOverride: opts.sandboxOverride ?? { enabled: false },
    guardrailSetupPromptEnabled: true,
    guardrailSetupNow: () => Date.parse('2026-12-07T06:00:00.000Z'),
    ...(opts.botDisplayName ? { mentionCompose: { displayName: opts.botDisplayName } } : {}),
    relay: relayStub,
    output: relayStub,
    createWorker: () => ({
      pushUserTurn: () => {},
      currentActor: () => undefined,
      currentOccurrence: () => undefined,
      hasLiveSession: () => false,
      currentSessionId: () => undefined,
      isBusy: () => false,
      isTurnInFlight: () => false,
      clearPendingQueue: () => [],
      shutdown: () => {},
      shutdownAndWait: async () => {},
    }),
  });

  return {
    conversations,
    mainOverrides,
    orchestrator,
    targetedSends,
    targetedUpdates,
    sentActivities,
    cleanup: () => {
      orchestrator.shutdownAllWorkers();
      db.close();
      rmSync(dir, { recursive: true, force: true });
    },
  };
}

test('Guardrail Setup Card renders collapsed Advanced Agent mode selector (inherit/interactive/autopilot only, no Plan, no Recommended on Autopilot, non-owner risk notice, no Connectors)', async (t) => {
  const f = makeFixture({ defaultAgentMode: 'interactive' });
  t.after(() => f.cleanup());

  await f.orchestrator.handle({
    conversationId: CHANNEL_THREAD_1,
    serviceUrl: SERVICE_URL,
    tenantId: TENANT_ID,
    kind: 'channel',
    text: 'hello bot',
    provenanceSource: 'teams',
    eventSource: 'user',
    botMentioned: true,
    actorAadId: OTHER_OID,
    actorName: 'Alice',
    activityId: 'adv-mode-card-1',
  });
  assert.equal(f.targetedSends.length, 1);
  const card = f.targetedSends[0].card;
  const cardJson = JSON.stringify(card);
  assert.ok(Buffer.byteLength(cardJson) < 8_000, `card must stay under 8 KB (got ${Buffer.byteLength(cardJson)})`);

  const spaceContainer = card.body.find(item => item.type === 'Container' && Array.isArray(item.items)
    && item.items.some(child => child.id === 'agentModeAdvanced'));
  assert.ok(spaceContainer);
  const toggleActionSet = spaceContainer.items.find(item => item.type === 'ActionSet'
    && Array.isArray(item.actions)
    && item.actions.some(a => a.type === 'Action.ToggleVisibility'));
  assert.ok(toggleActionSet);
  assert.equal(toggleActionSet.actions[0].title, 'Advanced: Agent mode (optional)');
  assert.deepEqual(toggleActionSet.actions[0].targetElements, ['agentModeAdvanced']);

  const advContainer = spaceContainer.items.find(item => item.id === 'agentModeAdvanced');
  assert.equal(advContainer.isVisible, false);

  const choiceSet = advContainer.items.find(item => item.id === 'agentModeChoice');
  assert.ok(choiceSet);
  assert.equal(choiceSet.value, 'inherit');
  assert.deepEqual(choiceSet.choices.map(c => c.value), ['inherit', 'interactive', 'autopilot']);
  assert.equal(choiceSet.choices[0].title, 'Inherit bot default (Interactive)');
  assert.doesNotMatch(choiceSet.choices[2].title, /recommended/i);

  const riskNote = advContainer.items.find(item => item.type === 'TextBlock');
  assert.ok(riskNote);
  assert.match(riskNote.text, /non-owners/i);
  assert.match(riskNote.text, /autonomous/i);
  assert.match(riskNote.text, /External Tool Policy/i);
  assert.doesNotMatch(cardJson, /copilotConnectors/i);
  assert.match(cardJson, /workiqAccess/);

  for (const badMode of ['plan', 'shell']) {
    const res = await f.orchestrator.handleGuardrailSetupCardAction({
      conversationId: CHANNEL_THREAD_1,
      conversationType: 'channel',
      tenantId: TENANT_ID,
      actorAadId: OWNER_OID,
      actorMri: `29:${OWNER_OID}`,
      botAppId: SELF_BOT_ID,
      replyToId: 'targeted-card-1',
      value: {
        action: GUARDRAIL_SETUP_ACTION,
        operation: 'apply',
        scopeId: CHANNEL_ROOT,
        conversationId: CHANNEL_THREAD_1,
        botAppId: SELF_BOT_ID,
        agentModeChoice: badMode,
      },
    });
    assert.equal(res.ok, false);
    assert.equal(res.code, 'INVALID_PAYLOAD');
  }
  assert.equal(f.conversations.getEffective(CHANNEL_ROOT).agentMode, null);

  const inheritRes = await f.orchestrator.handleGuardrailSetupCardAction({
    conversationId: CHANNEL_THREAD_1,
    conversationType: 'channel',
    tenantId: TENANT_ID,
    actorAadId: OWNER_OID,
    actorMri: `29:${OWNER_OID}`,
    botAppId: SELF_BOT_ID,
    replyToId: 'targeted-card-1',
    value: {
      action: GUARDRAIL_SETUP_ACTION,
      operation: 'apply',
      scopeId: CHANNEL_ROOT,
      conversationId: CHANNEL_THREAD_1,
      botAppId: SELF_BOT_ID,
      agentModeChoice: 'inherit',
    },
  });
  assert.equal(inheritRes.ok, true);
  assert.equal(f.conversations.getEffective(CHANNEL_ROOT).agentMode, null);
  assert.deepEqual(f.mainOverrides.getAll('default'), { agentMode: 'interactive' });
});

test('Scope reload continues across siblings and queues failed worker for deferred retry when first worker detach rejects', async (t) => {
  const f = makeFixture({ defaultAgentMode: 'autopilot', externalToolPolicyEnabled: true });
  t.after(() => f.cleanup());

  f.conversations.upsertOnActivity({ id: CHANNEL_THREAD_1, kind: 'channel', serviceUrl: SERVICE_URL, tenantId: TENANT_ID });
  f.conversations.upsertOnActivity({ id: CHANNEL_THREAD_2, kind: 'channel', serviceUrl: SERVICE_URL, tenantId: TENANT_ID });
  f.conversations.upsertOnActivity({ id: CHANNEL_THREAD_3, kind: 'channel', serviceUrl: SERVICE_URL, tenantId: TENANT_ID });
  f.conversations.setEnabled(CHANNEL_ROOT, true);

  await f.orchestrator.handle({
    conversationId: CHANNEL_THREAD_1,
    serviceUrl: SERVICE_URL,
    tenantId: TENANT_ID,
    kind: 'channel',
    text: 'hello channel',
    provenanceSource: 'teams',
    eventSource: 'user',
    botMentioned: true,
    actorAadId: OTHER_OID,
    actorName: 'Alice',
    activityId: 'chan-partial-fail-trigger',
  });
  assert.equal(f.targetedSends.length, 1);

  const stalePlanSnapshot = { agentMode: 'plan', initialAgentMode: 'autopilot', modeBeforePlan: 'autopilot' };
  let failThread1Shutdown = true;
  let thread1PendingInit = false;
  let thread1ShutdownAttempts = 0;
  let thread2Shutdowns = 0;
  let thread3Shutdowns = 0;
  let thread3Busy = true;

  const failingFirstWorker = {
    isBusy: () => false,
    syncEvictionBlockReason: () => null,
    currentAgentModeOverride: () => stalePlanSnapshot,
    hasPendingSessionInitialization: () => thread1PendingInit,
    hasIsolatedSessionInitialization: () => false,
    currentSessionId: () => 'sess-fail-1',
    currentOccurrence: () => null,
    lastActivityTimestamp: () => Date.now(),
    shutdown: () => {},
    shutdownAndWait: async () => {
      thread1ShutdownAttempts += 1;
      if (failThread1Shutdown) {
        thread1PendingInit = true;
        throw new Error('transient detach failure');
      }
    },
    pushUserTurn: () => {},
    clearPendingQueue: () => [],
  };
  const idleSecondWorker = {
    isBusy: () => false,
    syncEvictionBlockReason: () => 'agent-mode-overridden',
    currentAgentModeOverride: () => stalePlanSnapshot,
    hasPendingSessionInitialization: () => false,
    hasIsolatedSessionInitialization: () => false,
    currentSessionId: () => 'sess-sibling-2',
    currentOccurrence: () => null,
    lastActivityTimestamp: () => Date.now(),
    shutdown: () => { thread2Shutdowns += 1; },
    shutdownAndWait: async () => { thread2Shutdowns += 1; },
    pushUserTurn: () => {},
    clearPendingQueue: () => [],
  };
  const busyThirdWorker = {
    isBusy: () => thread3Busy,
    syncEvictionBlockReason: () => (thread3Busy ? 'busy' : 'agent-mode-overridden'),
    currentAgentModeOverride: () => stalePlanSnapshot,
    hasPendingSessionInitialization: () => false,
    hasIsolatedSessionInitialization: () => false,
    currentSessionId: () => 'sess-sibling-3',
    currentOccurrence: () => null,
    lastActivityTimestamp: () => Date.now(),
    shutdown: () => { thread3Shutdowns += 1; },
    shutdownAndWait: async () => { thread3Shutdowns += 1; },
    pushUserTurn: () => {},
    clearPendingQueue: () => [],
  };

  f.orchestrator.workers.set(CHANNEL_THREAD_1, { worker: failingFirstWorker, lastTurnAt: Date.now() });
  f.orchestrator.workers.set(CHANNEL_THREAD_2, { worker: idleSecondWorker, lastTurnAt: Date.now() });
  f.orchestrator.workers.set(CHANNEL_THREAD_3, { worker: busyThirdWorker, lastTurnAt: Date.now() });

  const applyRes = await f.orchestrator.handleGuardrailSetupCardAction({
    conversationId: CHANNEL_THREAD_1,
    conversationType: 'channel',
    tenantId: TENANT_ID,
    actorAadId: OWNER_OID,
    actorMri: `29:${OWNER_OID}`,
    botAppId: SELF_BOT_ID,
    replyToId: 'targeted-card-1',
    value: {
      action: GUARDRAIL_SETUP_ACTION,
      operation: 'apply',
      scopeId: CHANNEL_ROOT,
      conversationId: CHANNEL_THREAD_1,
      botAppId: SELF_BOT_ID,
      agentModeChoice: 'interactive',
    },
  });
  assert.equal(applyRes.ok, true);
  assert.equal(f.conversations.getEffective(CHANNEL_ROOT).agentMode, 'interactive');
  assert.ok(applyRes.applied.some(line => /Agent mode: Interactive \(this channel; reload queued for next idle turn\)/.test(line)));

  assert.equal(thread1ShutdownAttempts, 1);
  assert.equal(f.orchestrator.workers.get(CHANNEL_THREAD_1)?.worker, failingFirstWorker);
  assert.deepEqual(f.orchestrator.deferredPersonalSetupReloadWorkers.get(CHANNEL_THREAD_1), { preserveMode: false });
  assert.equal(thread2Shutdowns, 1);
  assert.equal(f.orchestrator.workers.has(CHANNEL_THREAD_2), false);
  assert.equal(f.orchestrator.preservedPersonalSetupModeOverrides.has(CHANNEL_THREAD_2), false);
  assert.equal(thread3Shutdowns, 0);
  assert.deepEqual(f.orchestrator.deferredPersonalSetupReloadWorkers.get(CHANNEL_THREAD_3), { preserveMode: false });

  const spawned = [];
  f.orchestrator.opts.createWorker = (workerOpts) => {
    spawned.push(workerOpts);
    return {
      pushUserTurn: () => {},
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
  };

  failThread1Shutdown = false;
  thread1PendingInit = false;
  thread3Busy = false;

  for (const [idx, threadId] of [[1, CHANNEL_THREAD_1], [2, CHANNEL_THREAD_2], [3, CHANNEL_THREAD_3]]) {
    await f.orchestrator.handle({
      conversationId: threadId,
      serviceUrl: SERVICE_URL,
      tenantId: TENANT_ID,
      kind: 'channel',
      text: `next turn on thread ${idx}`,
      provenanceSource: 'teams',
      eventSource: 'user',
      botMentioned: true,
      actorAadId: OWNER_OID,
      actorName: 'Owner',
      activityId: `chan-partial-fail-next-${idx}`,
    });
  }

  assert.equal(thread1ShutdownAttempts, 2);
  assert.equal(thread3Shutdowns, 1);
  for (const threadId of [CHANNEL_THREAD_1, CHANNEL_THREAD_2, CHANNEL_THREAD_3]) {
    const s = spawned.find(w => w.conversationId === threadId);
    assert.equal(s?.agentMode, 'interactive');
    assert.equal(s?.preservedAgentModeOverride, undefined);
  }
});

test('Stale Guardrail Setup Card preserves newer Console Agent mode when unchanged and refreshes on explicit conflict', async (t) => {
  // Scenario A: bot default is autopilot; card renders with initial 'inherit'; Owner tightens channel to
  // 'interactive' in Console; Owner later submits the stale card with unchanged agentModeChoice='inherit'.
  const unchanged = makeFixture({ defaultAgentMode: 'autopilot', externalToolPolicyEnabled: true });
  t.after(() => unchanged.cleanup());

  await unchanged.orchestrator.handle({
    conversationId: CHANNEL_THREAD_1,
    serviceUrl: SERVICE_URL,
    tenantId: TENANT_ID,
    kind: 'channel',
    text: 'hello bot',
    provenanceSource: 'teams',
    eventSource: 'user',
    botMentioned: true,
    actorAadId: OTHER_OID,
    actorName: 'Alice',
    activityId: 'stale-unchanged-1',
  });
  assert.equal(unchanged.targetedSends.length, 1);

  // Owner updates Agent mode in Console AFTER card was sent, and a worker is loaded.
  unchanged.conversations.setAgentMode(CHANNEL_ROOT, 'interactive');
  let reloadCalls = 0;
  unchanged.orchestrator.workers.set(CHANNEL_THREAD_1, {
    worker: {
      isBusy: () => false,
      syncEvictionBlockReason: () => null,
      hasPendingSessionInitialization: () => false,
      hasIsolatedSessionInitialization: () => false,
      currentSessionId: () => 'sess-console-interactive',
      currentOccurrence: () => null,
      lastActivityTimestamp: () => Date.now(),
      shutdown: () => { reloadCalls += 1; },
      shutdownAndWait: async () => { reloadCalls += 1; },
      pushUserTurn: () => {},
      clearPendingQueue: () => [],
    },
    lastTurnAt: Date.now(),
  });

  const applyUnchanged = await unchanged.orchestrator.handleGuardrailSetupCardAction({
    conversationId: CHANNEL_THREAD_1,
    conversationType: 'channel',
    tenantId: TENANT_ID,
    actorAadId: OWNER_OID,
    actorMri: `29:${OWNER_OID}`,
    botAppId: SELF_BOT_ID,
    replyToId: 'targeted-card-1',
    value: {
      action: GUARDRAIL_SETUP_ACTION,
      operation: 'apply',
      scopeId: CHANNEL_ROOT,
      conversationId: CHANNEL_THREAD_1,
      botAppId: SELF_BOT_ID,
      aiReplyCheck: 'per-conv',
      agentModeChoice: 'inherit',
    },
  });
  assert.equal(applyUnchanged.ok, true);
  assert.equal(unchanged.conversations.getEffective(CHANNEL_ROOT).agentMode, 'interactive', 'newer Console interactive override MUST be preserved');
  assert.equal(reloadCalls, 0, 'no spurious reload when Agent mode was unchanged on card');
  assert.ok(!applyUnchanged.applied.some(line => /Agent mode:/i.test(line)));

  // Scenario B: card renders with initial 'inherit'; Owner sets 'interactive' in Console; Owner explicitly submits
  // conflicting 'autopilot' on the stale card -> rejected with STALE_AGENT_MODE, no guardrail mutated, card refreshed.
  const conflict = makeFixture({ defaultAgentMode: 'autopilot', externalToolPolicyEnabled: true });
  t.after(() => conflict.cleanup());

  await conflict.orchestrator.handle({
    conversationId: CHANNEL_THREAD_1,
    serviceUrl: SERVICE_URL,
    tenantId: TENANT_ID,
    kind: 'channel',
    text: 'hello bot',
    provenanceSource: 'teams',
    eventSource: 'user',
    botMentioned: true,
    actorAadId: OTHER_OID,
    actorName: 'Alice',
    activityId: 'stale-conflict-1',
  });
  assert.equal(conflict.targetedSends.length, 1);

  conflict.conversations.setAgentMode(CHANNEL_ROOT, 'interactive');
  const conflictRes = await conflict.orchestrator.handleGuardrailSetupCardAction({
    conversationId: CHANNEL_THREAD_1,
    conversationType: 'channel',
    tenantId: TENANT_ID,
    actorAadId: OWNER_OID,
    actorMri: `29:${OWNER_OID}`,
    botAppId: SELF_BOT_ID,
    replyToId: 'targeted-card-1',
    value: {
      action: GUARDRAIL_SETUP_ACTION,
      operation: 'apply',
      scopeId: CHANNEL_ROOT,
      conversationId: CHANNEL_THREAD_1,
      botAppId: SELF_BOT_ID,
      aiReplyCheck: 'per-conv',
      agentModeChoice: 'autopilot',
    },
  });
  assert.equal(conflictRes.ok, false);
  assert.equal(conflictRes.code, 'STALE_AGENT_MODE');
  assert.equal(conflict.conversations.getEffective(CHANNEL_ROOT).agentMode, 'interactive', 'conflicting stale submit must NOT overwrite Console mode');
  assert.equal(conflict.conversations.getEffective(CHANNEL_ROOT).guardrailReviewState, 'pending', 'chat stays pending until refreshed submit');
  assert.equal(conflict.conversations.getEffective(CHANNEL_ROOT).outboundRaiEnabled, false, 'no guardrail mutated before conflict check');
  assert.equal(conflict.targetedUpdates.length, 1);
  assert.match(JSON.stringify(conflict.targetedUpdates[0].card), /Agent mode was updated in Console/);
  assert.match(JSON.stringify(conflict.targetedUpdates[0].card), /"id":"agentModeChoice"[^}]*"value":"interactive"/);

  // After reviewing the refreshed card (snapshot now 'interactive'), explicitly submitting 'autopilot' succeeds.
  const retryRes = await conflict.orchestrator.handleGuardrailSetupCardAction({
    conversationId: CHANNEL_THREAD_1,
    conversationType: 'channel',
    tenantId: TENANT_ID,
    actorAadId: OWNER_OID,
    actorMri: `29:${OWNER_OID}`,
    botAppId: SELF_BOT_ID,
    replyToId: 'targeted-card-1',
    value: {
      action: GUARDRAIL_SETUP_ACTION,
      operation: 'apply',
      scopeId: CHANNEL_ROOT,
      conversationId: CHANNEL_THREAD_1,
      botAppId: SELF_BOT_ID,
      agentModeChoice: 'autopilot',
    },
  });
  assert.equal(retryRes.ok, true);
  assert.equal(conflict.conversations.getEffective(CHANNEL_ROOT).agentMode, 'autopilot');
});

test('Failed card refresh (returned error or thrown exception) preserves original Agent mode snapshot so old-card retry never overwrites Console', async (t) => {
  for (const mode of ['returned-error', 'thrown-exception']) {
    let failRefresh = true;
    const f = makeFixture({
      defaultAgentMode: 'autopilot',
      externalToolPolicyEnabled: true,
      onTargetedUpdate: async (req) => {
        if (failRefresh) {
          if (mode === 'returned-error') {
            return { error: { code: 'UPDATE_FAILED', message: 'transient update error' } };
          }
          throw new Error('transient network throw');
        }
        return { messageId: req.messageId };
      },
    });
    t.after(() => f.cleanup());

    await f.orchestrator.handle({
      conversationId: CHANNEL_THREAD_1,
      serviceUrl: SERVICE_URL,
      tenantId: TENANT_ID,
      kind: 'channel',
      text: 'hello bot',
      provenanceSource: 'teams',
      eventSource: 'user',
      botMentioned: true,
      actorAadId: OTHER_OID,
      actorName: 'Alice',
      activityId: `refresh-fail-${mode}-1`,
    });
    assert.equal(f.targetedSends.length, 1);

    // Owner tightens channel to 'interactive' in Console AFTER card was sent.
    f.conversations.setAgentMode(CHANNEL_ROOT, 'interactive');

    // Submit invalid credit limit on the old card while in-place refresh fails (error return or throw).
    const badCreditRes = await f.orchestrator.handleGuardrailSetupCardAction({
      conversationId: CHANNEL_THREAD_1,
      conversationType: 'channel',
      tenantId: TENANT_ID,
      actorAadId: OWNER_OID,
      actorMri: `29:${OWNER_OID}`,
      botAppId: SELF_BOT_ID,
      replyToId: 'targeted-card-1',
      value: {
        action: GUARDRAIL_SETUP_ACTION,
        operation: 'apply',
        scopeId: CHANNEL_ROOT,
        conversationId: CHANNEL_THREAD_1,
        botAppId: SELF_BOT_ID,
        creditLimitCustom: 'not-a-number',
        agentModeChoice: 'inherit',
      },
    });
    assert.equal(badCreditRes.ok, false);
    assert.equal(badCreditRes.code, 'INVALID_CREDIT_LIMIT');

    // Persisted snapshot MUST still be 'inherit' because the card was NOT refreshed!
    const storedAfterFail = JSON.parse(f.conversations.getEffective(CHANNEL_ROOT).guardrailReviewCardJson);
    assert.equal(storedAfterFail.cards[0].initialAgentModeChoice, 'inherit', `${mode}: snapshot must stay 'inherit' when refresh fails`);

    // Owner fixes only the credit limit on the unrefreshed old card (which still submits 'inherit') and retries.
    failRefresh = false;
    const retryRes = await f.orchestrator.handleGuardrailSetupCardAction({
      conversationId: CHANNEL_THREAD_1,
      conversationType: 'channel',
      tenantId: TENANT_ID,
      actorAadId: OWNER_OID,
      actorMri: `29:${OWNER_OID}`,
      botAppId: SELF_BOT_ID,
      replyToId: 'targeted-card-1',
      value: {
        action: GUARDRAIL_SETUP_ACTION,
        operation: 'apply',
        scopeId: CHANNEL_ROOT,
        conversationId: CHANNEL_THREAD_1,
        botAppId: SELF_BOT_ID,
        creditLimitCustom: '50000',
        agentModeChoice: 'inherit',
      },
    });
    assert.equal(retryRes.ok, true);
    assert.equal(
      f.conversations.getEffective(CHANNEL_ROOT).agentMode,
      'interactive',
      `${mode}: retrying unrefreshed card must preserve newer Console 'interactive' override`,
    );
    assert.ok(!retryRes.applied.some(line => /Agent mode:/i.test(line)));
  }
});

test('guardrail setup card intro toggle defaults unchecked, validates custom text, preserves draft on error, and posts once on opt-in Apply', async t => {
  // 1. Card defaults & helper validation
  const card = buildGuardrailSetupCard({
    scopeId: CHANNEL_ROOT,
    deliveryConversationId: CHANNEL_THREAD_1,
    botAppId: SELF_BOT_ID,
    conversationKind: 'channel',
    conversationLabel: 'Team / General',
    unconfigured: ['externalCreditLimit'],
    workiqEnabled: false,
    botDisplayName: 'Twin Dev',
    hostTimeZone: 'UTC',
  });
  const cardJson = JSON.stringify(card);
  assert.match(cardJson, /"id":"sendIntroMessage"/);
  assert.match(cardJson, /"id":"introMessageEditor","isVisible":false/);
  const defaultIntro = buildDefaultIntroMessage({ botDisplayName: 'Twin Dev', conversationKind: 'channel' });
  assert.match(defaultIntro, /Twin Dev.*@mention Twin Dev.*@ Twin Dev/);
  assert.deepEqual(resolveIntroMessageText('   ', { botDisplayName: 'Twin Dev', conversationKind: 'channel' }), { ok: true, text: defaultIntro });
  assert.equal(resolveIntroMessageText('bad\x07bell', { botDisplayName: 'Twin Dev', conversationKind: 'channel' }).ok, false);
  assert.equal(resolveIntroMessageText('x'.repeat(MAX_INTRO_MESSAGE_LENGTH + 1), { botDisplayName: 'Twin Dev', conversationKind: 'channel' }).ok, false);

  const introActivity = buildSpaceIntroActivity({
    text: 'Welcome!',
    botAppId: SELF_BOT_ID,
    botDisplayName: 'Twin Dev',
  });
  assert.equal(introActivity.textFormat, 'plain');
  assert.equal(introActivity.text, 'Welcome!');
  assert.equal(introActivity.suggestedActions?.actions?.length, 1);
  assert.equal(introActivity.suggestedActions.actions[0].title, '@ Twin Dev');

  // 2. Opt-in Apply with invalid intro preserves draft selections without mutating guardrails, then succeeds and posts once.
  const f = makeFixture({ botDisplayName: 'Twin Dev' });
  t.after(() => f.cleanup());
  await f.orchestrator.handle({
    conversationId: CHANNEL_THREAD_1,
    serviceUrl: SERVICE_URL,
    tenantId: TENANT_ID,
    kind: 'channel',
    text: 'hello bot',
    provenanceSource: 'teams',
    eventSource: 'user',
    botMentioned: true,
    actorAadId: OTHER_OID,
    actorName: 'Alice',
    activityId: 'intro-flow-1',
  });
  const initialSentCount = f.sentActivities.length;

  const invalidIntro = await f.orchestrator.handleGuardrailSetupCardAction({
    conversationId: CHANNEL_THREAD_1,
    conversationType: 'channel',
    tenantId: TENANT_ID,
    actorAadId: OWNER_OID,
    actorMri: `29:${OWNER_OID}`,
    botAppId: SELF_BOT_ID,
    replyToId: 'targeted-card-1',
    value: {
      action: GUARDRAIL_SETUP_ACTION,
      operation: 'apply',
      scopeId: CHANNEL_ROOT,
      conversationId: CHANNEL_THREAD_1,
      botAppId: SELF_BOT_ID,
      workiqAccess: 'on',
      creditLimitCustom: '75000',
      sendIntroMessage: 'true',
      introMessageText: 'a'.repeat(MAX_INTRO_MESSAGE_LENGTH + 5),
    },
  });
  assert.equal(invalidIntro.ok, false);
  assert.equal(invalidIntro.code, 'INVALID_INTRO_MESSAGE');
  assert.equal(f.sentActivities.length, initialSentCount, 'invalid intro must not post');
  const refreshedCardJson = JSON.stringify(f.targetedUpdates.at(-1).card);
  assert.match(refreshedCardJson, /"id":"introMessageEditor","isVisible":true/);
  assert.match(refreshedCardJson, /"id":"workiqAccess"[^}]*"value":"on"/);
  assert.match(refreshedCardJson, /"id":"creditLimitCustom"[^}]*"value":"75000"/);

  const applied = await f.orchestrator.handleGuardrailSetupCardAction({
    conversationId: CHANNEL_THREAD_1,
    conversationType: 'channel',
    tenantId: TENANT_ID,
    actorAadId: OWNER_OID,
    actorMri: `29:${OWNER_OID}`,
    botAppId: SELF_BOT_ID,
    replyToId: 'targeted-card-1',
    value: {
      action: GUARDRAIL_SETUP_ACTION,
      operation: 'apply',
      scopeId: CHANNEL_ROOT,
      conversationId: CHANNEL_THREAD_1,
      botAppId: SELF_BOT_ID,
      sendIntroMessage: 'true',
      introMessageText: 'Hello team — mention @Twin Dev to start!',
    },
  });
  assert.equal(applied.ok, true);
  assert.ok(applied.applied.some(line => /Intro message: sent to channel/i.test(line)));
  assert.equal(f.sentActivities.length, initialSentCount + 1);
  const postedIntro = f.sentActivities.at(-1);
  assert.equal(postedIntro.conversationId, CHANNEL_ROOT);
  assert.equal(postedIntro.activity.text, 'Hello team — mention @Twin Dev to start!');
  assert.equal(postedIntro.activity.textFormat, 'plain');
  assert.equal(postedIntro.activity.suggestedActions?.actions?.[0]?.title, '@ Twin Dev');

  // Re-submitting Apply is idempotent and never sends a second intro.
  const duplicate = await f.orchestrator.handleGuardrailSetupCardAction({
    conversationId: CHANNEL_THREAD_1,
    conversationType: 'channel',
    tenantId: TENANT_ID,
    actorAadId: OWNER_OID,
    actorMri: `29:${OWNER_OID}`,
    botAppId: SELF_BOT_ID,
    replyToId: 'targeted-card-1',
    value: {
      action: GUARDRAIL_SETUP_ACTION,
      operation: 'apply',
      scopeId: CHANNEL_ROOT,
      conversationId: CHANNEL_THREAD_1,
      botAppId: SELF_BOT_ID,
      sendIntroMessage: 'true',
    },
  });
  assert.equal(duplicate.ok, true);
  assert.equal(duplicate.alreadyDecided, true);
  assert.equal(f.sentActivities.length, initialSentCount + 1);
});

test('guardrail setup intro send failure preserves saved guardrails and Ignore never posts an intro', async t => {
  // 1. Send failure still keeps guardrails applied.
  const failFixture = makeFixture({
    botDisplayName: 'Twin Dev',
    onSendActivity: async (req) => {
      if (req.activity?.textFormat === 'plain') return { error: { code: 'RELAY_DOWN', message: 'offline' } };
      return { messageId: 'ok-msg' };
    },
  });
  t.after(() => failFixture.cleanup());
  await failFixture.orchestrator.handle({
    conversationId: CHANNEL_THREAD_1,
    serviceUrl: SERVICE_URL,
    tenantId: TENANT_ID,
    kind: 'channel',
    text: 'hello bot',
    provenanceSource: 'teams',
    eventSource: 'user',
    botMentioned: true,
    actorAadId: OTHER_OID,
    actorName: 'Alice',
    activityId: 'intro-fail-1',
  });
  const res = await failFixture.orchestrator.handleGuardrailSetupCardAction({
    conversationId: CHANNEL_THREAD_1,
    conversationType: 'channel',
    tenantId: TENANT_ID,
    actorAadId: OWNER_OID,
    actorMri: `29:${OWNER_OID}`,
    botAppId: SELF_BOT_ID,
    replyToId: 'targeted-card-1',
    value: {
      action: GUARDRAIL_SETUP_ACTION,
      operation: 'apply',
      scopeId: CHANNEL_ROOT,
      conversationId: CHANNEL_THREAD_1,
      botAppId: SELF_BOT_ID,
      sendIntroMessage: 'true',
    },
  });
  assert.equal(res.ok, true);
  assert.equal(failFixture.conversations.getEffective(CHANNEL_ROOT).guardrailReviewState, 'applied');
  assert.ok(res.applied.some(line => /Intro message: failed to send \(RELAY_DOWN\)/i.test(line)));

  // 2. Ignore never posts an intro message even if sendIntroMessage was toggled.
  const ignoreFixture = makeFixture({ botDisplayName: 'Twin Dev' });
  t.after(() => ignoreFixture.cleanup());
  await ignoreFixture.orchestrator.handle({
    conversationId: CHANNEL_THREAD_1,
    serviceUrl: SERVICE_URL,
    tenantId: TENANT_ID,
    kind: 'channel',
    text: 'hello bot',
    provenanceSource: 'teams',
    eventSource: 'user',
    botMentioned: true,
    actorAadId: OTHER_OID,
    actorName: 'Alice',
    activityId: 'intro-ignore-1',
  });
  const beforeIgnore = ignoreFixture.sentActivities.length;
  const ignored = await ignoreFixture.orchestrator.handleGuardrailSetupCardAction({
    conversationId: CHANNEL_THREAD_1,
    conversationType: 'channel',
    tenantId: TENANT_ID,
    actorAadId: OWNER_OID,
    actorMri: `29:${OWNER_OID}`,
    botAppId: SELF_BOT_ID,
    replyToId: 'targeted-card-1',
    value: {
      action: GUARDRAIL_SETUP_ACTION,
      operation: 'ignore_chat',
      scopeId: CHANNEL_ROOT,
      conversationId: CHANNEL_THREAD_1,
      botAppId: SELF_BOT_ID,
      sendIntroMessage: 'true',
    },
  });
  assert.equal(ignored.ok, true);
  assert.equal(ignoreFixture.sentActivities.length, beforeIgnore);
});
