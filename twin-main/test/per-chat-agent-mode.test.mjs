// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import express from 'express';
import { mkdtempSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { openDb, migrate, SCHEMA_VERSION } from '../dist/db.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { SessionsRepo } from '../dist/repo/sessions.js';
import { EventsRepo } from '../dist/repo/events.js';
import { PendingEventsRepo } from '../dist/repo/pending-events.js';
import { BotMessagesRepo } from '../dist/repo/bot-messages.js';
import { MainAgentOverridesRepo } from '../dist/repo/main-agent-overrides.js';
import { SchedulesRepo } from '../dist/schedule/repo.js';
import { TestChatsRepo } from '../dist/repo/test-chats.js';
import { TestChatEventsRepo } from '../dist/repo/test-chat-events.js';
import { Orchestrator } from '../dist/agent/orchestrator.js';
import { TestChatRegistry } from '../dist/test-chats/registry.js';
import { registerWebRoutes } from '../dist/web/server.js';
import { conversationSettingState, SETTING_LABELS } from '../src/web/static/settings-navigation.js';

const OWNER_OID = '11111111-1111-4111-8111-111111111111';
const BOT_ID = '22222222-2222-4222-8222-222222222222';
const TENANT_ID = '33333333-3333-4333-8333-333333333333';
const SERVICE_URL = 'https://smba.trafficmanager.net/teams/';

function noopWorkerFactory(captured) {
  return (opts) => {
    captured.push(opts);
    return {
      pushUserTurn: () => {},
      pushUserTurnAndWait: async () => {},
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
}

test('migration v119 adds conversations.agent_mode with CHECK constraint and scope inheritance across channel threads and personal scopes', () => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-per-chat-agent-mode-db-'));
  try {
    const db = openDb(join(dir, 'twin.db'));
    migrate(db);
    assert.ok(SCHEMA_VERSION >= 119);

    const conversations = new ConversationsRepo(db);
    const channelRoot = '19:chan-agent-mode@thread.tacv2';
    const channelThread = `${channelRoot};messageid=1700000000001`;
    const personalA = 'a:personal-owner-1';
    const personalB = 'a:personal-owner-2';
    const groupChat = '19:group-agent-mode@thread.v2';
    const personalId = { tenantId: TENANT_ID, botAppId: BOT_ID, userId: OWNER_OID };

    conversations.upsertOnActivity({ id: channelThread, kind: 'channel', serviceUrl: SERVICE_URL, tenantId: TENANT_ID });
    conversations.upsertOnActivity({ id: personalA, kind: 'personal', serviceUrl: SERVICE_URL, tenantId: TENANT_ID, personalIdentity: personalId });
    conversations.upsertOnActivity({ id: personalB, kind: 'personal', serviceUrl: SERVICE_URL, tenantId: TENANT_ID, personalIdentity: personalId });
    conversations.upsertOnActivity({ id: groupChat, kind: 'groupChat', serviceUrl: SERVICE_URL, tenantId: TENANT_ID });

    // Default is null (inherit bot default) across all scopes.
    assert.equal(conversations.getEffective(channelRoot).agentMode, null);
    assert.equal(conversations.getEffective(channelThread).agentMode, null);
    assert.equal(conversations.getEffective(personalA).agentMode, null);
    assert.equal(conversations.getEffective(groupChat).agentMode, null);

    // Channel root override propagates to threads.
    conversations.setAgentMode(channelRoot, 'interactive');
    assert.equal(conversations.getEffective(channelRoot).agentMode, 'interactive');
    assert.equal(conversations.getEffective(channelThread).agentMode, 'interactive');

    // Personal scope shares agent_mode across grouped sessions.
    conversations.setAgentMode(personalA, 'autopilot');
    assert.equal(conversations.getEffective(personalA).agentMode, 'autopilot');
    assert.equal(conversations.getEffective(personalB).agentMode, 'autopilot');

    // Resetting to null restores inheritance everywhere in the scope.
    conversations.setAgentMode(personalA, null);
    assert.equal(conversations.getEffective(personalA).agentMode, null);
    assert.equal(conversations.getEffective(personalB).agentMode, null);

    // Persisting 'plan' or 'shell' is rejected by ConversationsRepo.setAgentMode.
    assert.throws(() => conversations.setAgentMode(groupChat, 'plan'), /Invalid agent mode/);
    assert.throws(() => conversations.setAgentMode(groupChat, 'shell'), /Invalid agent mode/);

    // Historical SQLite rows containing 'plan' smoothly degrade to null (inherit bot default) on read.
    db.prepare('UPDATE conversations SET agent_mode = ? WHERE id = ?').run('plan', groupChat);
    assert.equal(conversations.getEffective(groupChat).agentMode, null);

    // SQL CHECK constraint rejects 'shell' and arbitrary invalid values.
    assert.throws(
      () => db.prepare('UPDATE conversations SET agent_mode = ? WHERE id = ?').run('shell', groupChat),
      /CHECK constraint failed/,
    );
    assert.throws(
      () => db.prepare('UPDATE conversations SET agent_mode = ? WHERE id = ?').run('invalid', groupChat),
      /CHECK constraint failed/,
    );

    db.close();
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('Console API GET/PATCH /api/twin/conversations/:id and GET /api/twin/test-chats/:id enforce scope and validate agentMode', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-per-chat-agent-mode-api-'));
  const db = openDb(join(dir, 'twin.db'));
  migrate(db);
  const conversations = new ConversationsRepo(db);
  const sessions = new SessionsRepo(db);
  const events = new EventsRepo(db);
  const mainOverrides = new MainAgentOverridesRepo(db);
  const testChats = new TestChatsRepo(db);
  const testChatEvents = new TestChatEventsRepo(db);

  mainOverrides.replaceAll('default', { agentMode: 'interactive' });

  const ch = '19:chan-api@thread.tacv2';
  const thread = `${ch};messageid=1700000000100`;
  const personalA = 'a:personal-api-1';
  const personalB = 'a:personal-api-2';
  const groupChat = '19:group-api@thread.v2';
  const personalId = { tenantId: TENANT_ID, botAppId: BOT_ID, userId: OWNER_OID };

  conversations.upsertOnActivity({ id: thread, kind: 'channel', serviceUrl: SERVICE_URL, tenantId: TENANT_ID });
  conversations.upsertOnActivity({ id: personalA, kind: 'personal', serviceUrl: SERVICE_URL, tenantId: TENANT_ID, personalIdentity: personalId });
  conversations.upsertOnActivity({ id: personalB, kind: 'personal', serviceUrl: SERVICE_URL, tenantId: TENANT_ID, personalIdentity: personalId });
  conversations.upsertOnActivity({ id: groupChat, kind: 'groupChat', serviceUrl: SERVICE_URL, tenantId: TENANT_ID });
  const personalScopeId = conversations.configScopeId(personalA);

  const tc = testChats.insert({ baseConversationId: ch, displayName: 'Channel sandbox' });

  const app = express();
  app.use(express.json());
  registerWebRoutes(app, {
    log: () => {},
    ownerAadId: OWNER_OID,
    botAppId: BOT_ID,
    conversations,
    sessions,
    events,
    mainOverrides,
    testChats,
    testChatEvents,
    orchestrator: { describe: () => ({ pendingDepth: 0 }), authorizationCheckingEligible: () => true },
  });
  const server = await new Promise(resolve => {
    const s = app.listen(0, '127.0.0.1', () => resolve(s));
  });
  const base = `http://127.0.0.1:${server.address().port}/api/twin`;
  const patchConv = (id, body) => fetch(`${base}/conversations/${encodeURIComponent(id)}`, {
    method: 'PATCH',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify(body),
  });

  try {
    // Initial GET reflects inherited bot default.
    const initChannel = await (await fetch(`${base}/conversations/${encodeURIComponent(ch)}`)).json();
    assert.equal(initChannel.agentMode, null);
    assert.equal(initChannel.effectiveAgentMode, 'interactive');

    // Channel thread rejects direct agentMode PATCH with 409 INHERITED_CHANNEL_SETTINGS.
    const threadReject = await patchConv(thread, { agentMode: 'autopilot' });
    assert.equal(threadReject.status, 409);
    assert.equal((await threadReject.json()).error, 'INHERITED_CHANNEL_SETTINGS');

    // Grouped personal session rejects direct PATCH with 409 INHERITED_CHAT_SETTINGS.
    const personalChildReject = await patchConv(personalA, { agentMode: 'autopilot' });
    assert.equal(personalChildReject.status, 409);
    assert.equal((await personalChildReject.json()).error, 'INHERITED_CHAT_SETTINGS');

    // Invalid values including 'plan' and 'shell' are rejected with 400 INVALID_AGENT_MODE.
    for (const bad of ['plan', 'shell', '', 'auto', 123, true]) {
      const res = await patchConv(ch, { agentMode: bad });
      assert.equal(res.status, 400, `expected 400 for ${JSON.stringify(bad)}`);
      assert.equal((await res.json()).error, 'INVALID_AGENT_MODE');
    }

    // Legacy 'plan' value in DB reads back as null (inheriting bot default 'interactive').
    db.prepare('UPDATE conversations SET agent_mode = ? WHERE id = ?').run('plan', groupChat);
    const legacyPlanGroup = await (await fetch(`${base}/conversations/${encodeURIComponent(groupChat)}`)).json();
    assert.equal(legacyPlanGroup.agentMode, null);
    assert.equal(legacyPlanGroup.effectiveAgentMode, 'interactive');

    // Valid channel root override persists and surfaces on thread and test-chat base.
    const saveCh = await patchConv(ch, { agentMode: 'autopilot' });
    assert.equal(saveCh.status, 200);
    const chDto = await saveCh.json();
    assert.equal(chDto.agentMode, 'autopilot');
    assert.equal(chDto.effectiveAgentMode, 'autopilot');

    const threadDto = await (await fetch(`${base}/conversations/${encodeURIComponent(thread)}`)).json();
    assert.equal(threadDto.agentMode, 'autopilot');
    assert.equal(threadDto.effectiveAgentMode, 'autopilot');

    const tcDto = await (await fetch(`${base}/test-chats/${encodeURIComponent(tc.id)}`)).json();
    assert.equal(tcDto.base.agentMode, 'autopilot');
    assert.equal(tcDto.base.effectiveAgentMode, 'autopilot');

    // Personal scope override works cleanly without touching group chat.
    const savePersonal = await patchConv(personalScopeId, { agentMode: 'autopilot' });
    assert.equal(savePersonal.status, 200);
    const personalDto = await savePersonal.json();
    assert.equal(personalDto.agentMode, 'autopilot');
    assert.equal(personalDto.effectiveAgentMode, 'autopilot');

    const groupDto = await (await fetch(`${base}/conversations/${encodeURIComponent(groupChat)}`)).json();
    assert.equal(groupDto.agentMode, null);
    assert.equal(groupDto.effectiveAgentMode, 'interactive');

    // Resetting to null restores bot default.
    const clearCh = await patchConv(ch, { agentMode: null });
    assert.equal(clearCh.status, 200);
    const clearedDto = await clearCh.json();
    assert.equal(clearedDto.agentMode, null);
    assert.equal(clearedDto.effectiveAgentMode, 'interactive');
  } finally {
    server.closeAllConnections();
    await new Promise(resolve => server.close(resolve));
    db.close();
    rmSync(dir, { recursive: true, force: true });
  }
});

test('Orchestrator and TestChatRegistry resolve conv.agentMode ?? fm.agentMode on worker spawn', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-per-chat-agent-mode-runtime-'));
  const db = openDb(join(dir, 'twin.db'));
  migrate(db);
  const conversations = new ConversationsRepo(db);
  const sessions = new SessionsRepo(db);
  const events = new EventsRepo(db);
  const pendingEvents = new PendingEventsRepo(db);
  const botMessages = new BotMessagesRepo(db);
  const mainOverrides = new MainAgentOverridesRepo(db);
  const schedules = new SchedulesRepo(db);
  const testChats = new TestChatsRepo(db);
  const testChatEvents = new TestChatEventsRepo(db);

  mainOverrides.replaceAll('default', { agentMode: 'interactive' });

  const ch = '19:chan-rt@thread.tacv2';
  const thread = `${ch};messageid=1700000000200`;
  const chatDefault = 'a:personal-default';
  conversations.upsertOnActivity({ id: thread, kind: 'channel', serviceUrl: SERVICE_URL, tenantId: TENANT_ID });
  conversations.upsertOnActivity({ id: chatDefault, kind: 'personal', serviceUrl: SERVICE_URL, tenantId: TENANT_ID });
  conversations.setEnabled(ch, true);
  conversations.setEnabled(chatDefault, true);
  conversations.setAgentMode(ch, 'autopilot');

  const orchWorkers = [];
  const tcWorkers = [];
  const orchestrator = new Orchestrator({
    ownerAadId: OWNER_OID,
    ownerUpn: 'owner@contoso.com',
    botAppId: BOT_ID,
    tenantId: TENANT_ID,
    conversations,
    sessions,
    events,
    pendingEvents,
    botMessages,
    mainOverrides,
    schedules,
    guardrailSetupPromptEnabled: false,
    createWorker: noopWorkerFactory(orchWorkers),
  });
  const registry = new TestChatRegistry({
    ownerUpn: 'owner@contoso.com',
    ownerAadId: OWNER_OID,
    conversations,
    testChats,
    testChatEvents,
    schedules,
    mainOverrides,
    createWorker: noopWorkerFactory(tcWorkers),
  });

  try {
    // Channel thread inherits channel root override ('autopilot'), while chatDefault uses bot default ('interactive').
    await orchestrator.handle({
      conversationId: thread,
      kind: 'channel',
      serviceUrl: SERVICE_URL,
      tenantId: TENANT_ID,
      text: '<at>Twin</at> hi',
      botMentioned: true,
      provenanceSource: 'teams',
      eventSource: 'user',
      activityId: 'msg-thread-1',
      actorAadId: OWNER_OID,
      actorName: 'Owner',
    });
    await orchestrator.handle({
      conversationId: chatDefault,
      kind: 'personal',
      serviceUrl: SERVICE_URL,
      tenantId: TENANT_ID,
      text: 'hi',
      provenanceSource: 'teams',
      eventSource: 'user',
      activityId: 'msg-default-1',
      actorAadId: OWNER_OID,
      actorName: 'Owner',
    });

    assert.equal(orchWorkers.find(w => w.conversationId === thread)?.agentMode, 'autopilot');
    assert.equal(orchWorkers.find(w => w.conversationId === chatDefault)?.agentMode, 'interactive');

    // Scheduled run on a channel thread with 'autopilot' override inherits 'autopilot',
    // while a legacy DB row containing 'plan' degrades to bot default ('interactive').
    const schedCh = '19:chan-sched-auto@thread.tacv2';
    const schedThread = `${schedCh};messageid=1700000000300`;
    conversations.upsertOnActivity({ id: schedThread, kind: 'channel', serviceUrl: SERVICE_URL, tenantId: TENANT_ID });
    conversations.setEnabled(schedCh, true);
    conversations.setAgentMode(schedCh, 'autopilot');
    await orchestrator.handle({
      conversationId: schedThread,
      kind: 'channel',
      serviceUrl: SERVICE_URL,
      tenantId: TENANT_ID,
      text: 'Scheduled check',
      provenanceSource: 'schedule',
      eventSource: 'schedule',
      scheduleId: 'sched-1',
      activityId: 'msg-sched-1',
      actorName: 'Schedule',
    });
    assert.equal(orchWorkers.find(w => w.conversationId === schedThread)?.agentMode, 'autopilot');

    const legacyPlanCh = '19:chan-legacy-plan@thread.tacv2';
    const legacyPlanThread = `${legacyPlanCh};messageid=1700000000301`;
    conversations.upsertOnActivity({ id: legacyPlanThread, kind: 'channel', serviceUrl: SERVICE_URL, tenantId: TENANT_ID });
    conversations.setEnabled(legacyPlanCh, true);
    db.prepare('UPDATE conversations SET agent_mode = ? WHERE id = ?').run('plan', legacyPlanCh);
    await orchestrator.handle({
      conversationId: legacyPlanThread,
      kind: 'channel',
      serviceUrl: SERVICE_URL,
      tenantId: TENANT_ID,
      text: 'Legacy plan check',
      provenanceSource: 'schedule',
      eventSource: 'schedule',
      scheduleId: 'sched-2',
      activityId: 'msg-sched-2',
      actorName: 'Schedule',
    });
    assert.equal(orchWorkers.find(w => w.conversationId === legacyPlanThread)?.agentMode, 'interactive');

    // TestChat inherits base conversation's agentMode override ('autopilot').
    const tc = testChats.insert({ baseConversationId: ch, displayName: 'Channel sandbox' });
    registry.pushUserTurn(tc.id, 'hello sandbox');
    assert.equal(tcWorkers.length, 1);
    assert.equal(tcWorkers[0].agentMode, 'autopilot');
  } finally {
    await registry.shutdownAll();
    orchestrator.shutdownAllWorkers();
    db.close();
    rmSync(dir, { recursive: true, force: true });
  }
});

test('Console settings state and chat Config UI expose per-chat/channel agentMode override', () => {
  assert.equal(SETTING_LABELS.agentMode, 'Agent mode');

  const inherited = conversationSettingState('agent-mode', {
    agentMode: null,
    effectiveAgentMode: 'interactive',
  });
  assert.equal(inherited.saved.kind, 'inherited');
  assert.equal(inherited.effective.value, 'Interactive');
  assert.equal(inherited.source.kind, 'bot');

  const explicit = conversationSettingState('agent-mode', {
    agentMode: 'autopilot',
    effectiveAgentMode: 'autopilot',
  });
  assert.equal(explicit.saved.kind, 'explicit');
  assert.equal(explicit.saved.value, 'Autopilot');
  assert.equal(explicit.effective.value, 'Autopilot');

  const shellInherited = conversationSettingState('agent-mode', {
    agentMode: null,
    effectiveAgentMode: 'shell',
  });
  assert.equal(shellInherited.saved.kind, 'inherited');
  assert.equal(shellInherited.effective.value, 'Shell');

  const app = readFileSync(join(import.meta.dirname, '..', 'src', 'web', 'static', 'app.js'), 'utf8');
  assert.match(app, /key: 'agent-mode',\s*title: SETTING_LABELS\.agentMode/);
  assert.match(app, /registerUnsavedForm\(agentModeBlock, isAgentModeDirty\)/);
  assert.match(app, /modelBlock,\s*agentBlock,\s*agentModeBlock,/);
  assert.doesNotMatch(app, /\['plan',\s*'Plan — plan before making changes'\]/);
});
