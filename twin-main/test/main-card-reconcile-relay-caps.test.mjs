// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { openDb, migrate } from '../dist/db.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { EventsRepo } from '../dist/repo/events.js';
import { BotMessagesRepo } from '../dist/repo/bot-messages.js';
import { Orchestrator } from '../dist/agent/orchestrator.js';
import { SessionsRepo } from '../dist/repo/sessions.js';
import { PendingEventsRepo } from '../dist/repo/pending-events.js';
import { SchedulesRepo } from '../dist/schedule/repo.js';
import {
  NativeSubAgentCardTracker,
  composeNativeAgentCard,
  formatMainAgentTaskTitle,
  sanitizeMainAgentTitle,
  ownerOnlyTrackerRelay,
  publicTrackerRelay,
} from '../dist/agent/native-subagent-card.js';
import { RelayClient } from '../dist/relay/client.js';
import { RelayClient as MainRelayClient } from '../dist/relay-client.js';

const convId = '19:demo-chan@thread.tacv2;messageid=1700000000000';

test('main task snippets strip mentions, links and formatting while preserving Unicode and identifiers', () => {
  assert.equal(formatMainAgentTaskTitle('<at>Bot</at>：check **CI** for [Item \\[1\\]](https://example.test) &amp; `foo_bar`'),
    'check CI for Item [1] & foo_bar');
  assert.equal(formatMainAgentTaskTitle('> quoted\n- **Fix** _urgent_ bug with snake_case_name\n[image: error.png]'),
    'quoted Fix urgent bug with snake_case_name');
  assert.equal(formatMainAgentTaskTitle('<at>Bot</at> [image] ![image](https://example.test/img)'), undefined);
  assert.equal(formatMainAgentTaskTitle(`${'x'.repeat(58)}🧭🧭more`), `${'x'.repeat(58)}🧭…`);
  assert.equal(sanitizeMainAgentTitle('[Daily]\n  Check\u0000CI'), '[Daily] Check CI');
  assert.equal(sanitizeMainAgentTitle('  \n '), undefined);
  assert.equal(sanitizeMainAgentTitle('abc', 1), '…');
});

test('owner cards use schedule names or scoped messages; public posts and terminal edits stay generic', async t => {
  const db = openDb(':memory:');
  migrate(db);
  const conversations = new ConversationsRepo(db);
  conversations.upsertOnActivity({ id: convId, kind: 'channel', serviceUrl: 'https://example.test/', tenantId: 'tenant' });
  conversations.setEnabled(conversations.configScopeId(convId), true);
  const events = new EventsRepo(db), botMessages = new BotMessagesRepo(db), schedules = new SchedulesRepo(db);
  const origin = events.append({ conversationId: convId, source: 'user', actorKind: 'user', kind: 'message',
    text: '<at>Bot</at>, **Private** task', raw: {} });
  const schedule = schedules.insert({ conversationId: convId, displayName: 'Private\nschedule',
    prompt: 'Do not display the prompt', cron: '0 9 * * *' });
  const transport = [];
  const capture = async req => {
    transport.push(req);
    return { messageId: req.messageId ?? `test-${transport.length}` };
  };
  const relay = { sendOwnerTargetedCard: capture, updateOwnerTargetedCard: capture,
    sendActivity: capture, updateActivity: capture };
  let opts, now = 0;
  const host = new Orchestrator({
    ownerAadId: 'owner', conversations, events, botMessages, schedules, relay,
    sessions: new SessionsRepo(db), pendingEvents: new PendingEventsRepo(db),
    mainAgentTrackerEnabled: true, progressVisibility: { 'main-agent-tracker': 'owner' },
    createWorker(options) {
      opts = options;
      return { isBusy: () => false, isTurnInFlight: () => false, hasLiveSession: () => true,
        currentOccurrence: () => undefined, activeModelId: () => 'fixture', async shutdownAndWait() {} };
    },
  });
  const tracker = new NativeSubAgentCardTracker({
    relay: ownerOnlyTrackerRelay(() => relay, conversations, 'owner'),
    publicRelay: publicTrackerRelay(() => relay, conversations, 'owner'),
    visibility: (setting, id) => host.getProgressVisibility(setting, id),
    conversations, events, botMessages, cardTarget: id => id, shouldTrack: () => false, now: () => now,
  });
  host._nativeCardTracker = tracker;
  t.after(async () => { tracker.dispose(); await host.shutdown(); db.close(); });
  host.getOrCreateWorker(conversations.getEffective(convId));
  for (const [visibility, source, expected] of [
    ['owner', 'teams', 'Private task'], ['owner', 'schedule', 'Private schedule'],
    ['owner', 'system', 'Main agent'], ['public', 'schedule', 'Main agent'], ['public', 'teams', 'Main agent'],
  ]) {
    transport.length = 0;
    host.setProgressVisibility('main-agent-tracker', visibility);
    const meta = { source, originEventId: origin.id, scheduleId: schedule.id };
    opts.onTurnStart(meta);
    now += 50_000;
    await new Promise(resolve => setImmediate(resolve));
    await opts.onTurnEnd(meta, false);
    await new Promise(resolve => setImmediate(resolve));
    assert.equal(transport.length, 2);
    for (const req of transport) {
      const card = req.card ?? req.activity.attachments[0].content;
      assert.equal(card.body[0].columns[1].items[0].text, `Twin · ${expected}`);
      assert.doesNotMatch(JSON.stringify(req), /Do not display the prompt/);
      if (visibility === 'public') assert.doesNotMatch(JSON.stringify(req), /Private/);
    }
  }
});

test('reconcileRunningMainCards defers RELAY_UPGRADE_REQUIRED without blacklisting and coalesces an in-flight capability arrival', async () => {
  const db = openDb(':memory:');
  migrate(db);
  const conversations = new ConversationsRepo(db);
  const events = new EventsRepo(db);
  const botMessages = new BotMessagesRepo(db);
  conversations.upsertOnActivity({
    id: convId, kind: 'channel', serviceUrl: 'https://example.invalid/', tenantId: 'tenant',
  });

  let hasOwnerCap = false;
  let ownerAttempts = 0;
  let releasePublicEdit;
  const publicEditStarted = new Promise((resolve) => {
    releasePublicEdit = resolve;
  });
  let finishPublicEdit;
  const ownerEdits = [];
  const publicEdits = [];
  const ownerRelay = ownerOnlyTrackerRelay(() => ({
    sendOwnerTargetedCard: async () => ({ messageId: 'unused' }),
    updateOwnerTargetedCard: async (req) => {
      ownerAttempts++;
      if (!hasOwnerCap) return { error: { code: 'RELAY_UPGRADE_REQUIRED', message: 'Private card delivery was not confirmed.' } };
      if (req.messageId === 'orphan-forbidden') return { error: { code: 'FORBIDDEN', message: 'denied' } };
      ownerEdits.push(req);
      return { messageId: req.messageId };
    },
  }), conversations, 'owner-1');
  const pubRelay = publicTrackerRelay(() => ({
    sendActivity: async () => ({ messageId: 'unused' }),
    updateActivity: async (req) => {
      releasePublicEdit();
      await new Promise((resolve) => { finishPublicEdit = resolve; });
      publicEdits.push(req);
      return { messageId: req.messageId };
    },
  }), conversations, 'owner-1');

  const now = 1_700_000_000_000;
  const tracker = new NativeSubAgentCardTracker({
    relay: ownerRelay,
    publicRelay: pubRelay,
    visibility: () => 'owner',
    conversations,
    botMessages,
    events,
    cardTarget: (id) => id,
    shouldTrack: () => false,
    intervalMs: 15,
    now: () => now,
  });

  try {
    const seed = (messageId, ref, sentAt) => {
      const ev = events.append({
        conversationId: convId, source: 'bot', actorKind: 'bot', actorName: 'Twin',
        kind: 'botPosted', text: 'Twin: running', fedToModel: 0,
        raw: { activity: composeNativeAgentCard({ conversationId: convId, callId: messageId, name: 'Twin',
          model: 'fixture', description: 'Private task', status: 'running', output: '', visibility: 'owner',
          main: { startedAt: sentAt } }) },
      });
      botMessages.record({ messageId, conversationId: convId, replyEventId: ev.id, text: 'Twin: running', sentAt, ref });
    };
    // DESC order visits orphan-owner-1, orphan-owner-2 (skipped same pass), orphan-forbidden (skipped same pass), then orphan-public.
    seed('orphan-public', 'public:owner-1:main-agent:call-pub', now - 40_000);
    seed('orphan-forbidden', 'owner:owner-1:main-agent:call-forb', now - 30_000);
    seed('orphan-owner-2', 'owner:owner-1:main-agent:call-own-2', now - 20_000);
    seed('orphan-owner-1', 'owner:owner-1:main-agent:call-own-1', now - 10_000);

    // 1. Pre-capability pass hits RELAY_UPGRADE_REQUIRED on first owner card, skips remaining owner cards in this pass, and proceeds to public card.
    const pass1 = tracker.reconcileRunningMainCards();
    await publicEditStarted;
    assert.equal(ownerAttempts, 1, 'remaining owner cards in the same pass are deferred once capability is absent');

    // 2. Capabilities arrive while pass 1 is still awaiting the public card edit; concurrent call queues a follow-up pass.
    hasOwnerCap = true;
    const pass2 = tracker.reconcileRunningMainCards();
    finishPublicEdit();
    assert.equal(await pass1, 3);
    assert.equal(await pass2, 3);

    assert.deepEqual(publicEdits.map((e) => e.messageId), ['orphan-public']);
    assert.doesNotMatch(JSON.stringify(publicEdits), /Private task/);
    assert.equal(publicEdits[0].activity.attachments[0].content.body[0].columns[1].items[0].text, 'Twin · Main agent');
    assert.deepEqual(ownerEdits.map((e) => e.messageId), ['orphan-owner-1', 'orphan-owner-2']);
    for (const edit of ownerEdits) {
      assert.equal(edit.card.body[0].columns[1].items[0].text, 'Twin · Private task');
      assert.deepEqual(edit.card.actions, []);
      assert.equal(edit.card.body.some((b) => b.type === 'ProgressBar'), false);
      assert.equal(edit.card.body[0].columns[3].items[0].text, 'ABORTED');
    }
    assert.equal(botMessages.getByMessageId('orphan-owner-1').text, 'Twin: aborted');
    assert.equal(botMessages.getByMessageId('orphan-owner-2').text, 'Twin: aborted');
    assert.equal(botMessages.getByMessageId('orphan-public').text, 'Twin: aborted');
    assert.equal(botMessages.getByMessageId('orphan-forbidden').text, 'Twin: running');

    // 3. Permanent FORBIDDEN error remains blacklisted on subsequent runs.
    const attemptsBefore = ownerAttempts;
    assert.equal(await tracker.reconcileRunningMainCards(), 0);
    assert.equal(ownerAttempts, attemptsBefore);
  } finally {
    tracker.dispose();
    db.close();
  }
});

test('onRelayCapabilities fires after connect and reconnect so pre-capability owner-card updates recover', async (t) => {
  const client = new RelayClient({
    relayUrl: 'https://relay.example.invalid',
    botAppId: 'bot-app-id',
    pkce: { ensureToken: async () => ({ accessToken: 'tok' }) },
    onSocketReady: socket => socket.disconnect(),
  });
  client.machineName = Promise.resolve('fixture-machine');
  t.after(() => client.shutdown());

  const capEvents = [];
  const connectEvents = [];
  const bridge = new MainRelayClient({
    inner: client,
    onConnected: () => connectEvents.push('connected'),
    onRelayCapabilities: (caps) => capEvents.push(caps),
    log: () => {},
  });

  await client.connect();
  const socket = client.socket;
  const targetedUpdates = [];
  t.mock.method(socket, 'emitWithAck', async (event, payload) => {
    targetedUpdates.push({ event, payload });
    return { messageId: payload.messageId };
  });

  const updateInput = {
    conversationId: '19:demo@thread.tacv2;messageid=123',
    messageId: 'card-1',
    card: { type: 'AdaptiveCard', body: [], actions: [] },
    notifyOwner: false,
  };

  // Connect fires synchronously before relayCapabilities arrives.
  socket.emitReserved('connect');
  assert.equal(connectEvents.length, 1);
  assert.equal(capEvents.length, 0);
  assert.equal((await bridge.updateOwnerTargetedCard(updateInput)).error.code, 'RELAY_UPGRADE_REQUIRED');

  // Relay sends capabilities asynchronously -> callback fires and owner-card update succeeds.
  socket.emitEvent(['relayCapabilities', ['owner-targeted-cards-v1', 42]]);
  assert.deepEqual(capEvents, [['owner-targeted-cards-v1']]);
  assert.deepEqual(await bridge.updateOwnerTargetedCard(updateInput), { messageId: 'card-1' });
  assert.equal(targetedUpdates.length, 1);

  // Disconnect clears capabilities; reconnect fires connect then relayCapabilities again.
  socket.emitReserved('disconnect', 'transport close');
  socket.emitReserved('connect');
  assert.equal(connectEvents.length, 2);
  assert.equal((await bridge.updateOwnerTargetedCard(updateInput)).error.code, 'RELAY_UPGRADE_REQUIRED');
  socket.emitEvent(['relayCapabilities', ['owner-targeted-cards-v1']]);
  assert.equal(capEvents.length, 2);
  assert.deepEqual(await bridge.updateOwnerTargetedCard(updateInput), { messageId: 'card-1' });
  assert.equal(targetedUpdates.length, 2);
});

test('standby main turns record progress silently and /progress enables one-time turn progress cards without mutating saved settings', async (t) => {
  const OWNER = '11111111-2222-4333-8444-555555555555';
  const BOT = '00000000-0000-4000-8000-000000000101';
  const TENANT = '22222222-2222-4222-8222-222222222222';
  const db = openDb(':memory:');
  migrate(db);
  t.after(() => db.close());
  const conversations = new ConversationsRepo(db);
  const events = new EventsRepo(db);
  const pendingEvents = new PendingEventsRepo(db);
  const sessions = new SessionsRepo(db);
  const botMessages = new BotMessagesRepo(db);
  const schedules = new SchedulesRepo(db);

  const progConvId = '19:prog@thread.tacv2;messageid=1001';
  conversations.upsertOnActivity({ id: progConvId, kind: 'channel', serviceUrl: 'https://example.test/', tenantId: TENANT });
  conversations.setEnabled(progConvId, true);
  const testConvId = 'test.progress-sandbox';
  conversations.upsertOnActivity({ id: testConvId, kind: 'personal', serviceUrl: 'https://example.test/', tenantId: TENANT });
  conversations.setEnabled(testConvId, true);

  const ownerSent = [];
  const ownerEdited = [];
  const publicSent = [];
  let now = 10_000;
  let workerOpts;
  let cardTargetCalls = 0;
  const relay = {
    sendOwnerTargetedCard: async (req) => { ownerSent.push(req); return { messageId: `priv-${ownerSent.length}` }; },
    updateOwnerTargetedCard: async (req) => { ownerEdited.push(req); return { messageId: req.messageId }; },
    sendActivity: async (req) => { publicSent.push(req); return { messageId: `pub-${publicSent.length}` }; },
    updateActivity: async (req) => ({ messageId: req.messageId }),
  };

  const orchestrator = new Orchestrator({
    botAppId: BOT, tenantId: TENANT, ownerUpn: 'owner@example.test', ownerAadId: OWNER,
    conversations, events, pendingEvents, sessions, botMessages, schedules,
    relay, output: relay,
    mentionCompose: { displayName: 'Sample Bot', botAppId: BOT },
    mainAgentTrackerEnabled: false,
    progressVisibility: { 'main-agent-tracker': 'owner' },
    createWorker: (opts) => {
      workerOpts = opts;
      return {
        isBusy: () => false,
        isTurnInFlight: () => false,
        hasLiveSession: () => true,
        currentSessionId: () => 'sdk-sess',
        activeModelId: () => 'model-a',
        abortCurrentTurn: async () => false,
        shutdown: () => {},
        shutdownAndWait: async () => {},
        pushUserTurn: () => {},
      };
    },
  });
  let visibility = 'owner';
  orchestrator._nativeCardTracker = new NativeSubAgentCardTracker({
    relay: ownerOnlyTrackerRelay(() => relay, conversations, OWNER),
    publicRelay: publicTrackerRelay(() => relay, conversations, OWNER),
    visibility: () => visibility,
    conversations, botMessages, events,
    cardTarget: (cid) => { cardTargetCalls++; return cid.startsWith('test.') ? 'drop' : cid; },
    shouldTrack: () => false,
    intervalMs: 15,
    now: () => now,
  });
  t.after(() => orchestrator._nativeCardTracker.dispose());

  const waitFor = async (fn) => {
    for (let i = 0; i < 80; i++) {
      if (fn()) return;
      await new Promise(r => setTimeout(r, 15));
    }
    assert.fail('timed out waiting for progress card update');
  };

  // 1. Test chat is rejected; idle conversation gives guidance without arming future turns.
  const testReply = await orchestrator.runTeamsCommand(testConvId, 'progress', '');
  assert.equal(testReply.ok, false);
  assert.match(testReply.text, /test chats/i);

  const idleReply = await orchestrator.runTeamsCommand(progConvId, 'progress', '');
  assert.equal(idleReply.ok, true);
  assert.match(idleReply.text, /No active turn/i);

  // 2. Standby turn stays silent (and defers cardTarget), then /progress arms and posts immediately.
  orchestrator.getOrCreateWorker(conversations.getEffective(progConvId));
  workerOpts.onTurnStart({ source: 'teams', originEventId: 'ev-1' });
  workerOpts.onTurnEvent({
    type: 'tool.execution_start',
    data: { toolCallId: 'step-1', toolName: 'view', toolTitle: 'Read config' },
    timestamp: '2026-12-19T09:05:00Z',
  });
  assert.equal(cardTargetCalls, 0);
  assert.equal(ownerSent.length, 0);

  const progReply = await orchestrator.runTeamsCommand(progConvId, 'progress', '');
  assert.equal(progReply.ok, true);
  assert.match(progReply.text, /enabled for this turn \(owner-only\)/i);
  assert.equal(ownerSent.length, 1);
  assert.match(JSON.stringify(ownerSent[0].card), /Read config/);

  // 3. Second /progress refreshes immediately bypassing edit throttle; turn completion closes the card.
  const refreshReply = await orchestrator.runTeamsCommand(progConvId, 'progress', '');
  assert.equal(refreshReply.ok, true);
  assert.match(refreshReply.text, /refreshed for this turn/i);
  assert.equal(ownerEdited.length, 1);

  await workerOpts.onTurnEnd({ source: 'teams' }, false);
  await waitFor(() => ownerEdited.length === 2);
  assert.match(JSON.stringify(ownerEdited[1].card), /COMPLETED/);

  // 4. Subsequent turn stays silent because saved setting was not mutated.
  assert.equal(orchestrator.getMainAgentTrackerEnabled(progConvId), false);
  workerOpts.onTurnStart({ source: 'teams' });
  now += 60_000;
  await new Promise(r => setTimeout(r, 40));
  assert.equal(ownerSent.length, 1);
  await workerOpts.onTurnEnd({ source: 'teams' }, false);

  // 5. Public visibility keeps header generic when arming a standby card.
  visibility = 'public';
  const pubCall = orchestrator._nativeCardTracker.startMainTurn(progConvId, 'Sample Bot', 'model-a', 'Private secret title', { armed: false });
  const pubRes = await orchestrator._nativeCardTracker.enableAndFlushMainTurn(progConvId);
  assert.deepEqual(pubRes, { ok: true, action: 'posted', visibility: 'public' });
  assert.equal(publicSent.length, 1);
  assert.doesNotMatch(JSON.stringify(publicSent[0].activity), /Private secret title/);
  orchestrator._nativeCardTracker.finishMainTurn(progConvId, pubCall, 'completed');
});
