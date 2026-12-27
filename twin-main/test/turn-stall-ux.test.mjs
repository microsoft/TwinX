// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { openDb, migrate } from '../dist/db.js';
import { Orchestrator } from '../dist/agent/orchestrator.js';
import { ConversationWorker } from '../dist/agent/worker.js';
import { NativeSubAgentCardTracker } from '../dist/agent/native-subagent-card.js';
import {
  TurnStallNoticeTracker,
  formatCompactionPhaseStatus,
  formatModelRetryPhaseStatus,
  formatTurnStallNotice,
  isMainModelFailureEvent,
  isTurnBlockingCompactionEvent,
} from '../dist/agent/turn-stall-notice.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { SessionsRepo } from '../dist/repo/sessions.js';
import { EventsRepo } from '../dist/repo/events.js';
import { ReplyResultsRepo } from '../dist/repo/reply-results.js';
import { PendingEventsRepo } from '../dist/repo/pending-events.js';
import { BotMessagesRepo } from '../dist/repo/bot-messages.js';
import { ConversationMembersRepo } from '../dist/repo/conversation-members.js';
import { MainAgentOverridesRepo } from '../dist/repo/main-agent-overrides.js';
import { GlobalUsersRepo } from '../dist/repo/global-users.js';
import { SchedulesRepo } from '../dist/schedule/repo.js';

const CONV = 'a:turn-stall-ux-test';
const OWNER_AAD_ID = '00000000-0000-4000-8000-000000000001';
const waitFor = async (predicate, timeoutMs = 2_000) => {
  const start = Date.now();
  while (Date.now() - start < timeoutMs) {
    if (predicate()) return;
    await new Promise(resolve => setTimeout(resolve, 10));
  }
  assert.fail('timed out waiting for condition');
};
const cardBody = activity => activity.attachments[0].content.body;

function cardFixture({ now, visibility = () => 'owner' } = {}) {
  const posts = [];
  const edits = [];
  const rows = new Map();
  const events = [];
  const makeRelay = vis => ({
    ownerAadId: 'owner-oid',
    visibility: vis,
    sendActivity: async req => {
      posts.push(req);
      return { messageId: `card-${posts.length}` };
    },
    updateActivity: async req => {
      edits.push(req);
      return { messageId: req.messageId };
    },
  });
  const tracker = new NativeSubAgentCardTracker({
    relay: makeRelay('owner'),
    publicRelay: makeRelay('public'),
    visibility,
    conversations: {
      get: id => id === CONV ? { id, enabled: 1, serviceUrl: 'https://example.invalid/', tenantId: 'tenant' } : null,
      getEffective: id => id === CONV ? { id, enabled: 1, serviceUrl: 'https://example.invalid/', tenantId: 'tenant' } : null,
    },
    botMessages: {
      findLatestByRef: ref => rows.get(ref) ?? null,
      record: input => rows.set(input.ref, input),
      recordEdit: () => {},
    },
    events: {
      append: input => {
        const row = { ...input, id: `evt-${events.length + 1}` };
        events.push(row);
        return row;
      },
    },
    cardTarget: () => CONV,
    shouldTrack: () => false,
    intervalMs: 15,
    now,
  });
  return { tracker, posts, edits, events };
}

function orchestratorFixture({ monologueFilterMode = 'on', compactionDelayMs = 25 } = {}) {
  const db = openDb(':memory:');
  migrate(db);
  const conversations = new ConversationsRepo(db);
  const sessions = new SessionsRepo(db);
  const events = new EventsRepo(db);
  const replyResults = new ReplyResultsRepo(db);
  const pendingEvents = new PendingEventsRepo(db);
  const botMessages = new BotMessagesRepo(db);
  const members = new ConversationMembersRepo(db);
  const mainOverrides = new MainAgentOverridesRepo(db);
  const users = new GlobalUsersRepo(db);
  const schedules = new SchedulesRepo(db);
  conversations.upsertOnActivity({
    id: CONV,
    kind: 'personal',
    serviceUrl: 'https://example.invalid/connector/',
    tenantId: 'tenant-1',
    displayNameHint: 'Owner 1:1',
  });
  conversations.setEnabled(CONV, true);

  const sent = [];
  const relay = {
    sendActivity: async req => {
      sent.push(req);
      return { messageId: `teams-msg-${sent.length}` };
    },
    updateActivity: async req => ({ messageId: req.messageId }),
    deleteActivity: async () => ({}),
  };

  let emitSdk = () => {};
  const sends = [];
  let sessionSeq = 0;
  const sessionFactory = async () => {
    const sid = `sdk-sess-${++sessionSeq}`;
    let mode = 'interactive';
    return {
      sessionId: sid,
      on: cb => { emitSdk = cb; return () => {}; },
      getEvents: async () => [],
      send: async msg => { sends.push(msg); },
      abort: async () => {},
      disconnect: async () => {},
      setModel: async () => {},
      rpc: {
        agent: { getCurrent: async () => ({ agent: undefined }), deselect: async () => {}, select: async () => {} },
        mode: {
          set: async value => { mode = value.mode; return { status: 'changed', modeApplied: true }; },
          get: async () => mode,
        },
        permissions: { getMode: async () => ({ mode: 'manual' }) },
      },
    };
  };

  const orchestrator = new Orchestrator({
    ownerAadId: OWNER_AAD_ID,
    ownerUpn: 'owner@example.com',
    botAppId: '00000000-0000-4000-8000-000000000002',
    botName: 'Twin',
    workspaceDir: process.cwd(),
    monologueFilterMode,
    mainAgentTrackerEnabled: false,
    turnStallCompactionDelayMs: compactionDelayMs,
    conversations,
    sessions,
    events,
    replyResults,
    pendingEvents,
    botMessages,
    members,
    mainOverrides,
    users,
    schedules,
    relay,
    createWorker: opts => new ConversationWorker({ ...opts, sessionFactory }),
  });

  let inboundSeq = 0;
  const sendInbound = async text => {
    const id = `in-${++inboundSeq}`;
    await orchestrator.handle({
      conversationId: CONV,
      kind: 'personal',
      provenanceSource: 'teams',
      eventSource: 'user',
      actorAadId: OWNER_AAD_ID,
      actorName: 'Owner',
      text,
      activityId: id,
      serviceUrl: 'https://example.invalid/connector/',
      tenantId: 'tenant-1',
    });
    return id;
  };

  return {
    orchestrator,
    sent,
    events,
    replyResults,
    sends,
    sendInbound,
    emit: event => emitSdk(event),
    cleanup: async () => {
      await orchestrator.shutdown();
      db.close();
    },
  };
}

test('main-agent progress card surfaces compaction and model retry states without leaking raw errors', async () => {
  let now = 0;
  const secret = 'Bearer SUPER_SECRET_UPSTREAM_TOKEN';
  const f = cardFixture({ now: () => now, visibility: () => 'public' });
  try {
    const callId = f.tracker.startMainTurn(CONV, 'Twin', 'example-model');
    assert.ok(callId);

    // Sub-agent and MCP sampling failures must not affect main card status.
    f.tracker.onMainEvent(CONV, callId, {
      type: 'model.call_failure',
      data: { source: 'subagent', statusCode: 413, errorMessage: secret },
    });
    f.tracker.onMainEvent(CONV, callId, {
      type: 'model.call_failure',
      data: { source: 'mcp_sampling', statusCode: 500, errorMessage: secret },
    });
    now = 36_000;
    await new Promise(resolve => setTimeout(resolve, 40));
    assert.equal(f.posts.length, 0, 'ignored sub-agent failures do not shorten the 50s no-tool quiet window');

    // Turn-blocking compaction surfaces on the main card after 35s quiet window.
    f.tracker.onMainEvent(CONV, callId, {
      type: 'session.compaction_start',
      data: { trigger: 'context_limit_retry' },
    });
    // Summarizer failure during compaction must not clobber active compaction status.
    f.tracker.onMainEvent(CONV, callId, {
      type: 'model.call_failure',
      data: { source: 'top_level', interactionType: 'conversation-compaction', statusCode: 413, errorMessage: secret },
    });
    await waitFor(() => f.posts.length === 1);
    assert.match(cardBody(f.posts[0].activity)[2].text, /Compacting conversation context \(context limit retry\)/);

    // Compaction completion clears the phaseStatus and updates the posted card.
    f.tracker.onMainEvent(CONV, callId, {
      type: 'session.compaction_complete',
      data: { success: true },
    });
    now = 56_000;
    await waitFor(() => f.edits.length === 1);
    assert.equal(cardBody(f.edits[0].activity)[2].text, 'Current activity · Waiting for the next execution step.');

    // Main-loop model.call_failure updates the card with safe attempt + HTTP code only.
    f.tracker.onMainEvent(CONV, callId, {
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 1, statusCode: 413, errorMessage: secret },
    });
    now = 76_000;
    await waitFor(() => f.edits.length === 2);
    assert.match(cardBody(f.edits[1].activity)[2].text, /Retrying model call \(attempt 2 · HTTP 413\)/);

    // Healthy assistant progress clears retry status back to normal.
    f.tracker.onMainEvent(CONV, callId, {
      type: 'assistant.message_delta',
      data: { deltaContent: 'Recovered response' },
    });
    now = 96_000;
    await waitFor(() => f.edits.length === 3);
    assert.equal(cardBody(f.edits[2].activity)[2].text, 'Current activity · Waiting for the next execution step.');

    f.tracker.finishMainTurn(CONV, callId, 'completed');
    await waitFor(() => f.edits.length === 4);
    assert.doesNotMatch(JSON.stringify([...f.posts, ...f.edits]), new RegExp(secret));
  } finally {
    f.tracker.dispose();
  }
});

test('TurnStallNoticeTracker keeps transient retries and quick compactions silent, and caps persistent stalls to one notice per turn', async () => {
  const notices = [];
  const secret = 'TOP_SECRET_PROVIDER_PAYLOAD';
  const tracker = new TurnStallNoticeTracker({
    onNotice: notice => { notices.push(notice); },
    compactionDelayMs: 25,
  });
  try {
    // 1. Single transient retry + recovery + another single transient retry stays silent.
    tracker.startTurn(CONV);
    tracker.onEvent(CONV, {
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 0, statusCode: 503, errorMessage: secret },
    });
    tracker.onEvent(CONV, { type: 'assistant.message_delta', data: { deltaContent: 'ok' } });
    tracker.onEvent(CONV, {
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 0, statusCode: 503, errorMessage: secret },
    });
    // Background threshold compaction and quick turn-blocking compaction stay silent.
    tracker.onEvent(CONV, { type: 'session.compaction_start', data: { trigger: 'threshold' } });
    await new Promise(resolve => setTimeout(resolve, 45));
    tracker.onEvent(CONV, { type: 'session.compaction_complete', data: { success: true } });
    tracker.onEvent(CONV, { type: 'session.compaction_start', data: { trigger: 'context_limit_retry' } });
    tracker.onEvent(CONV, { type: 'session.compaction_complete', data: { success: true } });
    await new Promise(resolve => setTimeout(resolve, 45));
    // Sub-agent / MCP sampling failures stay silent.
    tracker.onEvent(CONV, { type: 'model.call_failure', data: { source: 'subagent', retryAttempt: 3, statusCode: 413 } });
    tracker.onEvent(CONV, { type: 'model.call_failure', data: { source: 'mcp_sampling', retryAttempt: 3, statusCode: 413 } });
    assert.equal(notices.length, 0);
    tracker.endTurn(CONV);

    // 2. 413 attempt 0 -> persistent context_limit_retry compaction -> 5 retries => exactly 1 notice.
    tracker.startTurn(CONV);
    tracker.onEvent(CONV, {
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 0, statusCode: 413, errorMessage: secret },
    });
    assert.equal(notices.length, 0);
    tracker.onEvent(CONV, { type: 'session.compaction_start', data: { trigger: 'context_limit_retry' } });
    await waitFor(() => notices.length === 1);
    assert.equal(notices[0].reason, 'compaction');
    assert.match(notices[0].text, /compacting conversation context/i);
    assert.match(notices[0].text, /\/stop/);
    assert.match(notices[0].text, /\/restart/);
    assert.doesNotMatch(notices[0].text, new RegExp(secret));

    tracker.onEvent(CONV, { type: 'session.compaction_complete', data: { success: false } });
    for (let attempt = 1; attempt <= 5; attempt++) {
      tracker.onEvent(CONV, {
        type: 'model.call_failure',
        data: { source: 'top_level', retryAttempt: attempt, statusCode: 413, errorMessage: secret },
      });
    }
    assert.equal(notices.length, 1, 'subsequent retries in the same turn must not emit a second notice');
    tracker.endTurn(CONV);

    // 3. Next turn resets state cleanly; repeated retries emit 1 fresh notice with safe status code.
    tracker.startTurn(CONV);
    tracker.onEvent(CONV, {
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 0, statusCode: 413, errorMessage: secret },
    });
    assert.equal(notices.length, 1);
    tracker.onEvent(CONV, {
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 1, statusCode: 413, errorMessage: secret },
    });
    await waitFor(() => notices.length === 2);
    assert.equal(notices[1].reason, 'model_retry');
    assert.match(notices[1].text, /attempt 2 · HTTP 413/);
    assert.match(notices[1].text, /\/stop/);
    assert.match(notices[1].text, /\/restart/);
    assert.doesNotMatch(notices[1].text, new RegExp(secret));

    // 4. Aborting/stopping cancels an armed compaction timer so it never fires late.
    tracker.startTurn(CONV);
    tracker.onEvent(CONV, { type: 'session.compaction_start', data: { execution: 'turn_blocking' } });
    tracker.stopConversation(CONV);
    await new Promise(resolve => setTimeout(resolve, 45));
    assert.equal(notices.length, 2);
  } finally {
    tracker.dispose();
  }
});

test('Orchestrator bypasses monologue-filter hold for one coalesced stall notice per turn and resets across turns and restarts', async () => {
  const f = orchestratorFixture({ monologueFilterMode: 'on', compactionDelayMs: 25 });
  const secret = 'SENSITIVE_UPSTREAM_BODY_TEXT';
  try {
    // Turn 1: single transient failure stays quiet under monologue-filter="on"; repeated retry posts 1 notice.
    const origin1 = await f.sendInbound('Turn 1 request');
    await waitFor(() => f.sends.length === 1);

    f.emit({
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 0, statusCode: 503, errorMessage: secret },
    });
    await new Promise(resolve => setTimeout(resolve, 40));
    assert.equal(f.sent.length, 0, 'single transient retry stays quiet under monologue-filter="on"');

    f.emit({
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 1, statusCode: 413, errorMessage: secret },
    });
    await waitFor(() => f.sent.length === 1);
    assert.match(f.sent[0].activity.text, /hit repeated model call failures \(attempt 2 · HTTP 413\)/i);
    assert.doesNotMatch(f.sent[0].activity.text, /retrying/i);
    assert.match(f.sent[0].activity.text, /\/stop/);
    assert.match(f.sent[0].activity.text, /\/restart/);
    assert.doesNotMatch(f.sent[0].activity.text, new RegExp(secret));

    // Additional retries in Turn 1 must not send another Teams notice.
    f.emit({
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 2, statusCode: 413, errorMessage: secret },
    });
    f.emit({ type: 'session.compaction_start', data: { trigger: 'context_limit_retry' } });
    await new Promise(resolve => setTimeout(resolve, 45));
    assert.equal(f.sent.length, 1);

    // Model recovers and sends the real business reply — stall notice is excluded from replyResults.
    f.emit({ type: 'assistant.message', data: { content: '<reply>Recovered Turn 1 answer</reply>' } });
    f.emit({ type: 'session.task_complete', id: 'turn1-done', data: {} });
    f.emit({ type: 'assistant.idle', data: {} });
    f.emit({ type: 'session.idle', data: {} });
    await waitFor(() => f.sent.length === 2);
    assert.equal(f.sent[1].activity.text, 'Recovered Turn 1 answer');
    await waitFor(() => f.replyResults.resultForOrigin(CONV, origin1)?.blocks?.length === 1);
    assert.deepEqual(f.replyResults.resultForOrigin(CONV, origin1)?.blocks, ['Recovered Turn 1 answer']);

    // Turn 2: persistent turn_blocking compaction posts 1 fresh notice bypassing monologue-filter="on".
    await f.sendInbound('Turn 2 request');
    await waitFor(() => f.sends.length === 2);
    assert.doesNotMatch(f.sends[1].prompt, /Still working/, 'operational stall notices must not enter next-turn model backlog');
    f.emit({ type: 'session.compaction_start', data: { trigger: 'context_limit_retry' } });
    await waitFor(() => f.sent.length === 3);
    assert.match(f.sent[2].activity.text, /compacting conversation context/i);
    assert.match(f.sent[2].activity.text, /\/stop/);
    assert.match(f.sent[2].activity.text, /\/restart/);

    // Abort Turn 2 cleanly (as /stop does) and verify Turn 3 opens as a fresh turn.
    await f.orchestrator.abortWorkerTurn(CONV);
    f.emit({ type: 'abort', data: { reason: 'user_initiated' } });
    f.emit({ type: 'assistant.idle', data: { aborted: true } });
    f.emit({ type: 'session.idle', data: {} });
    await new Promise(resolve => setTimeout(resolve, 40));

    // Turn 3: worker restart cancels an in-flight compaction timer before it can fire.
    await f.sendInbound('Turn 3 request');
    await waitFor(() => f.sends.length === 3);
    assert.doesNotMatch(f.sends[2].prompt, /Still working/, 'operational stall notices must not enter Turn 3 model backlog');
    f.emit({ type: 'session.compaction_start', data: { trigger: 'context_limit_retry' } });
    await f.orchestrator.shutdownWorkerDetailed(CONV, { reason: 'worker-restart' });
    await new Promise(resolve => setTimeout(resolve, 50));
    assert.equal(f.sent.length, 3, 'restarting the worker cancels armed compaction notices');
  } finally {
    await f.cleanup();
  }
});

test('stall helper classification and formatting helpers enforce safe bounds', () => {
  assert.equal(isMainModelFailureEvent({ type: 'model.call_failure', data: { source: 'top_level' } }), true);
  assert.equal(isMainModelFailureEvent({ type: 'model.call_failure', data: { source: 'subagent' } }), false);
  assert.equal(isMainModelFailureEvent({ type: 'model.call_failure', data: { source: 'mcp_sampling' } }), false);
  assert.equal(isMainModelFailureEvent({ type: 'model.call_failure', agentId: 'child', data: { source: 'top_level' } }), false);
  assert.equal(isMainModelFailureEvent({ type: 'model.call_failure', data: { source: 'top_level', interactionType: 'conversation-compaction' } }), false);

  assert.equal(isTurnBlockingCompactionEvent({ type: 'session.compaction_start', data: { trigger: 'context_limit_retry' } }), true);
  assert.equal(isTurnBlockingCompactionEvent({ type: 'session.compaction_start', data: { execution: 'turn_blocking', trigger: 'threshold' } }), true);
  assert.equal(isTurnBlockingCompactionEvent({ type: 'session.compaction_start', data: { trigger: 'threshold' } }), false);
  assert.equal(isTurnBlockingCompactionEvent({ type: 'session.compaction_start', data: { trigger: 'manual' } }), false);

  assert.equal(formatCompactionPhaseStatus({ trigger: 'context_limit_retry' }), 'Compacting conversation context (context limit retry)…');
  assert.equal(formatCompactionPhaseStatus({ trigger: 'threshold' }), 'Compacting conversation context…');
  assert.equal(formatModelRetryPhaseStatus(2, 413), 'Retrying model call (attempt 2 · HTTP 413)…');
  assert.equal(formatModelRetryPhaseStatus(2, 9999), 'Retrying model call (attempt 2)…');
  assert.match(formatTurnStallNotice({ reason: 'model_retry', attempt: 3, statusCode: 503 }), /retrying the model call \(attempt 3 · HTTP 503\)/);
  assert.match(formatTurnStallNotice({ reason: 'model_retry', attempt: 2, statusCode: 503, confirmedRetry: false }), /hit repeated model call failures \(attempt 2 · HTTP 503\)/);
  assert.doesNotMatch(formatTurnStallNotice({ reason: 'model_retry', attempt: 2, statusCode: 503, confirmedRetry: false }), /retrying/i);
  assert.doesNotMatch(formatTurnStallNotice({ reason: 'model_retry', attempt: 3, statusCode: 9999 }), /HTTP/);
});

test('Orchestrator does not open a new Teams channel post for unbound provisional twin.pending channel threads', async () => {
  const f = orchestratorFixture({ monologueFilterMode: 'on', compactionDelayMs: 25 });
  const channelRoot = '19:channel-root@thread.tacv2';
  const occId = 'occ-pending-stall-1';
  const pendingConv = `${channelRoot};messageid=twin.pending.${occId}`;
  try {
    const convs = f.orchestrator.opts.conversations;
    convs.upsertOnActivity({
      id: channelRoot,
      kind: 'channel',
      serviceUrl: 'https://example.invalid/connector/',
      tenantId: 'tenant-1',
      displayNameHint: 'Test Channel',
    });
    convs.setEnabled(channelRoot, true);
    convs.upsertOnActivity({
      id: pendingConv,
      kind: 'channel',
      serviceUrl: 'https://example.invalid/connector/',
      tenantId: 'tenant-1',
      displayNameHint: 'Pending New Post',
    });
    convs.setEnabled(pendingConv, true);
    f.orchestrator.opts.schedules.createOccurrence(occId, null, channelRoot);

    await f.orchestrator.handle({
      conversationId: pendingConv,
      kind: 'channel',
      provenanceSource: 'schedule',
      eventSource: 'schedule',
      actorName: 'Schedule',
      text: 'Scheduled channel new_post task',
      activityId: 'sched-in-1',
      occurrenceId: occId,
      serviceUrl: 'https://example.invalid/connector/',
      tenantId: 'tenant-1',
    });
    await waitFor(() => f.sends.length === 1);

    // Prolonged turn_blocking compaction before any business reply must stay local-only.
    f.emit({ type: 'session.compaction_start', data: { trigger: 'context_limit_retry' } });
    await waitFor(() => f.events.recent(pendingConv, 20).some(ev => {
      try { return JSON.parse(ev.rawJson).op === 'turn-stall-notice'; } catch { return false; }
    }));
    assert.equal(f.sent.length, 0, 'stall notice must not open a new public Teams post for an unbound twin.pending thread');
    assert.equal(f.orchestrator.opts.schedules.getOccurrence(occId)?.teamsThreadId ?? null, null, 'occurrence must stay unbound');
  } finally {
    await f.cleanup();
  }
});

for (const monologueFilterMode of ['auto-delete', 'off']) {
  test(`Orchestrator suppresses raw per-retry model.call_failure under monologue-filter="${monologueFilterMode}" while preserving stall notice and terminal session.error`, async () => {
    const f = orchestratorFixture({ monologueFilterMode, compactionDelayMs: 25 });
    const secret = 'UPSTREAM_RAW_SECRET_TOKEN';
    try {
      await f.sendInbound(`Retry request (${monologueFilterMode})`);
      await waitFor(() => f.sends.length === 1);

      // Attempt 0: transient failure must stay silent (no raw error post).
      f.emit({
        type: 'model.call_failure',
        data: { source: 'top_level', retryAttempt: 0, statusCode: 503, errorMessage: secret },
      });
      await new Promise(resolve => setTimeout(resolve, 40));
      assert.equal(f.sent.length, 0, `single transient retry must stay quiet under monologue-filter="${monologueFilterMode}"`);

      // Attempt 1: emits only the coalesced safe stall notice, never raw errorMessage.
      f.emit({
        type: 'model.call_failure',
        data: { source: 'top_level', retryAttempt: 1, statusCode: 413, errorMessage: secret },
      });
      await waitFor(() => f.sent.length === 1);
      assert.match(f.sent[0].activity.text, /hit repeated model call failures \(attempt 2 · HTTP 413\)/i);
      assert.doesNotMatch(f.sent[0].activity.text, /retrying/i);
      assert.doesNotMatch(f.sent[0].activity.text, /Copilot model call failed/i);
      assert.doesNotMatch(f.sent[0].activity.text, new RegExp(secret));

      // Attempt 2: no additional notice or raw failure post.
      f.emit({
        type: 'model.call_failure',
        data: { source: 'top_level', retryAttempt: 2, statusCode: 413, errorMessage: secret },
      });
      await new Promise(resolve => setTimeout(resolve, 40));
      assert.equal(f.sent.length, 1);

      // Recovery delivers only the business answer.
      f.emit({ type: 'assistant.message', data: { content: '<reply>Recovered answer</reply>' } });
      f.emit({ type: 'session.task_complete', id: `recover-${monologueFilterMode}`, data: {} });
      f.emit({ type: 'assistant.idle', data: {} });
      f.emit({ type: 'session.idle', data: {} });
      await waitFor(() => f.sent.length === 2);
      assert.equal(f.sent[1].activity.text, 'Recovered answer');

      // Terminal session.error after a retry still delivers a user-facing failure reply.
      await f.sendInbound(`Terminal failure request (${monologueFilterMode})`);
      await waitFor(() => f.sends.length === 2);
      f.emit({
        type: 'model.call_failure',
        data: { source: 'top_level', retryAttempt: 0, statusCode: 502, errorMessage: secret },
      });
      await new Promise(resolve => setTimeout(resolve, 30));
      assert.equal(f.sent.length, 2);
      f.emit({ type: 'session.error', data: { message: 'Upstream terminal failure' } });
      await waitFor(() => f.sent.length === 3);
      assert.match(f.sent[2].activity.text, /Sorry — Copilot hit an error: Upstream terminal failure/);
    } finally {
      await f.cleanup();
    }
  });
}

test('Orchestrator never flushes verbose (>1000-char) model.call_failure errors or post-reply background failures under monologue-filter="on"', async () => {
  const f = orchestratorFixture({ monologueFilterMode: 'on', compactionDelayMs: 25 });
  const secret = 'VERBOSE_UPSTREAM_SECRET_PAYLOAD';
  const verboseError = `${secret}: ${'E'.repeat(1100)}`;
  try {
    // Scenario A: >1000-char errorMessage across retries must not trigger MonologueBuffer isSubstantialInterim flush.
    await f.sendInbound('Verbose retry turn');
    await waitFor(() => f.sends.length === 1);
    f.emit({
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 0, statusCode: 502, errorMessage: verboseError },
    });
    f.emit({
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 1, statusCode: 502, errorMessage: verboseError },
    });
    await waitFor(() => f.sent.length === 1);
    assert.match(f.sent[0].activity.text, /hit repeated model call failures \(attempt 2 · HTTP 502\)/i);
    assert.doesNotMatch(f.sent[0].activity.text, /retrying/i);
    assert.doesNotMatch(f.sent[0].activity.text, new RegExp(secret));

    f.emit({ type: 'assistant.message', data: { content: '<reply>Recovered</reply>' } });
    f.emit({ type: 'session.task_complete', id: 'verbose-done', data: {} });
    f.emit({ type: 'assistant.idle', data: {} });
    f.emit({ type: 'session.idle', data: {} });
    await waitFor(() => f.sent.length === 2);
    assert.equal(f.sent[1].activity.text, 'Recovered');
    await new Promise(resolve => setTimeout(resolve, 40));
    assert.equal(f.sent.length, 2, 'only coalesced stall notice + recovered reply should be sent');

    // Scenario B: post-reply non-main model.call_failure (conversation-compaction & mcp_sampling)
    // must not post a spurious second Teams message or leak raw errorMessage at turn end.
    await f.sendInbound('Healthy turn with background failure');
    await waitFor(() => f.sends.length === 2);
    f.emit({ type: 'assistant.message', data: { content: '<reply>Normal answer</reply>' } });
    f.emit({
      type: 'model.call_failure',
      data: {
        source: 'top_level',
        interactionType: 'conversation-compaction',
        statusCode: 503,
        errorMessage: 'COMPACTION_RAW_ERROR_SECRET',
      },
    });
    f.emit({
      type: 'model.call_failure',
      data: {
        source: 'mcp_sampling',
        statusCode: 500,
        errorMessage: 'MCP_SAMPLING_RAW_ERROR_SECRET',
      },
    });
    f.emit({ type: 'session.task_complete', id: 'bg-done', data: {} });
    f.emit({ type: 'assistant.idle', data: {} });
    f.emit({ type: 'session.idle', data: {} });
    await waitFor(() => f.sent.length === 3);
    assert.equal(f.sent[2].activity.text, 'Normal answer');
    await new Promise(resolve => setTimeout(resolve, 50));
    assert.equal(f.sent.length, 3, 'post-reply background model.call_failure must not emit a second message');
  } finally {
    await f.cleanup();
  }
});

test('TurnStallNoticeTracker handles CLI 1.0.125 2-attempt slow-stream cutoff and suppresses false retry notices on terminal failures', async () => {
  const notices = [];
  const tracker = new TurnStallNoticeTracker({
    onNotice: notice => { notices.push(notice); },
    compactionDelayMs: 25,
    retryNoticeDelayMs: 50,
  });
  try {
    // 1. CLI 1.0.125 slow-stream sequence: 600s failure -> assistant.turn_retry -> immediate 1 coalesced notice;
    //    terminal 2nd failure -> assistant.turn_end -> session.error emits NO second notice.
    tracker.startTurn(CONV);
    tracker.onEvent(CONV, {
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 0, durationMs: 600_016, errorMessage: 'Native model HTTP stream timed out' },
    });
    assert.equal(notices.length, 0, 'slow 1st failure stays quiet until retry is confirmed');
    tracker.onEvent(CONV, {
      type: 'assistant.turn_retry',
      data: { turnId: '30', reason: 'streaming_error' },
    });
    assert.equal(notices.length, 1, 'slow 1st failure surfaces coalesced notice immediately on assistant.turn_retry');
    assert.equal(notices[0].reason, 'model_retry');
    assert.equal(notices[0].attempt, 2);
    assert.match(notices[0].text, /retrying the model call \(attempt 2\)/i);

    tracker.onEvent(CONV, {
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 1, durationMs: 600_004, errorMessage: 'Native model HTTP stream timed out' },
    });
    tracker.onEvent(CONV, { type: 'assistant.turn_end', data: { turnId: '30' } });
    tracker.onEvent(CONV, { type: 'session.error', data: { turnId: '30', message: 'stopped after 2 attempts' } });
    await new Promise(resolve => setTimeout(resolve, 80));
    assert.equal(notices.length, 1, 'terminal 2nd failure must not emit a duplicate notice');

    // 2. Fast 1st failure + assistant.turn_retry stays quiet; terminal 2nd failure followed by assistant.turn_end
    //    and session.error must NOT post a false "Copilot is retrying" notice.
    tracker.startTurn(CONV);
    tracker.onEvent(CONV, {
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 0, durationMs: 5_000, statusCode: 503 },
    });
    tracker.onEvent(CONV, { type: 'assistant.turn_retry', data: { turnId: '31', reason: 'streaming_error' } });
    assert.equal(notices.length, 1, 'fast single transient retry stays quiet');
    tracker.onEvent(CONV, {
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 1, durationMs: 5_000, statusCode: 503 },
    });
    tracker.onEvent(CONV, { type: 'assistant.turn_end', data: { turnId: '31' } });
    tracker.onEvent(CONV, { type: 'session.error', data: { turnId: '31', message: 'terminal failure' } });
    await new Promise(resolve => setTimeout(resolve, 80));
    assert.equal(notices.length, 1, 'terminal 2nd failure cancelled by assistant.turn_end/session.error emits no false retry notice');

    // 3. Terminal 2nd failure going straight to session.shutdown (without assistant.turn_end) emits no false retry notice.
    tracker.startTurn(CONV);
    tracker.onEvent(CONV, {
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 0, durationMs: 1_000, statusCode: 502 },
    });
    tracker.onEvent(CONV, {
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 1, durationMs: 1_000, statusCode: 502 },
    });
    tracker.onEvent(CONV, { type: 'session.shutdown', data: {} });
    await new Promise(resolve => setTimeout(resolve, 80));
    assert.equal(notices.length, 1, 'terminal 2nd failure cancelled by session.shutdown emits no false retry notice');

    // 4. Slow 1st failure that terminates WITHOUT assistant.turn_retry stays completely silent.
    tracker.startTurn(CONV);
    tracker.onEvent(CONV, {
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 0, durationMs: 600_000 },
    });
    tracker.onEvent(CONV, { type: 'assistant.turn_end', data: { turnId: '32' } });
    tracker.onEvent(CONV, { type: 'session.error', data: { turnId: '32', message: 'terminal single failure' } });
    await new Promise(resolve => setTimeout(resolve, 80));
    assert.equal(notices.length, 1, 'terminal slow 1st failure without retry emits no false retry notice');

    // 5. Boundary: durationMs just below 60s (59_999) + assistant.turn_retry stays silent;
    //    sub-agent assistant.turn_retry after a slow main failure does NOT trigger a main notice.
    tracker.startTurn(CONV);
    tracker.onEvent(CONV, {
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 0, durationMs: 59_999 },
    });
    tracker.onEvent(CONV, { type: 'assistant.turn_retry', data: { turnId: '33', reason: 'streaming_error' } });
    assert.equal(notices.length, 1, 'durationMs < 60_000 single retry stays silent');
    tracker.endTurn(CONV);

    tracker.startTurn(CONV);
    tracker.onEvent(CONV, {
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 0, durationMs: 600_000 },
    });
    tracker.onEvent(CONV, { type: 'assistant.turn_retry', agentId: 'sub-1', data: { turnId: '34', reason: 'streaming_error' } });
    tracker.onEvent(CONV, { type: 'assistant.turn_retry', data: { turnId: '34', parentToolCallId: 'call-sub-1', reason: 'streaming_error' } });
    assert.equal(notices.length, 1, 'sub-agent assistant.turn_retry must not trigger main retry notice');
    tracker.endTurn(CONV);

    // 6. Two fast failures (retryAttempt 0, 1) each followed by immediate main assistant.turn_retry
    //    flushes the confirmed retry notice labeled with the NEXT attempt (attempt 3).
    tracker.startTurn(CONV);
    tracker.onEvent(CONV, {
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 0, durationMs: 2_000, statusCode: 503 },
    });
    tracker.onEvent(CONV, { type: 'assistant.turn_retry', data: { turnId: '35', reason: 'streaming_error' } });
    assert.equal(notices.length, 1, 'first fast retry stays quiet');
    tracker.onEvent(CONV, {
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 1, durationMs: 2_000, statusCode: 503 },
    });
    tracker.onEvent(CONV, { type: 'assistant.turn_retry', data: { turnId: '35', reason: 'streaming_error' } });
    assert.equal(notices.length, 2, 'second confirmed retry flushes immediately');
    assert.equal(notices[1].attempt, 3);
    assert.match(notices[1].text, /retrying the model call \(attempt 3 · HTTP 503\)/i);
    tracker.endTurn(CONV);
  } finally {
    tracker.dispose();
  }

  // 7. Delayed termination (> default 250ms retryNoticeDelayMs) on unconfirmed fallback timer
  //    never falsely claims "Copilot is retrying" when turn_end/session.error arrives at +320ms.
  const delayedNotices = [];
  const defaultDelayTracker = new TurnStallNoticeTracker({
    onNotice: notice => { delayedNotices.push(notice); },
    compactionDelayMs: 25,
  });
  try {
    defaultDelayTracker.startTurn(CONV);
    defaultDelayTracker.onEvent(CONV, {
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 0, durationMs: 2_000, statusCode: 503 },
    });
    defaultDelayTracker.onEvent(CONV, { type: 'assistant.turn_retry', data: { turnId: '36', reason: 'streaming_error' } });
    assert.equal(delayedNotices.length, 0);
    defaultDelayTracker.onEvent(CONV, {
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 1, durationMs: 2_000, statusCode: 503 },
    });
    await new Promise(resolve => setTimeout(resolve, 320));
    defaultDelayTracker.onEvent(CONV, { type: 'assistant.turn_end', data: { turnId: '36' } });
    defaultDelayTracker.onEvent(CONV, { type: 'session.error', data: { turnId: '36', message: 'delayed terminal failure' } });
    assert.equal(delayedNotices.length, 1);
    assert.match(delayedNotices[0].text, /hit repeated model call failures \(attempt 2 · HTTP 503\)/i);
    assert.doesNotMatch(delayedNotices[0].text, /retrying/i);
  } finally {
    defaultDelayTracker.dispose();
  }
});

test('Orchestrator surfaces timely retry stall notice on CLI 1.0.125 slow-stream retry, avoids false notice on terminal cutoff, and appends /restart hint', async () => {
  const f = orchestratorFixture({ monologueFilterMode: 'on', compactionDelayMs: 25 });
  const cutoffError =
    'Execution failed: Failed to get response from the AI model; stopped after 2 attempts (1201 seconds elapsed) because two attempts both failed after about 600 seconds. Last error: Native model HTTP stream timed out';
  try {
    // Scenario 1: Exact CLI 1.0.125 2-attempt slow-stream cutoff sequence.
    await f.sendInbound('Long-running request');
    await waitFor(() => f.sends.length === 1);

    f.emit({ type: 'assistant.turn_start', data: { turnId: '30' } });
    f.emit({
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 0, durationMs: 600_016, errorMessage: 'Native model HTTP stream timed out' },
    });
    await new Promise(resolve => setTimeout(resolve, 40));
    assert.equal(f.sent.length, 0, 'no notice before retry is confirmed');

    f.emit({ type: 'assistant.turn_retry', data: { turnId: '30', model: 'claude-sonnet-4', reason: 'streaming_error' } });
    await waitFor(() => f.sent.length === 1);
    assert.match(f.sent[0].activity.text, /retrying the model call \(attempt 2\)/i);
    assert.match(f.sent[0].activity.text, /\/stop/);
    assert.match(f.sent[0].activity.text, /\/restart/);

    // Attempt 2 terminal failure -> turn_end -> session.error: no second stall notice, and /restart hint is appended.
    f.emit({
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 1, durationMs: 600_004, errorMessage: 'Native model HTTP stream timed out' },
    });
    f.emit({ type: 'assistant.turn_end', data: { turnId: '30' } });
    f.emit({ type: 'session.error', data: { turnId: '30', message: cutoffError, errorType: 'query' } });
    await waitFor(() => f.sent.length === 2);
    assert.match(f.sent[1].activity.text, /Sorry — Copilot hit an error:.*stopped after 2 attempts/i);
    assert.match(f.sent[1].activity.text, /Recovery hint:.*\/restart.*\/compact.*\/model/);

    // Scenario 2: Fast 2-attempt terminal cutoff emits NO false "Copilot is retrying" notice before session.error.
    await f.sendInbound('Fast terminal cutoff request');
    await waitFor(() => f.sends.length === 2);

    f.emit({ type: 'assistant.turn_start', data: { turnId: '31' } });
    f.emit({
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 0, durationMs: 5_000, errorMessage: 'Native model HTTP stream timed out' },
    });
    f.emit({ type: 'assistant.turn_retry', data: { turnId: '31', model: 'claude-sonnet-4', reason: 'streaming_error' } });
    f.emit({
      type: 'model.call_failure',
      data: { source: 'top_level', retryAttempt: 1, durationMs: 5_000, errorMessage: 'Native model HTTP stream timed out' },
    });
    f.emit({ type: 'assistant.turn_end', data: { turnId: '31' } });
    f.emit({ type: 'session.error', data: { turnId: '31', message: cutoffError, errorType: 'query' } });
    await waitFor(() => f.sent.length === 3);
    assert.match(f.sent[2].activity.text, /Sorry — Copilot hit an error:.*stopped after 2 attempts/i);
    assert.match(f.sent[2].activity.text, /Recovery hint:.*\/restart.*\/compact.*\/model/);
    await new Promise(resolve => setTimeout(resolve, 300));
    assert.equal(f.sent.length, 3, 'no delayed false retry notice may arrive after terminal session.error');
  } finally {
    await f.cleanup();
  }
});
