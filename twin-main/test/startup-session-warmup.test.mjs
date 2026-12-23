// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, readdirSync, readFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { openDb, migrate } from '../dist/db.js';
import { configureLogDir, flushLogsSync } from '../dist/log.js';
import { Orchestrator } from '../dist/agent/orchestrator.js';
import { writeBotPersona } from '../dist/agent-files/index.js';
import { TestChatRegistry } from '../dist/test-chats/registry.js';
import {
  ConversationWorker,
  SESSION_INIT_MCP_DEGRADATION_MARGIN_MS,
  SESSION_INIT_TIMEOUT_CODE,
  SESSION_INIT_TIMEOUT_MS,
} from '../dist/agent/worker.js';
import {
  resetDiscoveredCliMcpServers,
  setDiscoveredCliMcpServers,
} from '../dist/agent/copilot-builtin-plugins.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import {
  RECENT_SESSION_WARMUP_LIMIT,
  RECENT_SESSION_WARMUP_WINDOW_MS,
  SessionsRepo,
} from '../dist/repo/sessions.js';
import { EventsRepo } from '../dist/repo/events.js';
import { PendingEventsRepo } from '../dist/repo/pending-events.js';
import { BotMessagesRepo } from '../dist/repo/bot-messages.js';
import { ConversationMembersRepo } from '../dist/repo/conversation-members.js';
import { LocalHistoryRepo } from '../dist/repo/local-history.js';
import { TestChatEventsRepo } from '../dist/repo/test-chat-events.js';
import { TestChatsRepo } from '../dist/repo/test-chats.js';
import { SchedulesRepo } from '../dist/schedule/repo.js';

function createFixture() {
  const dir = mkdtempSync(join(tmpdir(), 'twin-session-warmup-'));
  const db = openDb(join(dir, 'twin.db'));
  migrate(db);
  const conversations = new ConversationsRepo(db);
  const sessions = new SessionsRepo(db);
  const events = new EventsRepo(db);
  const pendingEvents = new PendingEventsRepo(db);

  return {
    dir,
    db,
    conversations,
    sessions,
    events,
    pendingEvents,
    addConversation(id, sessionId, activityAt, eventAt = activityAt) {
      conversations.upsertOnActivity({
        id,
        kind: 'personal',
        serviceUrl: 'https://example.invalid/connector/',
        tenantId: 'tenant',
        displayNameHint: id,
      });
      db.prepare('UPDATE conversations SET last_event_at = ? WHERE id = ?')
        .run(activityAt, id);
      sessions.upsert(id, sessionId);
      events.append({
        id: `event-${id}`,
        conversationId: id,
        ts: eventAt,
        source: 'user',
        actorKind: 'user',
        kind: 'message',
        text: id,
        raw: {},
      });
    },
    close() {
      db.close();
      rmSync(dir, { recursive: true, force: true });
    },
  };
}

test('recent session query filters only bare channel scopes before cutoff, ordering, and limit', () => {
  const h = createFixture();
  const now = 2_000_000_000_000;
  try {
    for (let i = 0; i < 7; i += 1) {
      const activityAt = now - (i + 1) * 1_000;
      h.addConversation(`conv-${i}`, `sdk-${i}`, activityAt);
    }
    h.addConversation(
      'event-newer-than-conversation',
      'sdk-event-newer',
      now - 20_000,
      now - 500,
    );
    h.addConversation(
      'outside-window',
      'sdk-old',
      now - RECENT_SESSION_WARMUP_WINDOW_MS - 1,
    );
    h.addConversation(
      '19:channel@thread.tacv2',
      'sdk-channel-scope',
      now - 100,
    );
    h.addConversation(
      '19:channel@thread.tacv2;messageid=root-1',
      'sdk-real-thread',
      now - 200,
    );
    h.addConversation(
      '19:channel@thread.tacv2;messageid=twin.pending.occurrence-1',
      'sdk-provisional-thread',
      now - 300,
    );

    const rows = h.sessions.listRecentlyActive(
      now - RECENT_SESSION_WARMUP_WINDOW_MS,
      RECENT_SESSION_WARMUP_LIMIT,
    );

    assert.equal(rows.length, 5);
    assert.deepEqual(
      rows.map((row) => row.conversationId),
      [
        '19:channel@thread.tacv2;messageid=root-1',
        '19:channel@thread.tacv2;messageid=twin.pending.occurrence-1',
        'event-newer-than-conversation',
        'conv-0',
        'conv-1',
      ],
    );
    assert.ok(rows.every((row) => row.latestActivityAt >= now - RECENT_SESSION_WARMUP_WINDOW_MS));
  } finally {
    h.close();
  }
});

test('running workers refresh persona on the next turn and only record changes for active authorization review', t => {
  const h = createFixture();
  t.after(() => h.close());
  const id = 'persona-fixture';
  h.conversations.upsertOnActivity({ id, kind: 'personal', serviceUrl: 'https://example.test', tenantId: 'tenant' });
  const botPersonaPath = join(h.dir, 'bot-persona.md');
  const options = {
    ...h, ownerAadId: 'owner', ownerUpn: 'owner@example.test', botPersonaPath,
    schedules: new SchedulesRepo(h.db), botMessages: new BotMessagesRepo(h.db),
    createWorker: opts => opts, log() {},
  };
  let review = false;
  const host = new Orchestrator({ ...options, messageChecks: {
    status: () => ({ mode: review ? 'on' : 'off' }), enabled: () => review,
  } });
  const registry = new TestChatRegistry({ ...options, testChats: { get: () => ({ baseConversationId: id }) } });
  const main = host.getOrCreateWorker(h.conversations.getEffective(id));
  const sandbox = registry.getOrSpawnWorker('test');
  const revision = () => h.events.authorizationConfiguration(id, 'owner')?.id;
  const initialHard = [main, sandbox].map(worker => worker.getHardSystemPrompt());
  writeBotPersona(botPersonaPath, 'FIRST_PERSONA');
  for (const [i, worker] of [main, sandbox].entries()) {
    const updated = worker.getSystemPrompt();
    assert.match(updated, /FIRST_PERSONA/);
    assert.doesNotMatch(updated, /default-persona:|You are the owner's digital twin/);
    assert.match(updated, /AI assistant/);
    assert.equal(worker.getHardSystemPrompt(), initialHard[i]);
  }
  assert.equal(revision(), undefined);
  review = true;
  main.getSystemPrompt();
  const first = revision();
  assert.ok(first);
  writeBotPersona(botPersonaPath, 'SECOND_PERSONA');
  assert.match(main.getHardSystemPrompt(), /SECOND_PERSONA/);
  assert.equal(revision(), first);
  assert.match(main.getSystemPrompt(), /SECOND_PERSONA/);
  const second = revision();
  assert.notEqual(second, first);
  main.getSystemPrompt();
  assert.equal(revision(), second);
});

test('first recorded history message does not delay Owner steering in main or test-chat workers', async t => {
  const h = createFixture();
  const localHistory = new LocalHistoryRepo(h.db, h.dir);
  t.after(async () => { await localHistory.close(); h.close(); });
  const thread = '19:history@thread.tacv2;messageid=1700000000000';
  h.conversations.upsertOnActivity({ id: thread, kind: 'channel', serviceUrl: 'https://example.test', tenantId: 'tenant' });
  h.conversations.setEnabled(h.conversations.configScopeId(thread), true);
  const listeners = new Set();
  const sends = [];
  let mode = 'interactive';
  const session = {
    sessionId: 'sdk-history-steer',
    rpc: {
      agent: { getCurrent: async () => ({ agent: undefined }), deselect: async () => {}, select: async () => {} },
      mode: { get: async () => mode, set: async value => { mode = value.mode; return { status: 'changed', modeApplied: true }; } },
      permissions: { getMode: async () => ({ mode: 'manual' }) },
    },
    on: handler => { listeners.add(handler); return () => listeners.delete(handler); },
    emit: event => { for (const listener of [...listeners]) listener({ id: `evt-${sends.length}`, ...event }); },
    send: async input => { sends.push(input); return `input-${sends.length}`; },
    setModel: async () => {},
    getEvents: async () => [], abort: async () => {}, disconnect: async () => {},
  };
  let worker;
  let workerOptions;
  const host = new Orchestrator({
    ...h, ownerAadId: 'owner-oid', ownerUpn: 'owner@example.test', localHistory,
    localHistoryEnabled: true, globalMessageProcessingMode: 'steering-open',
    guardrailSetupPromptEnabled: false,
    schedules: new SchedulesRepo(h.db), botMessages: new BotMessagesRepo(h.db),
    members: new ConversationMembersRepo(h.db),
    relay: {
      async sendActivity() { return { messageId: 'reply-1' }; },
      async updateActivity() { return {}; },
      async deleteActivity() { return {}; },
      async sendTyping() { return {}; },
    },
    createWorker: opts => {
      workerOptions = opts;
      worker = new ConversationWorker({ ...opts, sessionFactory: async () => session });
      return worker;
    },
    log() {},
  });
  t.after(() => host.shutdown());
  const waitFor = async fn => {
    for (let i = 0; i < 100; i++) {
      if (fn()) return;
      await new Promise(resolve => setTimeout(resolve, 10));
    }
    assert.fail('timed out waiting for steering condition');
  };
  await host.handle({
    conversationId: thread, kind: 'channel', serviceUrl: 'https://example.test', tenantId: 'tenant',
    text: 'Peer request', activityId: 'peer-1', provenanceSource: 'bot', eventSource: 'bot',
    actorBotId: '22222222-2222-4222-8222-222222222222', actorName: 'Peer', botMentioned: true,
  });
  await waitFor(() => sends.length === 1);
  assert.equal(host.getConversationContext(thread).localHistory.startTimeSource, 'first observed');
  const hard = workerOptions.getHardSystemPrompt();
  session.emit({ type: 'assistant.message', data: { content: '<reply>Working on it</reply>' } });
  await waitFor(() => host.getConversationContext(thread).localHistory.startTimeSource === 'first recorded message');
  const after = host.getConversationContext(thread).localHistory;
  assert.ok(workerOptions.getSystemPrompt().includes(JSON.stringify(after.threadFile)));
  worker.pushUserTurn('Change direction', { source: 'teams', actorAadId: 'owner-oid' }, undefined,
    { mode: 'steering', classification: 'normal', steeringProfile: 'open' });
  await waitFor(() => sends.length === 2);
  assert.equal(sends[1]?.mode, 'immediate');
  assert.equal(workerOptions.getHardSystemPrompt(), hard);
  session.emit({ type: 'user.message', data: { messageId: 'input-2', delivery: 'steering', content: 'Change direction' } });
  session.emit({ type: 'session.task_complete', id: 'peer-done', data: {} });
  session.emit({ type: 'session.idle', data: {} });
  await waitFor(() => !worker.isBusy());
  host.setLocalHistoryEnabled(false);
  assert.notEqual(workerOptions.getHardSystemPrompt(), hard);

  const testChats = new TestChatsRepo(h.db);
  const testChatEvents = new TestChatEventsRepo(h.db);
  const tc = testChats.insert({ baseConversationId: thread, displayName: 'Sandbox' });
  let tcHistoryEnabled = true;
  const registry = new TestChatRegistry({
    ...h, ownerAadId: 'owner-oid', ownerUpn: 'owner@example.test', localHistory, testChats,
    getLocalHistoryEnabled: () => tcHistoryEnabled,
    schedules: new SchedulesRepo(h.db), createWorker: opts => opts, log() {},
  });
  const sandbox = registry.getOrSpawnWorker(tc.id);
  const sandboxHard = sandbox.getHardSystemPrompt();
  testChatEvents.append({
    testChatId: tc.id, ts: Date.parse('2026-11-02T03:04:05Z'), source: 'user',
    actorKind: 'user', actorName: 'Owner', kind: 'message', text: 'First sandbox message',
  });
  assert.equal(localHistory.context(`test.${tc.id}`).startTimeSource, 'first recorded message');
  assert.ok(sandbox.getSystemPrompt().includes(JSON.stringify(localHistory.context(`test.${tc.id}`).threadFile)));
  assert.equal(sandbox.getHardSystemPrompt(), sandboxHard);
  tcHistoryEnabled = false;
  assert.notEqual(sandbox.getHardSystemPrompt(), sandboxHard);
});

test('startup warmup triggers best-effort native schedule observation without blocking or failing warmup', async () => {
  const h = createFixture();
  const now = 2_000_000_000_000;
  const observed = [];
  let releasePendingProbe;
  const pendingProbe = new Promise((resolve) => {
    releasePendingProbe = resolve;
  });
  try {
    h.addConversation('conv-slow', 'sdk-slow', now - 1_000);
    h.addConversation('conv-err', 'sdk-err', now - 2_000);

    const orchestrator = new Orchestrator({
      ownerUpn: 'owner@example.com',
      ownerAadId: 'owner-oid',
      conversations: h.conversations,
      sessions: h.sessions,
      events: h.events,
      pendingEvents: h.pendingEvents,
      botMessages: new BotMessagesRepo(h.db),
      members: new ConversationMembersRepo(h.db),
      schedules: new SchedulesRepo(h.db),
      relay: {
        async sendActivity() { return {}; },
        async updateActivity() { return {}; },
        async deleteActivity() { return {}; },
        async sendTyping() { return {}; },
      },
      monologueFilterMode: 'off',
      createWorker(options) {
        return {
          async warmUp() {},
          observeWarmedNativeSchedules() {
            observed.push(options.resumeSessionId);
            if (options.resumeSessionId === 'sdk-slow') return pendingProbe;
            return Promise.reject(new Error('probe failed'));
          },
          currentSessionId: () => options.resumeSessionId,
          shutdown() {},
        };
      },
      log: () => {},
    });

    const result = await orchestrator.warmRecentSessions(now);
    assert.deepEqual(result, { selected: 2, warmed: 2, failed: 0, skipped: 0 });
    assert.deepEqual(observed, ['sdk-slow', 'sdk-err']);
    releasePendingProbe();
  } finally {
    h.close();
  }
});

test('ConversationWorker.observeWarmedNativeSchedules warns on resumed active schedules without injecting a turn or leaking prompts', async () => {
  const logDir = mkdtempSync(join(tmpdir(), 'twin-warmup-sched-logs-'));
  configureLogDir(logDir);
  const readLogs = () => {
    flushLogsSync();
    return readdirSync(logDir)
      .filter((f) => f.endsWith('.jsonl'))
      .flatMap((f) => readFileSync(join(logDir, f), 'utf8').trim().split('\n').filter(Boolean))
      .map((line) => JSON.parse(line));
  };

  function makeSession(sessionId, listImpl) {
    const sends = [];
    return {
      sessionId,
      sends,
      rpc: {
        mode: { set: async () => ({ status: 'changed', modeApplied: true }), get: async () => 'interactive' },
        permissions: { getMode: async () => ({ mode: 'manual' }) },
        schedule: { list: listImpl },
      },
      on: () => () => {},
      send: async (input) => {
        sends.push(input);
        return 'msg-1';
      },
      getMessages: async () => [],
      abort: async () => {},
      disconnect: async () => {},
    };
  }

  try {
    // 1. Resumed session with active native schedule emits structured warning (metadata only) and injects no turn.
    const activeSession = makeSession('sdk-resumed-active', async () => ({
      entries: [
        {
          id: 4,
          intervalMs: 600_000,
          recurring: true,
          prompt: 'SECRET_PROMPT_MUST_NOT_BE_LOGGED',
          displayPrompt: 'SECRET_DISPLAY_PROMPT',
          nextRunAt: '2026-12-08T10:34:30.341Z',
        },
      ],
    }));
    const activeWorker = new ConversationWorker({
      conversationId: 'conv-resumed-active',
      systemPrompt: 'system',
      resumeSessionId: activeSession.sessionId,
      clientFactory: async () => ({
        resumeSession: async () => activeSession,
        createSession: async () => activeSession,
      }),
      onReply: () => {},
      onSessionId: () => {},
      log: () => {},
    });
    await activeWorker.warmUp();
    await activeWorker.observeWarmedNativeSchedules(500);
    assert.equal(activeSession.sends.length, 0, 'must not inject a turn');
    assert.equal(activeWorker.activeTurnSnapshot().active, false);
    assert.equal(activeWorker.isBusy(), false);

    // 2. Resumed session with empty schedule list emits no warning.
    const emptySession = makeSession('sdk-resumed-empty', async () => ({ entries: [] }));
    const emptyWorker = new ConversationWorker({
      conversationId: 'conv-resumed-empty',
      systemPrompt: 'system',
      resumeSessionId: emptySession.sessionId,
      clientFactory: async () => ({
        resumeSession: async () => emptySession,
        createSession: async () => emptySession,
      }),
      onReply: () => {},
      onSessionId: () => {},
      log: () => {},
    });
    await emptyWorker.warmUp();
    await emptyWorker.observeWarmedNativeSchedules(500);

    // 3. Freshly created session (not resumed) skips probe.
    let freshListCalls = 0;
    const freshSession = makeSession('sdk-fresh', async () => {
      freshListCalls += 1;
      return { entries: [{ id: 1, intervalMs: 1_000, recurring: true, prompt: 'x', nextRunAt: '2026-12-08T00:00:00Z' }] };
    });
    const freshWorker = new ConversationWorker({
      conversationId: 'conv-fresh',
      systemPrompt: 'system',
      clientFactory: async () => ({
        resumeSession: async () => freshSession,
        createSession: async () => freshSession,
      }),
      onReply: () => {},
      onSessionId: () => {},
      log: () => {},
    });
    await freshWorker.warmUp();
    await freshWorker.observeWarmedNativeSchedules(500);
    assert.equal(freshListCalls, 0);

    // 4. Failing / timed-out RPC never throws or warns.
    const failingSession = makeSession('sdk-resumed-err', async () => {
      throw new Error('rpc unavailable');
    });
    const failingWorker = new ConversationWorker({
      conversationId: 'conv-resumed-err',
      systemPrompt: 'system',
      resumeSessionId: failingSession.sessionId,
      clientFactory: async () => ({
        resumeSession: async () => failingSession,
        createSession: async () => failingSession,
      }),
      onReply: () => {},
      onSessionId: () => {},
      log: () => {},
    });
    await failingWorker.warmUp();
    await failingWorker.observeWarmedNativeSchedules(50);

    const timedOutSession = makeSession('sdk-resumed-timeout', () => new Promise(() => {}));
    const timedOutWorker = new ConversationWorker({
      conversationId: 'conv-resumed-timeout',
      systemPrompt: 'system',
      resumeSessionId: timedOutSession.sessionId,
      clientFactory: async () => ({
        resumeSession: async () => timedOutSession,
        createSession: async () => timedOutSession,
      }),
      onReply: () => {},
      onSessionId: () => {},
      log: () => {},
    });
    await timedOutWorker.warmUp();
    await timedOutWorker.observeWarmedNativeSchedules(25);

    const warnLogs = readLogs().filter(
      (entry) => entry.level === 'warn' && /active native schedules/.test(entry.msg ?? ''),
    );
    assert.equal(warnLogs.length, 1);
    assert.equal(warnLogs[0].conversationId, 'conv-resumed-active');
    assert.equal(warnLogs[0].sessionId, 'sdk-resumed-active');
    assert.equal(warnLogs[0].scheduleCount, 1);
    assert.deepEqual(warnLogs[0].schedules, [
      {
        id: 4,
        recurring: true,
        intervalMs: 600_000,
        nextRunAt: '2026-12-08T10:34:30.341Z',
      },
    ]);
    assert.ok(!JSON.stringify(warnLogs[0]).includes('SECRET_PROMPT_MUST_NOT_BE_LOGGED'));
    assert.ok(!JSON.stringify(warnLogs[0]).includes('SECRET_DISPLAY_PROMPT'));
  } finally {
    rmSync(logDir, { recursive: true, force: true });
  }
});

test('startup warmup fails fast on SESSION_INIT_TIMEOUT without stacking subsequent sessions', async () => {
  const h = createFixture();
  const now = 2_000_000_000_000;
  const warmCalls = [];
  const logDir = mkdtempSync(join(tmpdir(), 'twin-warmup-failfast-logs-'));
  configureLogDir(logDir);
  try {
    h.addConversation('conv-1', 'sdk-1', now - 1_000);
    h.addConversation('conv-2', 'sdk-2', now - 2_000);
    h.addConversation('conv-3', 'sdk-3', now - 3_000);
    h.addConversation('conv-4', 'sdk-4', now - 4_000);

    const orchestrator = new Orchestrator({
      ownerUpn: 'owner@example.com',
      ownerAadId: 'owner-oid',
      conversations: h.conversations,
      sessions: h.sessions,
      events: h.events,
      pendingEvents: h.pendingEvents,
      botMessages: new BotMessagesRepo(h.db),
      members: new ConversationMembersRepo(h.db),
      schedules: new SchedulesRepo(h.db),
      relay: {
        async sendActivity() { return {}; },
        async updateActivity() { return {}; },
        async deleteActivity() { return {}; },
        async sendTyping() { return {}; },
      },
      monologueFilterMode: 'off',
      createWorker(options) {
        return {
          async warmUp() {
            warmCalls.push(options.resumeSessionId);
            if (options.resumeSessionId === 'sdk-2') {
              const err = new Error('Copilot session initialization timed out.');
              err.code = SESSION_INIT_TIMEOUT_CODE;
              throw err;
            }
          },
          sessionIdForDedupe: () => options.resumeSessionId,
          currentSessionId: () => undefined,
          shutdown() {},
        };
      },
      log: () => {},
    });

    const result = await orchestrator.warmRecentSessions(now);
    assert.deepEqual(result, {
      selected: 4,
      warmed: 1,
      failed: 1,
      skipped: 2,
    });
    assert.deepEqual(warmCalls, ['sdk-1', 'sdk-2'], 'must not start warming candidates after SESSION_INIT_TIMEOUT');

    flushLogsSync();
    const entries = readdirSync(logDir)
      .filter((f) => f.endsWith('.jsonl'))
      .flatMap((f) => readFileSync(join(logDir, f), 'utf8').trim().split('\n').filter(Boolean))
      .map((line) => JSON.parse(line));
    const abortLog = entries.find((e) => /aborted early after SESSION_INIT_TIMEOUT/.test(e.msg ?? ''));
    assert.ok(abortLog, 'must log early abort warning');
    assert.equal(abortLog.conversationId, 'conv-2');
    assert.equal(abortLog.remainingSkipped, 2);
  } finally {
    h.close();
    rmSync(logDir, { recursive: true, force: true });
  }
});

test('ConversationWorker.ensureSession grants bounded MCP degradation margin during session open while keeping 60s core budget', async () => {
  function createFakeClock() {
    let now = 1_000_000;
    let nextId = 1;
    const timers = new Map();
    return {
      now: () => now,
      setTimer: (fn, delayMs) => {
        const id = nextId++;
        timers.set(id, { fn, fireAt: now + delayMs, delayMs });
        return id;
      },
      clearTimer: (id) => { timers.delete(id); },
      advance(ms) {
        const target = now + ms;
        while (true) {
          let nextEntry = null;
          for (const [id, entry] of timers.entries()) {
            if (entry.fireAt <= target && (!nextEntry || entry.fireAt < nextEntry.entry.fireAt)) {
              nextEntry = { id, entry };
            }
          }
          if (!nextEntry) break;
          now = nextEntry.entry.fireAt;
          timers.delete(nextEntry.id);
          nextEntry.entry.fn();
        }
        now = target;
      },
    };
  }

  function makeSession(sessionId) {
    return {
      sessionId,
      rpc: {
        mode: { set: async () => ({ status: 'changed', modeApplied: true }), get: async () => 'interactive' },
        permissions: { getMode: async () => ({ mode: 'manual' }) },
      },
      on: () => () => {},
      send: async () => 'msg-1',
      getMessages: async () => [],
      abort: async () => {},
      disconnect: async () => {},
    };
  }

  const settle = async () => {
    for (let i = 0; i < 6; i += 1) await new Promise((resolve) => setImmediate(resolve));
  };

  resetDiscoveredCliMcpServers();
  try {
    // 1. With an enabled MCP server (e.g. built-in workiq), resumeSession completing at 66,586 ms
    //    (after CLI's 60s MCP initialize timeout degrades cleanly) succeeds instead of aborting at 60s.
    {
      const clock = createFakeClock();
      let resolveResume;
      let signalEnteredResume;
      const enteredResume = new Promise((resolve) => { signalEnteredResume = resolve; });
      const resumeGate = new Promise((resolve) => { resolveResume = resolve; });
      const timeouts = [];
      const worker = new ConversationWorker({
        conversationId: 'conv-mcp-degrade',
        systemPrompt: 'system',
        resumeSessionId: 'sdk-mcp-degrade',
        mcpServers: { workiq: { type: 'stdio', command: 'node', args: ['mcp'], tools: ['ask'] } },
        clock: clock.now,
        setTimer: clock.setTimer,
        clearTimer: clock.clearTimer,
        clientFactory: async () => ({
          listModels: async () => {
            clock.advance(363);
            return [];
          },
          resumeSession: async () => {
            signalEnteredResume();
            return resumeGate;
          },
          createSession: async () => makeSession('sdk-mcp-degrade'),
        }),
        onSessionInitTimeout: (info) => timeouts.push(info),
        onReply: () => {},
        onSessionId: () => {},
        log: () => {},
      });

      const warmPromise = worker.warmUp();
      await enteredResume;
      clock.advance(66_586);
      await settle();
      assert.equal(timeouts.length, 0, 'must not abort at 60s while CLI MCP timeout degradation is completing');
      resolveResume(makeSession('sdk-mcp-degrade'));
      await warmPromise;
      assert.equal(worker.currentSessionId(), 'sdk-mcp-degrade');
    }

    // 2. If resumeSession stays wedged past 60s + MCP margin (90s), it still fails with SESSION_INIT_TIMEOUT.
    {
      const clock = createFakeClock();
      let signalEnteredResume;
      const enteredResume = new Promise((resolve) => { signalEnteredResume = resolve; });
      const timeouts = [];
      const worker = new ConversationWorker({
        conversationId: 'conv-mcp-wedged',
        systemPrompt: 'system',
        resumeSessionId: 'sdk-mcp-wedged',
        mcpServers: { workiq: { type: 'stdio', command: 'node', args: ['mcp'], tools: ['ask'] } },
        clock: clock.now,
        setTimer: clock.setTimer,
        clearTimer: clock.clearTimer,
        clientFactory: async () => ({
          listModels: async () => [],
          resumeSession: () => {
            signalEnteredResume();
            return new Promise(() => {});
          },
          createSession: () => new Promise(() => {}),
        }),
        onSessionInitTimeout: (info) => timeouts.push(info),
        onReply: () => {},
        onSessionId: () => {},
        log: () => {},
      });

      const warmPromise = worker.warmUp().catch((err) => err);
      await enteredResume;
      clock.advance(SESSION_INIT_TIMEOUT_MS + SESSION_INIT_MCP_DEGRADATION_MARGIN_MS - 1);
      await settle();
      assert.equal(timeouts.length, 0, 'must not fire before full MCP-extended ceiling');
      clock.advance(1);
      const err = await warmPromise;
      assert.equal(err.code, SESSION_INIT_TIMEOUT_CODE);
      assert.equal(timeouts.length, 1);
      assert.equal(timeouts[0].stage, 'resumeSession');
    }

    // 3. Stalling BEFORE session open (e.g. model catalog) still fails strictly at 60s even when MCP is configured.
    {
      const clock = createFakeClock();
      let signalEnteredModels;
      const enteredModels = new Promise((resolve) => { signalEnteredModels = resolve; });
      const timeouts = [];
      const worker = new ConversationWorker({
        conversationId: 'conv-pre-open-stall',
        systemPrompt: 'system',
        resumeSessionId: 'sdk-pre-open-stall',
        model: 'gpt-5',
        contextTier: 'default',
        mcpServers: { workiq: { type: 'stdio', command: 'node', args: ['mcp'], tools: ['ask'] } },
        clock: clock.now,
        setTimer: clock.setTimer,
        clearTimer: clock.clearTimer,
        clientFactory: async () => ({
          listModels: () => {
            signalEnteredModels();
            return new Promise(() => {});
          },
          resumeSession: async () => makeSession('sdk-pre-open-stall'),
          createSession: async () => makeSession('sdk-pre-open-stall'),
        }),
        onSessionInitTimeout: (info) => timeouts.push(info),
        onReply: () => {},
        onSessionId: () => {},
        log: () => {},
      });

      const warmPromise = worker.warmUp().catch((err) => err);
      await enteredModels;
      clock.advance(SESSION_INIT_TIMEOUT_MS);
      const err = await warmPromise;
      assert.equal(err.code, SESSION_INIT_TIMEOUT_CODE);
      assert.equal(timeouts.length, 1);
      assert.equal(timeouts[0].stage, 'model catalog');
    }

    // 4. Discovered CLI external MCP gets the degradation margin when enableConfigDiscovery is opted in,
    //    whereas default enableConfigDiscovery=false or disabled MCP servers stay on the 60s core budget.
    {
      setDiscoveredCliMcpServers({ workiq: { source: 'plugin', transport: 'stdio' } });
      const clock = createFakeClock();
      let resolveResume;
      let signalEnteredResume;
      const enteredResume = new Promise((resolve) => { signalEnteredResume = resolve; });
      const resumeGate = new Promise((resolve) => { resolveResume = resolve; });
      const worker = new ConversationWorker({
        conversationId: 'conv-cli-discovered-mcp',
        systemPrompt: 'system',
        resumeSessionId: 'sdk-cli-discovered',
        enableConfigDiscovery: true,
        clock: clock.now,
        setTimer: clock.setTimer,
        clearTimer: clock.clearTimer,
        clientFactory: async () => ({
          listModels: async () => [],
          resumeSession: async () => {
            signalEnteredResume();
            return resumeGate;
          },
          createSession: async () => makeSession('sdk-cli-discovered'),
        }),
        onReply: () => {},
        onSessionId: () => {},
        log: () => {},
      });

      const warmPromise = worker.warmUp();
      await enteredResume;
      clock.advance(SESSION_INIT_TIMEOUT_MS + 5_000);
      await settle();
      resolveResume(makeSession('sdk-cli-discovered'));
      await warmPromise;
      assert.equal(worker.currentSessionId(), 'sdk-cli-discovered');

      // With OSS default enableConfigDiscovery=false, discovered CLI servers do not extend the 60s budget.
      const clockDefault = createFakeClock();
      let signalDefaultEnteredResume;
      const defaultEnteredResume = new Promise((resolve) => { signalDefaultEnteredResume = resolve; });
      const defaultWorker = new ConversationWorker({
        conversationId: 'conv-default-no-discovery',
        systemPrompt: 'system',
        resumeSessionId: 'sdk-default-no-discovery',
        clock: clockDefault.now,
        setTimer: clockDefault.setTimer,
        clearTimer: clockDefault.clearTimer,
        clientFactory: async () => ({
          listModels: async () => [],
          resumeSession: () => {
            signalDefaultEnteredResume();
            return new Promise(() => {});
          },
          createSession: () => new Promise(() => {}),
        }),
        onReply: () => {},
        onSessionId: () => {},
        log: () => {},
      });
      const defaultErrPromise = defaultWorker.warmUp().catch((err) => err);
      await defaultEnteredResume;
      clockDefault.advance(SESSION_INIT_TIMEOUT_MS);
      const defaultErr = await defaultErrPromise;
      assert.equal(defaultErr.code, SESSION_INIT_TIMEOUT_CODE);

      // When that discovered server is disabled even with enableConfigDiscovery=true, 60s core budget applies.
      const clockDisabled = createFakeClock();
      let signalDisabledEnteredResume;
      const disabledEnteredResume = new Promise((resolve) => { signalDisabledEnteredResume = resolve; });
      const disabledWorker = new ConversationWorker({
        conversationId: 'conv-disabled-mcp',
        systemPrompt: 'system',
        resumeSessionId: 'sdk-disabled-mcp',
        enableConfigDiscovery: true,
        disabledMcpServers: ['workiq'],
        clock: clockDisabled.now,
        setTimer: clockDisabled.setTimer,
        clearTimer: clockDisabled.clearTimer,
        clientFactory: async () => ({
          listModels: async () => [],
          resumeSession: () => {
            signalDisabledEnteredResume();
            return new Promise(() => {});
          },
          createSession: () => new Promise(() => {}),
        }),
        onReply: () => {},
        onSessionId: () => {},
        log: () => {},
      });
      const disabledErrPromise = disabledWorker.warmUp().catch((err) => err);
      await disabledEnteredResume;
      clockDisabled.advance(SESSION_INIT_TIMEOUT_MS);
      const disabledErr = await disabledErrPromise;
      assert.equal(disabledErr.code, SESSION_INIT_TIMEOUT_CODE);
    }
  } finally {
    resetDiscoveredCliMcpServers();
  }
});

test('overlapping warmRecentSessions passes serialize and share SESSION_INIT_TIMEOUT fail-fast', async () => {
  const h = createFixture();
  const now = 2_000_000_000_000;
  const started = [];
  let releaseFirst;
  const firstGate = new Promise((resolve) => { releaseFirst = resolve; });
  try {
    h.addConversation('conv-1', 'sdk-1', now - 1_000);
    h.addConversation('conv-2', 'sdk-2', now - 2_000);

    const orchestrator = new Orchestrator({
      ownerUpn: 'owner@example.com',
      ownerAadId: 'owner-oid',
      conversations: h.conversations,
      sessions: h.sessions,
      events: h.events,
      pendingEvents: h.pendingEvents,
      botMessages: new BotMessagesRepo(h.db),
      members: new ConversationMembersRepo(h.db),
      schedules: new SchedulesRepo(h.db),
      relay: {
        async sendActivity() { return {}; },
        async updateActivity() { return {}; },
        async deleteActivity() { return {}; },
        async sendTyping() { return {}; },
      },
      monologueFilterMode: 'off',
      createWorker(options) {
        return {
          async warmUp() {
            started.push(options.resumeSessionId);
            if (options.resumeSessionId === 'sdk-1') {
              await firstGate;
              const err = new Error('Copilot session initialization timed out.');
              err.code = SESSION_INIT_TIMEOUT_CODE;
              throw err;
            }
          },
          sessionIdForDedupe: () => options.resumeSessionId,
          currentSessionId: () => undefined,
          shutdown() {},
        };
      },
      log: () => {},
    });

    const pass1 = orchestrator.warmRecentSessions(now);
    // Start an overlapping pass (e.g. delayed Peer V2 eligibility callback during boot warmup).
    const pass2 = orchestrator.warmRecentSessions(now);
    await new Promise((resolve) => setImmediate(resolve));
    assert.deepEqual(started, ['sdk-1'], 'second pass must wait for first pass instead of jumping ahead to sdk-2');

    releaseFirst();
    const [res1, res2] = await Promise.all([pass1, pass2]);
    assert.deepEqual(res1, { selected: 2, warmed: 0, failed: 1, skipped: 1 });
    assert.deepEqual(res2, { selected: 0, warmed: 0, failed: 0, skipped: 0 });
    assert.deepEqual(started, ['sdk-1'], 'second pass must fail fast when prior overlapping pass hit SESSION_INIT_TIMEOUT');
  } finally {
    h.close();
  }
});
