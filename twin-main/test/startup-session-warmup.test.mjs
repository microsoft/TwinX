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
import { ConversationWorker } from '../dist/agent/worker.js';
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
