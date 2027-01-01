// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync } from 'node:fs';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import {
  ConversationWorker,
  MAX_PRIMARY_BOUNDARY_PAGES,
  MAX_TOOL_ORIGIN_TAIL_PAGES,
  TOOL_ORIGIN_PAGE_SIZE,
} from '../dist/agent/worker.js';
import { ExternalToolPolicy, toolExecutionSource } from '../dist/agent/external-tool-gate.js';

const OWNER = '11111111-1111-4111-8111-111111111111';
const PERSON = '22222222-2222-4222-8222-222222222222';
const ownerCaller = { source: 'teams', actorAadId: OWNER, originEventId: 'owner-evt' };
const personCaller = { source: 'teams', actorAadId: PERSON, originEventId: 'person-evt' };

/**
 * In-memory mock implementing the SDK `session.rpc.eventLog.read` contract:
 * `types`, `agentScope`, `direction: 'forward' | 'backward'`, `max`, and cursors.
 */
function createEventLogMock(allEvents, opts = {}) {
  const reads = [];
  let failRead = opts.failRead ?? null;
  let expireAfter = opts.expireAfter ?? null;
  return {
    reads,
    read: async (params = {}) => {
      reads.push(params);
      if (failRead) throw failRead;
      if (expireAfter !== null && reads.length > expireAfter) {
        return { events: [], cursor: 'expired', cursorStatus: 'expired', hasMore: false };
      }
      const types = params.types && params.types !== '*' ? new Set(params.types) : null;
      const filtered = allEvents.filter((event) => {
        if (params.includeEphemeral === false && event.ephemeral) return false;
        if (params.agentScope === 'primary' && event.agentId && !event.type.startsWith('subagent.')) return false;
        if (types && !types.has(event.type)) return false;
        return true;
      });
      const max = params.max ?? 128;
      const direction = params.direction ?? 'forward';
      if (direction === 'backward') {
        const end = params.cursor ? Number(params.cursor) : filtered.length;
        const start = Math.max(0, end - max);
        const slice = filtered.slice(start, end);
        return {
          events: slice,
          cursorStatus: 'ok',
          hasMore: start > 0,
          cursor: String(start),
        };
      }
      const start = params.cursor ? Number(params.cursor) : 0;
      const end = Math.min(filtered.length, start + max);
      const slice = filtered.slice(start, end);
      return {
        events: slice,
        cursorStatus: 'ok',
        hasMore: end < filtered.length,
        cursor: String(end),
      };
    },
  };
}

function makeFakeSession(sessionId, eventLog) {
  const listeners = new Set();
  return {
    sessionId,
    rpc: {
      mode: { get: async () => 'interactive', set: async () => ({ status: 'changed', modeApplied: true }) },
      permissions: { getMode: async () => ({ mode: 'manual' }) },
      eventLog: { read: eventLog.read },
    },
    on: (cb) => {
      listeners.add(cb);
      return () => listeners.delete(cb);
    },
    emit: (event) => {
      for (const cb of listeners) cb(event);
    },
    getEvents: async () => {
      throw new Error('unpaged getEvents() must not be called');
    },
    send: async () => 'new-msg-id',
    abort: async () => {},
    disconnect: async () => {},
  };
}

test('configured resume resets stale effort and clears only an unrequested retained context tier', async t => {
  for (const [reasoningEffort, contextTier, expected] of [
    [undefined, undefined, null],
    ['max', 'long_context', 'max'],
    ['unsupported', 'long_context', null],
  ]) {
    const session = makeFakeSession('resume-model', createEventLogMock([]));
    const calls = [];
    session.rpc.model = {
      async switchTo(request) {
        calls.push(request);
        return { status: 'applied', modelState: { contextTier: 'long_context' } };
      },
    };
    session.setModel = async (...args) => calls.push(args);
    const worker = new ConversationWorker({
      conversationId: 'resume-model', resumeSessionId: session.sessionId,
      systemPrompt: 'system', workspaceDir: process.cwd(),
      model: 'fixture', reasoningEffort, contextTier,
      clientFactory: async () => ({ resumeSession: async () => session }),
      listCopilotModels: async () => [{ id: 'fixture', reasoningEfforts: ['max'], contextTiers: [{ id: 'long_context' }] }],
      onSessionId() {}, async onReply() {}, log() {},
    });
    t.after(() => worker.shutdownAndWait());
    await worker.warmUp(session.sessionId);
    assert.deepEqual(calls, [
      { modelId: 'fixture', reasoningEffort: expected, ...(contextTier ? { contextTier } : {}) },
      ...(!contextTier ? [['fixture']] : []),
    ]);
  }
});

function makePolicy(t, mode = 'none') {
  const dir = mkdtempSync(join(tmpdir(), 'twin-origin-restore-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const policy = new ExternalToolPolicy(join(dir, 'policy.json'));
  policy.set(mode, undefined, true);
  return policy;
}

function captureWorkerLogs(worker) {
  const entries = [];
  const orig = worker.flog;
  const wrap = (level) => (message, ctx) => {
    entries.push({ level, message, ctx });
    orig[level]?.(message, ctx);
  };
  worker.flog = {
    debug: wrap('debug'),
    info: wrap('info'),
    warn: wrap('warn'),
    error: wrap('error'),
    child: () => worker.flog,
  };
  return entries;
}

test('bounded tail-first restore stops on page 1 at primary session.idle across huge multi-page history and splits stage timing logs', async (t) => {
  const policy = makePolicy(t, 'none');
  // Simulate a huge 40-page (~5,120 origin events + noise) scheduled thread ending cleanly with session.idle.
  const events = [];
  for (let i = 0; i < 1_500; i++) {
    events.push(
      { id: `u-${i}`, type: 'user.message', data: { messageId: `msg-${i}`, delivery: 'idle', content: `tick ${i}` } },
      { id: `a-${i}`, type: 'assistant.message', data: { originatingMessageId: `msg-${i}`, toolRequests: [{ toolCallId: `c-${i}`, name: 'view' }] } },
      { id: `s-${i}`, type: 'tool.execution_start', data: { toolCallId: `c-${i}`, toolName: 'view' } },
      { id: `e-${i}`, type: 'tool.execution_complete', data: { toolCallId: `c-${i}`, success: true } },
      { id: `n-${i}`, type: 'session.info', data: { message: 'noise' } },
      { id: `i-${i}`, type: 'session.idle', data: {} },
    );
  }
  const eventLog = createEventLogMock(events);
  const session = makeFakeSession('huge-cron-session', eventLog);
  let clockMs = 1_700_000_000_000;
  const worker = new ConversationWorker({
    conversationId: 'conv-huge-cron',
    resumeSessionId: session.sessionId,
    systemPrompt: 'system',
    workspaceDir: process.cwd(),
    clock: () => clockMs,
    clientFactory: async () => ({
      resumeSession: async () => {
        clockMs += 450;
        return session;
      },
      listModels: async () => [],
    }),
    canExecuteTools: (caller, tool) => policy.allows(caller, OWNER, tool),
    allCallersUnrestricted: () => policy.allCallersUnrestricted(),
    onSessionId() {},
    onReply: async () => {},
    log() {},
  });
  const logEntries = captureWorkerLogs(worker);
  t.after(() => worker.shutdownAndWait());

  const originalRead = eventLog.read;
  session.rpc.eventLog.read = async (params) => {
    clockMs += 25;
    return originalRead(params);
  };

  await worker.warmUp(session.sessionId);

  // Only 1 backward tail page was needed instead of ~70 full-history forward pages.
  assert.equal(eventLog.reads.length, 1);
  assert.equal(eventLog.reads[0].direction, 'backward');
  assert.equal(eventLog.reads[0].max, TOOL_ORIGIN_PAGE_SIZE);
  assert.equal(eventLog.reads[0].includeEphemeral, false);

  // Split timing logs separately record resumeSession vs caller origin history duration.
  const resumeDone = logEntries.find((e) => e.message === 'session initialization stage completed' && e.ctx?.stage === 'resumeSession');
  const originDone = logEntries.find((e) => e.message === 'session initialization stage completed' && e.ctx?.stage === 'caller origin history');
  const restoredLog = logEntries.find((e) => e.message === 'tool origin history restored');
  assert.ok(resumeDone && resumeDone.ctx.durationMs === 450);
  assert.ok(originDone && originDone.ctx.durationMs === 25);
  assert.ok(restoredLog);
  assert.equal(restoredLog.ctx.strategy, 'bounded-tail');
  assert.equal(restoredLog.ctx.pagesRead, 1);
  assert.equal(restoredLog.ctx.tailPagesRead, 1);
  assert.equal(restoredLog.ctx.truncated, false);
  assert.equal(restoredLog.ctx.durationMs, 25);
});

test('bounded restore preserves deep native schedule creations and cancellations without resurrecting cancelled timers', async (t) => {
  const policy = makePolicy(t, 'all');
  policy.setIdentity(PERSON, { mode: 'none' });
  const storedSchedules = new Map();
  const events = [
    { id: 'sched-active-create', type: 'session.schedule_created', data: { id: 1, prompt: 'active', origin: 'model' } },
    { id: 'sched-cancelled-create', type: 'session.schedule_created', data: { id: 2, prompt: 'cancelled', origin: 'model' } },
    { id: 'sched-cancelled-stop', type: 'session.schedule_cancelled', data: { id: 2 } },
  ];
  storedSchedules.set('sched-active-create', { scheduleId: 1, caller: ownerCaller });
  storedSchedules.set('sched-cancelled-create', { scheduleId: 2, caller: ownerCaller });
  for (let i = 0; i < 400; i++) {
    events.push(
      { id: `u-${i}`, type: 'user.message', data: { messageId: `m-${i}`, delivery: 'idle', content: 'turn' } },
      { id: `i-${i}`, type: 'session.idle', data: {} },
    );
  }
  const eventLog = createEventLogMock(events);
  const session = makeFakeSession('deep-schedules', eventLog);
  const worker = new ConversationWorker({
    conversationId: 'conv-deep-schedules',
    resumeSessionId: session.sessionId,
    systemPrompt: 'system',
    workspaceDir: process.cwd(),
    clientFactory: async () => ({ resumeSession: async () => session, listModels: async () => [] }),
    canExecuteTools: (caller, tool) => policy.allows(caller, OWNER, tool),
    allCallersUnrestricted: () => policy.allCallersUnrestricted(),
    saveNativeScheduleOrigin() {},
    loadNativeScheduleCaller: (_sid, scheduleId, creationEventId) => {
      const rec = storedSchedules.get(creationEventId);
      return rec?.scheduleId === scheduleId ? rec.caller : undefined;
    },
    recordNativeScheduleInput: (_sid, event, origin) => ({
      source: 'system',
      executionSource: toolExecutionSource(origin.caller),
      actorAadId: origin.caller.actorAadId,
      originEventId: event.id,
    }),
    onSessionId() {},
    onReply: async () => {},
    log() {},
  });
  t.after(() => worker.shutdownAndWait());

  await worker.warmUp(session.sessionId);

  assert.equal(eventLog.reads.length, 2);
  assert.deepEqual(eventLog.reads[0].types, ['session.schedule_created', 'session.schedule_cancelled']);
  assert.equal(eventLog.reads[1].direction, 'backward');

  worker.toolGate.observe({ id: 'tick-1', type: 'user.message', data: { messageId: 'tick-msg-1', source: 'schedule-1', content: 'active' } });
  worker.toolGate.observe({ id: 'tick-2', type: 'user.message', data: { messageId: 'tick-msg-2', source: 'schedule-2', content: 'cancelled' } });
  assert.equal((await worker.toolGate.inputCaller('tick-msg-1'))?.actorAadId, OWNER);
  assert.equal(await worker.toolGate.inputCaller('tick-msg-2'), undefined, 'cancelled schedule must never be resurrected');
});

test('tail-first restore resolves active background subagent spanning past session.idle', async (t) => {
  const policy = makePolicy(t, 'none');
  const events = [
    { id: 'prev-idle', type: 'session.idle', data: {} },
    { id: 'u-spawn', type: 'user.message', data: { messageId: 'owner-spawn-msg', delivery: 'idle', content: 'spawn agent' } },
    { id: 'a-spawn', type: 'assistant.message', data: { originatingMessageId: 'owner-spawn-msg', toolRequests: [{ toolCallId: 'spawn-call', name: 'task' }] } },
    { id: 's-spawn', type: 'tool.execution_start', data: { toolCallId: 'spawn-call', toolName: 'task' } },
    { id: 'bg-start', type: 'subagent.started', agentId: 'bg-agent-1', data: { toolCallId: 'spawn-call' } },
    { id: 'e-spawn', type: 'tool.execution_complete', data: { toolCallId: 'spawn-call', success: true } },
  ];
  for (let i = 0; i < 140; i++) {
    events.push({ id: `pad-c-${i}`, type: 'tool.execution_complete', data: { toolCallId: `done-${i}`, success: true } });
  }
  events.push(
    { id: 'mid-idle', type: 'session.idle', data: {} },
    { id: 'bg-msg', type: 'assistant.message', agentId: 'bg-agent-1', data: { toolRequests: [{ toolCallId: 'bg-view', name: 'view' }] } },
    { id: 'bg-exec', type: 'tool.execution_start', agentId: 'bg-agent-1', data: { toolCallId: 'bg-view', toolName: 'view' } },
  );

  const eventLog = createEventLogMock(events);
  const session = makeFakeSession('bg-subagent-session', eventLog);
  const worker = new ConversationWorker({
    conversationId: 'conv-bg-subagent',
    resumeSessionId: session.sessionId,
    systemPrompt: 'system',
    workspaceDir: process.cwd(),
    clientFactory: async () => ({ resumeSession: async () => session, listModels: async () => [] }),
    canExecuteTools: (caller, tool) => policy.allows(caller, OWNER, tool),
    allCallersUnrestricted: () => policy.allCallersUnrestricted(),
    loadToolCaller: (_sid, id) => (id === 'owner-spawn-msg' ? ownerCaller : undefined),
    onSessionId() {},
    onReply: async () => {},
    log() {},
  });
  t.after(() => worker.shutdownAndWait());

  await worker.warmUp(session.sessionId);

  const decision = await worker.toolGate.permissionHandler()({ kind: 'read', toolCallId: 'bg-view' });
  assert.equal(decision.kind, 'approve-once');
  assert.ok(eventLog.reads.length >= 2, 'must page past session.idle to resolve active subagent parent call');
});

test('truncated tail exceeding MAX_TOOL_ORIGIN_TAIL_PAGES fails closed for out-of-window calls and preserves activeRunMessageId mismatch check', async (t) => {
  const policy = makePolicy(t, 'none');
  const events = [
    { id: 'u-root', type: 'user.message', data: { messageId: 'active-person-msg', delivery: 'idle', content: 'long turn' } },
    { id: 'a-old', type: 'assistant.message', data: { originatingMessageId: 'owner-old-msg', toolRequests: [{ toolCallId: 'out-of-window-call', name: 'view' }] } },
    { id: 's-old', type: 'tool.execution_start', data: { toolCallId: 'out-of-window-call', toolName: 'view' } },
  ];
  const fillerCount = (MAX_TOOL_ORIGIN_TAIL_PAGES + 2) * TOOL_ORIGIN_PAGE_SIZE;
  for (let i = 0; i < fillerCount; i++) {
    events.push({ id: `fill-${i}`, type: 'tool.execution_complete', data: { toolCallId: `done-${i}`, success: true } });
  }
  const eventLog = createEventLogMock(events);
  const session = makeFakeSession('truncated-turn', eventLog);
  const worker = new ConversationWorker({
    conversationId: 'conv-truncated',
    resumeSessionId: session.sessionId,
    systemPrompt: 'system',
    workspaceDir: process.cwd(),
    clientFactory: async () => ({ resumeSession: async () => session, listModels: async () => [] }),
    canExecuteTools: (caller, tool) => policy.allows(caller, OWNER, tool),
    allCallersUnrestricted: () => policy.allCallersUnrestricted(),
    loadToolCaller: (_sid, id) => {
      if (id === 'owner-old-msg') return ownerCaller;
      if (id === 'active-person-msg') return personCaller;
      return undefined;
    },
    onSessionId() {},
    onReply: async () => {},
    log() {},
  });
  const logEntries = captureWorkerLogs(worker);
  t.after(() => worker.shutdownAndWait());

  await worker.warmUp(session.sessionId);

  assert.equal(eventLog.reads.length, MAX_TOOL_ORIGIN_TAIL_PAGES + 1);
  assert.ok(logEntries.some((e) => e.level === 'warn' && e.message.includes('truncated at bounded page cap')));

  const oldCallPerm = await worker.toolGate.permissionHandler()({ kind: 'read', toolCallId: 'out-of-window-call' });
  assert.equal(oldCallPerm.kind, 'reject');
  assert.match(oldCallPerm.feedback, /TOOL_ORIGIN_UNAVAILABLE/);

  worker.toolGate.observe({
    id: 'spoof-assist',
    type: 'assistant.message',
    data: { originatingMessageId: 'owner-old-msg', toolRequests: [{ toolCallId: 'spoof-call', name: 'view' }] },
  });
  worker.toolGate.observe({
    id: 'spoof-start',
    type: 'tool.execution_start',
    data: { toolCallId: 'spoof-call', toolName: 'view' },
  });
  const spoofPerm = await worker.toolGate.permissionHandler()({ kind: 'read', toolCallId: 'spoof-call' });
  assert.equal(spoofPerm.kind, 'reject');
  assert.match(spoofPerm.feedback, /TOOL_ORIGIN_UNAVAILABLE/);
});

test('delegated collaboration sessions scan full user.message history so old unbound inputs never inherit delegatedToolCaller', async (t) => {
  const policy = makePolicy(t, 'none');
  const events = [
    { id: 'old-bot-user', type: 'user.message', data: { messageId: 'old-unbound-bot-input', delivery: 'idle', content: 'untrusted' } },
  ];
  for (let i = 0; i < 300; i++) {
    events.push(
      { id: `u-${i}`, type: 'user.message', data: { messageId: `turn-${i}`, delivery: 'idle', content: 'ok' } },
      { id: `i-${i}`, type: 'session.idle', data: {} },
    );
  }
  const eventLog = createEventLogMock(events);
  const session = makeFakeSession('delegated-collab', eventLog);
  const worker = new ConversationWorker({
    conversationId: 'conv-delegated',
    resumeSessionId: session.sessionId,
    systemPrompt: 'system',
    workspaceDir: process.cwd(),
    clientFactory: async () => ({ resumeSession: async () => session, listModels: async () => [] }),
    canExecuteTools: (caller, tool) => policy.allows(caller, OWNER, tool),
    allCallersUnrestricted: () => policy.allCallersUnrestricted(),
    delegatedToolCaller: () => ({ source: 'peer-collaboration', actorAadId: OWNER }),
    onSessionId() {},
    onReply: async () => {},
    log() {},
  });
  t.after(() => worker.shutdownAndWait());

  await worker.warmUp(session.sessionId);

  assert.equal(eventLog.reads[0].direction, 'forward');
  worker.toolGate.observe({
    id: 'replay-assist',
    type: 'assistant.message',
    data: { originatingMessageId: 'old-unbound-bot-input', toolRequests: [{ toolCallId: 'hijack', name: 'view' }] },
  });
  worker.toolGate.observe({
    id: 'replay-start',
    type: 'tool.execution_start',
    data: { toolCallId: 'hijack', toolName: 'view' },
  });
  const perm = await worker.toolGate.permissionHandler()({ kind: 'read', toolCallId: 'hijack' });
  assert.equal(perm.kind, 'reject');
  assert.match(perm.feedback, /TOOL_ORIGIN_UNAVAILABLE/);
});

test('session initialization timeout log includes stageDurations breakdown across completed stages', async (t) => {
  const policy = makePolicy(t, 'none');
  let now = 1_700_000_000_000;
  let scheduledDeadline = null;
  let deadlineScheduledResolve;
  const deadlineScheduled = new Promise((resolve) => { deadlineScheduledResolve = resolve; });
  let enteredOriginReadResolve;
  const enteredOriginRead = new Promise((resolve) => { enteredOriginReadResolve = resolve; });
  const session = makeFakeSession('timeout-breakdown', {
    read: () => {
      enteredOriginReadResolve();
      return new Promise(() => {});
    },
  });
  const worker = new ConversationWorker({
    conversationId: 'conv-timeout-breakdown',
    resumeSessionId: session.sessionId,
    systemPrompt: 'system',
    workspaceDir: process.cwd(),
    clock: () => now,
    setTimer: (fn, delayMs) => {
      if (delayMs === 60_000) {
        scheduledDeadline = fn;
        deadlineScheduledResolve();
      }
      return { delayMs };
    },
    clearTimer: () => {},
    clientFactory: async () => ({
      resumeSession: async () => {
        now += 12_345;
        return session;
      },
      listModels: async () => [],
    }),
    canExecuteTools: (caller, tool) => policy.allows(caller, OWNER, tool),
    allCallersUnrestricted: () => policy.allCallersUnrestricted(),
    onSessionId() {},
    onReply: async () => {},
    log() {},
  });
  const logEntries = captureWorkerLogs(worker);

  const warmPromise = worker.warmUp(session.sessionId).catch((err) => err);
  const earlyExit = Symbol('earlyExit');
  const raceResult = await Promise.race([
    Promise.all([deadlineScheduled, enteredOriginRead]),
    warmPromise.then((err) => ({ earlyExit, err })),
  ]);
  if (raceResult && typeof raceResult === 'object' && raceResult.earlyExit === earlyExit) {
    throw new Error(`warmUp settled before entering caller origin history: ${raceResult.err?.message ?? raceResult.err}`);
  }
  now += 47_655;
  scheduledDeadline();

  const err = await warmPromise;
  assert.match(err.message, /Stage: caller origin history/);
  const timeoutLog = logEntries.find((e) => e.message === 'session initialization deadline exceeded');
  assert.ok(timeoutLog);
  assert.equal(timeoutLog.ctx.stage, 'caller origin history');
  assert.equal(timeoutLog.ctx.resumeSessionMs, 12_345);
  assert.equal(timeoutLog.ctx.stageDurations.resumeSession, 12_345);
  assert.equal(timeoutLog.ctx.stageElapsedMs, 47_655);
  assert.equal(timeoutLog.ctx.elapsedMs, 60_000);
});

test('bounded-tail restore fails closed on expired cursor or RPC error in enforcing mode and degrades gracefully when unrestricted', async (t) => {
  for (const mode of ['none', 'all']) {
    for (const kind of ['expired', 'rpc-error']) {
      const policy = makePolicy(t, mode);
      const events = [
        { id: 'u-1', type: 'user.message', data: { messageId: 'm-1', delivery: 'idle', content: 'hi' } },
      ];
      const eventLog = createEventLogMock(events, {
        failRead: kind === 'rpc-error' ? new Error('synthetic rpc failure') : null,
        expireAfter: kind === 'expired' ? 0 : null,
      });
      const session = makeFakeSession(`fail-${mode}-${kind}`, eventLog);
      const worker = new ConversationWorker({
        conversationId: `conv-${mode}-${kind}`,
        resumeSessionId: session.sessionId,
        systemPrompt: 'system',
        workspaceDir: process.cwd(),
        clientFactory: async () => ({ resumeSession: async () => session, listModels: async () => [] }),
        canExecuteTools: (caller, tool) => policy.allows(caller, OWNER, tool),
        allCallersUnrestricted: () => policy.allCallersUnrestricted(),
        onSessionId() {},
        onReply: async () => {},
        log() {},
      });
      t.after(() => worker.shutdownAndWait());

      if (mode === 'none') {
        await assert.rejects(
          worker.warmUp(session.sessionId),
          kind === 'expired' ? /cursor expired/ : /synthetic rpc failure/,
        );
        assert.equal(worker.hasLiveSession(), false);
      } else {
        await worker.warmUp(session.sessionId);
        assert.equal(worker.hasLiveSession(), true);
      }
    }
  }
});

test('truncated active turn pages backward across >16 non-run-start user.message events to restore activeRunMessageId', async (t) => {
  const policy = makePolicy(t, 'none');
  const events = [
    { id: 'u-root', type: 'user.message', data: { messageId: 'active-person-msg', delivery: 'idle', content: 'root turn' } },
  ];
  for (let i = 0; i < 160; i++) {
    events.push({
      id: `cont-${i}`,
      type: 'user.message',
      data: {
        messageId: `cont-msg-${i}`,
        isAutopilotContinuation: i % 3 === 0,
        delivery: i % 3 === 1 ? 'steering' : 'idle',
        source: i % 3 === 2 ? 'skill-run' : undefined,
        content: 'continuation',
      },
    });
  }
  const fillerCount = (MAX_TOOL_ORIGIN_TAIL_PAGES + 1) * TOOL_ORIGIN_PAGE_SIZE;
  for (let i = 0; i < fillerCount; i++) {
    events.push({ id: `fill-${i}`, type: 'tool.execution_complete', data: { toolCallId: `done-${i}`, success: true } });
  }
  const eventLog = createEventLogMock(events);
  const session = makeFakeSession('truncated-multipage-boundary', eventLog);
  const worker = new ConversationWorker({
    conversationId: 'conv-multipage-boundary',
    resumeSessionId: session.sessionId,
    systemPrompt: 'system',
    workspaceDir: process.cwd(),
    clientFactory: async () => ({ resumeSession: async () => session, listModels: async () => [] }),
    canExecuteTools: (caller, tool) => policy.allows(caller, OWNER, tool),
    allCallersUnrestricted: () => policy.allCallersUnrestricted(),
    loadToolCaller: (_sid, id) => (id === 'owner-old-msg' ? ownerCaller : id === 'active-person-msg' ? personCaller : undefined),
    onSessionId() {},
    onReply: async () => {},
    log() {},
  });
  t.after(() => worker.shutdownAndWait());

  await worker.warmUp(session.sessionId);

  assert.equal(eventLog.reads.length, MAX_TOOL_ORIGIN_TAIL_PAGES + 2);
  assert.equal(eventLog.reads[MAX_TOOL_ORIGIN_TAIL_PAGES].max, TOOL_ORIGIN_PAGE_SIZE);
  assert.equal(eventLog.reads[MAX_TOOL_ORIGIN_TAIL_PAGES + 1].max, TOOL_ORIGIN_PAGE_SIZE);

  worker.toolGate.observe({
    id: 'spoof-assist',
    type: 'assistant.message',
    data: { originatingMessageId: 'owner-old-msg', toolRequests: [{ toolCallId: 'spoof-call', name: 'view' }] },
  });
  worker.toolGate.observe({
    id: 'spoof-start',
    type: 'tool.execution_start',
    data: { toolCallId: 'spoof-call', toolName: 'view' },
  });
  const spoofPerm = await worker.toolGate.permissionHandler()({ kind: 'read', toolCallId: 'spoof-call' });
  assert.equal(spoofPerm.kind, 'reject');
  assert.match(spoofPerm.feedback, /TOOL_ORIGIN_UNAVAILABLE/);
});

test('truncated active turn fails closed when primary run boundary remains unresolved after MAX_PRIMARY_BOUNDARY_PAGES', async (t) => {
  const policy = makePolicy(t, 'none');
  const events = [
    { id: 'u-root', type: 'user.message', data: { messageId: 'active-person-msg', delivery: 'idle', content: 'root turn' } },
  ];
  const contCount = MAX_PRIMARY_BOUNDARY_PAGES * TOOL_ORIGIN_PAGE_SIZE + 5;
  for (let i = 0; i < contCount; i++) {
    events.push({
      id: `cont-${i}`,
      type: 'user.message',
      data: { messageId: `cont-msg-${i}`, isAutopilotContinuation: true, content: 'cont' },
    });
  }
  const eventLog = createEventLogMock(events);
  const session = makeFakeSession('exhausted-boundary', eventLog);
  const worker = new ConversationWorker({
    conversationId: 'conv-exhausted-boundary',
    resumeSessionId: session.sessionId,
    systemPrompt: 'system',
    workspaceDir: process.cwd(),
    clientFactory: async () => ({ resumeSession: async () => session, listModels: async () => [] }),
    canExecuteTools: (caller, tool) => policy.allows(caller, OWNER, tool),
    allCallersUnrestricted: () => policy.allCallersUnrestricted(),
    onSessionId() {},
    onReply: async () => {},
    log() {},
  });
  t.after(() => worker.shutdownAndWait());

  await assert.rejects(worker.warmUp(session.sessionId), /active run boundary exceeded bounded recovery window/);
  assert.equal(worker.hasLiveSession(), false);
  assert.equal(eventLog.reads.length, MAX_TOOL_ORIGIN_TAIL_PAGES + MAX_PRIMARY_BOUNDARY_PAGES);
});

test('open background subagent tool.execution_start before primary session.idle pages backward to resolve its assistant.message', async (t) => {
  const policy = makePolicy(t, 'none');
  const events = [
    { id: 'prev-idle', type: 'session.idle', data: {} },
    { id: 'u-spawn', type: 'user.message', data: { messageId: 'owner-spawn-msg', delivery: 'idle', content: 'spawn agent' } },
    { id: 'a-spawn', type: 'assistant.message', data: { originatingMessageId: 'owner-spawn-msg', toolRequests: [{ toolCallId: 'spawn-call', name: 'task' }] } },
    { id: 's-spawn', type: 'tool.execution_start', data: { toolCallId: 'spawn-call', toolName: 'task' } },
    { id: 'bg-start', type: 'subagent.started', agentId: 'bg-agent-pre-idle', data: { toolCallId: 'spawn-call' } },
    { id: 'e-spawn', type: 'tool.execution_complete', data: { toolCallId: 'spawn-call', success: true } },
    { id: 'bg-msg', type: 'assistant.message', agentId: 'bg-agent-pre-idle', data: { toolRequests: [{ toolCallId: 'bg-pre-idle-view', name: 'view' }] } },
  ];
  for (let i = 0; i < 140; i++) {
    events.push({ id: `pad-c-${i}`, type: 'tool.execution_complete', data: { toolCallId: `done-${i}`, success: true } });
  }
  events.push(
    { id: 'bg-exec', type: 'tool.execution_start', agentId: 'bg-agent-pre-idle', data: { toolCallId: 'bg-pre-idle-view', toolName: 'view' } },
    { id: 'final-idle', type: 'session.idle', data: {} },
  );

  const eventLog = createEventLogMock(events);
  const session = makeFakeSession('bg-subagent-pre-idle', eventLog);
  const worker = new ConversationWorker({
    conversationId: 'conv-bg-pre-idle',
    resumeSessionId: session.sessionId,
    systemPrompt: 'system',
    workspaceDir: process.cwd(),
    clientFactory: async () => ({ resumeSession: async () => session, listModels: async () => [] }),
    canExecuteTools: (caller, tool) => policy.allows(caller, OWNER, tool),
    allCallersUnrestricted: () => policy.allCallersUnrestricted(),
    loadToolCaller: (_sid, id) => (id === 'owner-spawn-msg' ? ownerCaller : undefined),
    onSessionId() {},
    onReply: async () => {},
    log() {},
  });
  t.after(() => worker.shutdownAndWait());

  await worker.warmUp(session.sessionId);

  assert.ok(eventLog.reads.length >= 2, 'must page past primary session.idle to resolve open subagent tool.execution_start');
  const decision = await worker.toolGate.permissionHandler()({ kind: 'read', toolCallId: 'bg-pre-idle-view' });
  assert.equal(decision.kind, 'approve-once');
});
