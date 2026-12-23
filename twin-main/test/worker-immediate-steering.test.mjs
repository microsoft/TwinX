// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { ConversationWorker } from '../dist/agent/worker.js';

const steeringNormal = { mode: 'steering', classification: 'normal', steeringProfile: 'guarded' };
const steeringDeferred = { mode: 'steering', classification: 'deferred', steeringProfile: 'guarded' };

function deferred() {
  let resolve;
  let reject;
  const promise = new Promise((res, rej) => { resolve = res; reject = rej; });
  return { promise, resolve, reject };
}

async function settle(ticks = 12) {
  for (let i = 0; i < ticks; i++) {
    await new Promise(resolve => setImmediate(resolve));
  }
}

function makeManualClock() {
  let now = 1_000_000;
  let nextId = 1;
  const timers = new Map();
  return {
    clock: () => now,
    setTimer: (cb, ms) => {
      const id = nextId++;
      const handle = { id, unref() {} };
      timers.set(id, { cb, at: now + ms });
      return handle;
    },
    clearTimer: (handle) => {
      if (handle && typeof handle === 'object' && 'id' in handle) timers.delete(handle.id);
    },
    pending: () => timers.size,
    advance: (ms) => {
      now += ms;
      while (true) {
        const due = [...timers.entries()].filter(([, t]) => t.at <= now).sort((a, b) => a[1].at - b[1].at);
        if (!due.length) break;
        const [id, entry] = due[0];
        timers.delete(id);
        entry.cb();
      }
    },
  };
}

function makeFakeSession() {
  const listeners = new Set();
  const sends = [];
  let seq = 0;
  let currentMode = 'interactive';
  return {
    sessionId: 'sess-steer-test',
    sends,
    abortCalls: 0,
    rpc: {
      mode: {
        set: async ({ mode }) => { currentMode = mode; return { modeApplied: true }; },
        get: async () => currentMode,
      },
      permissions: {
        getMode: async () => ({ mode: 'default' }),
      },
    },
    on(handler) {
      listeners.add(handler);
      return () => { listeners.delete(handler); };
    },
    emit(event) {
      const full = { id: `evt-${++seq}`, ...event };
      for (const listener of [...listeners]) listener(full);
    },
    async send(input) {
      const messageId = `sdk-message-${sends.length + 1}`;
      sends.push({ ...input, messageId });
      return messageId;
    },
    async getEvents() { return []; },
    async abort() { this.abortCalls++; },
    async disconnect() {},
  };
}

function meta(eventId, source = 'teams', extra = {}) {
  return { source, originEventId: eventId, ...extra };
}

function makeWorker(session, extra = {}) {
  const calls = { replies: [], completed: [], failed: [], ended: [] };
  const worker = new ConversationWorker({
    conversationId: 'conv-steer-test',
    systemPrompt: 'test',
    workspaceDir: tmpdir(),
    sessionFactory: async () => session,
    onSessionId: () => {},
    onReply: async (text, m) => { calls.replies.push({ text, meta: m }); },
    onTurnEnd: async (m, aborted) => { calls.ended.push({ meta: m, aborted }); },
    onTurnComplete: (ids) => { calls.completed.push(ids); },
    onMessageFailed: (eventId, err) => { calls.failed.push({ eventId, message: err.message }); },
    log: () => {},
    ...extra,
  });
  return { worker, calls };
}

test('resume explains an unavailable destination only for a foreign live marker, without replacing the session', async t => {
  const root = mkdtempSync(join(tmpdir(), 'twin-sdk-resume-'));
  const session = makeFakeSession();
  const dir = join(root, 'session-state', session.sessionId);
  mkdirSync(dir, { recursive: true });
  const lock = join(dir, `inuse.${process.ppid}.lock`);
  writeFileSync(lock, String(process.ppid));
  const unavailable = new Error('Request session.management.configure failed with message: The destination session is not available');
  let failure = unavailable, attempts = 0;
  const disconnect = t.mock.method(session, 'disconnect');
  const { worker } = makeWorker(session, {
    sessionFactory: undefined, resumeSessionId: session.sessionId, configDir: root,
    clientFactory: async () => ({ resumeSession: async () => session }),
    onSessionReady: async () => { attempts++; throw failure; },
  });
  t.after(async () => {
    await worker.shutdownAndWait();
    rmSync(root, { recursive: true, force: true });
  });
  await assert.rejects(worker.warmUp(), err => {
    assert.equal(err.cause, unavailable);
    assert.ok(err.message.startsWith(unavailable.message));
    assert.match(err.message, /reused PID.*retry/);
    assert.ok(!err.message.includes(String(process.ppid)) && !err.message.includes(root));
    return true;
  });
  assert.equal(worker.hasLiveSession(), false);
  assert.equal(readFileSync(lock, 'utf8'), String(process.ppid));
  failure = new Error('unrelated setup error');
  await assert.rejects(worker.warmUp(), err => err === failure);
  rmSync(lock);
  writeFileSync(join(dir, `inuse.${process.pid}.lock`), String(process.pid));
  failure = unavailable;
  await assert.rejects(worker.warmUp(), err => err === unavailable);
  assert.equal(attempts, 3);
  assert.equal(disconnect.mock.callCount(), 3);
  assert.deepEqual(session.sends, []);
});

test('immediate send with prepareInput succeeds during active native/spontaneous SDK turn and still aborts on real cancellation', async t => {
  const session = makeFakeSession();
  let entered = deferred();
  let preparation = deferred();
  const { worker, calls } = makeWorker(session, {
    ownerAadId: 'owner',
    agentMode: 'autopilot',
    prepareInput: async () => {
      entered.resolve();
      await preparation.promise;
    },
  });
  t.after(async () => {
    preparation.resolve();
    await worker.shutdownAndWait();
  });
  await worker.warmUp();

  // Idle session with no active turn must still reject boundToCurrentTurn guards.
  assert.equal(worker.dispatcher.currentGeneration(), undefined);
  assert.equal(worker.publicationGuard({ boundToCurrentTurn: true }).current(), false);

  // Start a native/spontaneous SDK turn (generation === undefined, sdkTurnInFlight === true).
  session.emit({ type: 'assistant.turn_start', data: { turnId: 'native-1' } });
  await settle();
  assert.equal(worker.dispatcher.currentGeneration(), undefined);
  assert.equal(worker.sdkTurnInFlight, true);

  worker.pushUserTurn('Follow-up during native turn', meta('native-steer-ok', 'teams', { actorAadId: 'owner' }), undefined, steeringNormal);
  await entered.promise;
  preparation.resolve();
  await settle();

  assert.deepEqual(calls.failed, []);
  assert.equal(session.sends.length, 1);
  assert.equal(session.sends[0].mode, 'immediate');
  assert.equal(session.sends[0].prompt, 'Follow-up during native turn');

  // Real abort during prepareInput on the same native turn must still fail closed and drop stale input.
  entered = deferred();
  preparation = deferred();
  worker.pushUserTurn('Canceled native follow-up', meta('native-steer-canceled', 'teams', { actorAadId: 'owner' }), undefined, steeringNormal);
  await entered.promise;
  assert.equal(await worker.abortCurrentTurn(), true);
  preparation.resolve();
  await settle();

  assert.equal(session.sends.length, 1, 'aborted native follow-up must not be submitted after prepareInput resolves');
  assert.equal(calls.failed.some(entry => entry.eventId === 'native-steer-canceled'), true);

  session.emit({ type: 'session.idle', data: { aborted: true } });
  await settle();
  assert.equal(worker.isBusy(), false);
});

test('session.idle after ACKed immediate sends waits for queued user.message deliveries before finalizing generation', async t => {
  const session = makeFakeSession();
  const timer = makeManualClock();
  let prepareCalls = 0;
  const { worker, calls } = makeWorker(session, {
    ownerAadId: 'owner',
    agentMode: 'autopilot',
    clock: timer.clock,
    setTimer: timer.setTimer,
    clearTimer: timer.clearTimer,
    queuedImmediateIdleGraceMs: 5_000,
    prepareInput: async () => { prepareCalls += 1; },
  });
  t.after(() => worker.shutdownAndWait());

  // Schedule turn opens generation 1 and CLI consumes opener sdk-message-1.
  worker.pushUserTurn('Schedule run', meta('sched-1', 'schedule'), undefined, steeringDeferred);
  await settle();
  session.emit({ type: 'user.message', data: { messageId: 'sdk-message-1', delivery: 'idle', content: 'Schedule run' } });
  session.emit({ type: 'assistant.turn_start', data: {} });
  await settle();

  // Owner sends two immediate messages during the active schedule turn; CLI ACKs both as queued.
  worker.pushUserTurn('Owner follow-up 1', meta('owner-1', 'teams', { actorAadId: 'owner' }), undefined, steeringNormal);
  await settle();
  worker.pushUserTurn('Owner follow-up 2', meta('owner-2', 'teams', { actorAadId: 'owner' }), undefined, steeringNormal);
  await settle();
  assert.equal(session.sends.length, 3);

  // Schedule turn completes and emits session.idle BEFORE CLI delivers sdk-message-2 and sdk-message-3.
  session.emit({ type: 'session.task_complete', data: { summary: '<silent/>' } });
  session.emit({ type: 'session.idle', data: {} });
  await settle();

  assert.deepEqual(calls.completed, [], 'must not prematurely mark undelivered immediate messages answered');
  assert.equal(worker.dispatcher.currentGeneration(), 1, 'generation must remain active while queued immediate messages await delivery');
  assert.equal(timer.pending(), 1, 'bounded grace timer is armed');

  // CLI dequeues first queued message (sdk-message-2); grace timer cancels, generation stays 1.
  session.emit({ type: 'user.message', data: { messageId: 'sdk-message-2', delivery: 'queued', content: 'Owner follow-up 1' } });
  session.emit({ type: 'assistant.turn_start', data: {} });
  await settle();
  assert.equal(timer.pending(), 0, 'delivering queued message cancels the prior grace timer');

  // First queued turn finishes while sdk-message-3 is STILL undelivered -> still must not finalize generation 1.
  session.emit({ type: 'session.idle', data: {} });
  await settle();
  assert.deepEqual(calls.completed, []);
  assert.equal(worker.dispatcher.currentGeneration(), 1);

  // CLI dequeues second queued message (sdk-message-3); Owner steers a 3rd follow-up with prepareInput active.
  session.emit({ type: 'user.message', data: { messageId: 'sdk-message-3', delivery: 'queued', content: 'Owner follow-up 2' } });
  session.emit({ type: 'assistant.turn_start', data: {} });
  await settle();
  worker.pushUserTurn('Owner follow-up 3', meta('owner-3', 'teams', { actorAadId: 'owner' }), undefined, steeringNormal);
  await settle();
  assert.deepEqual(calls.failed, []);
  assert.equal(session.sends.length, 4);
  assert.ok(prepareCalls >= 4);
  session.emit({ type: 'user.message', data: { messageId: 'sdk-message-4', delivery: 'steering', content: 'Owner follow-up 3' } });

  // All ACKed immediate messages have been delivered; final session.idle finalizes generation 1.
  session.emit({ type: 'session.idle', data: {} });
  await settle();
  assert.deepEqual(calls.completed, [['sched-1', 'owner-1', 'owner-2', 'owner-3']]);
  assert.equal(worker.dispatcher.currentGeneration(), undefined);
  assert.equal(worker.isBusy(), false);
});

test('pending immediate delivery idle guard respects queue.pendingItems empty confirmation, bounded grace expiry, and abort', async t => {
  // Subcase A: queue.pendingItems() confirms CLI queue is empty -> immediate idle acceptance without hanging.
  const emptyQueueSession = makeFakeSession();
  emptyQueueSession.rpc.queue = {
    pendingItems: async () => ({ items: [], steeringMessages: [], inFlightSteeringCount: 0 }),
  };
  const timerA = makeManualClock();
  const { worker: workerA, calls: callsA } = makeWorker(emptyQueueSession, {
    ownerAadId: 'owner',
    clock: timerA.clock,
    setTimer: timerA.setTimer,
    clearTimer: timerA.clearTimer,
    queuedImmediateIdleGraceMs: 5_000,
  });
  t.after(() => workerA.shutdownAndWait());
  workerA.pushUserTurn('Opener', meta('op-a', 'schedule'), undefined, steeringDeferred);
  await settle();
  emptyQueueSession.emit({ type: 'user.message', data: { messageId: 'sdk-message-1', delivery: 'idle', content: 'Opener' } });
  workerA.pushUserTurn('Withdrawn steer', meta('steer-a', 'teams', { actorAadId: 'owner' }), undefined, steeringNormal);
  await settle();
  emptyQueueSession.emit({ type: 'session.idle', data: {} });
  await settle();
  assert.deepEqual(callsA.completed, [['op-a', 'steer-a']], 'empty CLI queue probe accepts idle immediately');
  assert.equal(timerA.pending(), 0);

  // Subcase B: queue.pendingItems() reports item queued, but CLI never delivers -> bounded grace timer finalizes without hang.
  const stuckQueueSession = makeFakeSession();
  stuckQueueSession.rpc.queue = {
    pendingItems: async () => ({
      items: [{ id: 'q1', messageId: 'sdk-message-2', kind: 'message', displayText: 'Stuck steer', agentMode: 'interactive' }],
      steeringMessages: [],
      inFlightSteeringCount: 0,
    }),
  };
  const timerB = makeManualClock();
  const { worker: workerB, calls: callsB } = makeWorker(stuckQueueSession, {
    ownerAadId: 'owner',
    clock: timerB.clock,
    setTimer: timerB.setTimer,
    clearTimer: timerB.clearTimer,
    queuedImmediateIdleGraceMs: 5_000,
  });
  t.after(() => workerB.shutdownAndWait());
  workerB.pushUserTurn('Opener', meta('op-b', 'schedule'), undefined, steeringDeferred);
  await settle();
  stuckQueueSession.emit({ type: 'user.message', data: { messageId: 'sdk-message-1', delivery: 'idle', content: 'Opener' } });
  workerB.pushUserTurn('Stuck steer', meta('steer-b', 'teams', { actorAadId: 'owner' }), undefined, steeringNormal);
  await settle();
  stuckQueueSession.emit({ type: 'session.idle', data: {} });
  await settle();
  assert.deepEqual(callsB.completed, [], 'defers while queued item is reported pending');
  timerB.advance(3_000);
  // A repeated idle without delivery progress must not extend the bounded deadline.
  stuckQueueSession.emit({ type: 'session.idle', data: {} });
  await settle();
  assert.deepEqual(callsB.completed, []);
  timerB.advance(2_000);
  await settle();
  assert.deepEqual(callsB.completed, [['op-b', 'steer-b']], 'grace timeout finalizes turn instead of hanging non-idle forever');
  assert.equal(workerB.isBusy(), false);

  // Subcase C: aborted idle never defers even with undelivered immediate messages.
  const abortSession = makeFakeSession();
  const timerC = makeManualClock();
  const { worker: workerC, calls: callsC } = makeWorker(abortSession, {
    ownerAadId: 'owner',
    clock: timerC.clock,
    setTimer: timerC.setTimer,
    clearTimer: timerC.clearTimer,
    queuedImmediateIdleGraceMs: 5_000,
  });
  t.after(() => workerC.shutdownAndWait());
  workerC.pushUserTurn('Opener', meta('op-c', 'schedule'), undefined, steeringDeferred);
  await settle();
  abortSession.emit({ type: 'user.message', data: { messageId: 'sdk-message-1', delivery: 'idle', content: 'Opener' } });
  workerC.pushUserTurn('Aborted steer', meta('steer-c', 'teams', { actorAadId: 'owner' }), undefined, steeringNormal);
  await settle();
  abortSession.emit({ type: 'session.idle', data: { aborted: true } });
  await settle();
  assert.deepEqual(callsC.completed, [['op-c', 'steer-c']]);
  assert.equal(timerC.pending(), 0);
});

test('grace-expiry timer defers to active guarded stop and settleImmediateSend re-checks in-flight sends after async queue probe', async t => {
  // Subcase A: Guarded stop active when grace timer fires must NOT call finishTurn(false) or set completedTurnBoundary.
  const stopSession = makeFakeSession();
  stopSession.rpc.queue = {
    pendingItems: async () => ({
      items: [{ id: 'q1', messageId: 'sdk-message-2', kind: 'message', displayText: 'Queued', agentMode: 'interactive' }],
      steeringMessages: [],
      inFlightSteeringCount: 0,
    }),
  };
  const timerA = makeManualClock();
  const { worker: workerA, calls: callsA } = makeWorker(stopSession, {
    ownerAadId: 'owner',
    clock: timerA.clock,
    setTimer: timerA.setTimer,
    clearTimer: timerA.clearTimer,
    queuedImmediateIdleGraceMs: 5_000,
  });
  t.after(() => workerA.shutdownAndWait());

  workerA.pushUserTurn('Opener', meta('op-stop', 'schedule'), undefined, steeringDeferred);
  await settle();
  stopSession.emit({ type: 'user.message', data: { messageId: 'sdk-message-1', delivery: 'idle', content: 'Opener' } });
  workerA.pushUserTurn('Queued follow-up', meta('steer-stop', 'teams', { actorAadId: 'owner' }), undefined, steeringNormal);
  await settle();
  stopSession.emit({ type: 'session.idle', data: {} });
  await settle();
  assert.equal(timerA.pending(), 1);

  // Simulate guarded /stop entering abort phase while grace timer is armed.
  workerA.guardedStopGeneration = 1;
  workerA.guardedStopPhase = 'aborting';
  timerA.advance(5_000);
  await settle();
  assert.deepEqual(callsA.completed, [], 'grace timer must not mark guarded-stopped generation completed');
  assert.deepEqual(workerA.deferredGuardedStopIdle, { generation: 1, aborted: false });

  // Clean up guarded stop state so teardown completes cleanly.
  workerA.guardedStopGeneration = null;
  workerA.guardedStopPhase = null;
  workerA.deferredGuardedStopIdle = null;
  stopSession.emit({ type: 'session.idle', data: { aborted: true } });
  await settle();

  // Subcase B: A new immediate send starting during settleImmediateSend's async queue probe re-arms deferredIdle.
  const probeGate = deferred();
  let sendCount = 0;
  let blockThirdSend = null;
  const probeSession = makeFakeSession();
  probeSession.send = async (input) => {
    sendCount++;
    const messageId = `sdk-message-${sendCount}`;
    probeSession.sends.push({ ...input, messageId });
    if (sendCount === 3) {
      throw new Error('transient second steer failure');
    }
    if (sendCount === 4 && blockThirdSend) {
      await blockThirdSend.promise;
    }
    return messageId;
  };
  probeSession.rpc.queue = {
    pendingItems: async () => {
      await probeGate.promise;
      return { items: [], steeringMessages: [], inFlightSteeringCount: 0 };
    },
  };
  const timerB = makeManualClock();
  const { worker: workerB, calls: callsB } = makeWorker(probeSession, {
    ownerAadId: 'owner',
    clock: timerB.clock,
    setTimer: timerB.setTimer,
    clearTimer: timerB.clearTimer,
    queuedImmediateIdleGraceMs: 5_000,
  });
  t.after(async () => {
    probeGate.resolve();
    blockThirdSend?.resolve();
    await workerB.shutdownAndWait();
  });

  workerB.pushUserTurn('Opener', meta('op-b2', 'schedule'), undefined, steeringDeferred);
  await settle();
  probeSession.emit({ type: 'user.message', data: { messageId: 'sdk-message-1', delivery: 'idle', content: 'Opener' } });
  // Immediate send #1 succeeds and remains pending delivery (sdk-message-2).
  workerB.pushUserTurn('Steer 1', meta('steer-b1', 'teams', { actorAadId: 'owner' }), undefined, steeringNormal);
  await settle();

  // Hold a failing immediate send (#2) across session.idle so deferredIdle fires settleImmediateSend().
  let failSendGate = deferred();
  const origSend = probeSession.send;
  probeSession.send = async (input) => {
    if (sendCount === 2) {
      await failSendGate.promise;
    }
    return origSend(input);
  };
  workerB.pushUserTurn('Steer 2 fails', meta('steer-b2', 'teams', { actorAadId: 'owner' }), undefined, steeringNormal);
  await settle();
  // session.idle arrives while steer-b2 is still in flight -> arms deferredIdle.
  probeSession.emit({ type: 'session.idle', data: {} });
  await settle();
  assert.deepEqual(callsB.completed, []);

  // Let steer-b2 fail -> settleImmediateSend() starts async queue.pendingItems() probe (blocked on probeGate).
  failSendGate.resolve();
  await settle();

  // While the async probe is in flight, a new immediate send (#3) starts and stays in flight.
  blockThirdSend = deferred();
  workerB.pushUserTurn('Steer 3 during probe', meta('steer-b3', 'teams', { actorAadId: 'owner' }), undefined, steeringNormal);
  await settle();

  // Resolve the probe as empty ('accept'): must re-arm deferredIdle instead of finalizing prematurely!
  probeGate.resolve();
  await settle();
  assert.deepEqual(callsB.completed, [], 'must not finalize while new immediate send started during async probe');
  assert.equal(workerB.dispatcher.currentGeneration(), 1);

  // Release Steer 3 -> succeeds, discards deferredIdle; final idle completes generation cleanly.
  blockThirdSend.resolve();
  await settle();
  probeSession.emit({ type: 'user.message', data: { messageId: 'sdk-message-4', delivery: 'steering', content: 'Steer 3 during probe' } });
  probeSession.emit({ type: 'session.idle', data: {} });
  await settle();
  assert.equal(workerB.dispatcher.currentGeneration(), undefined);
});

test('queued immediate user.message arriving during slow task_complete reply delivery prevents premature autopilot_stopped finalization', async t => {
  const steeringGuarded = { mode: 'steering', classification: 'normal', steeringProfile: 'guarded' };
  const session = makeFakeSession();
  const replyGate = deferred();
  let holdFirstReply = true;
  const { worker, calls } = makeWorker(session, {
    ownerAadId: 'owner',
    agentMode: 'autopilot',
    onReply: async (text, replyMeta) => {
      calls.replies.push({ text, meta: replyMeta });
      if (holdFirstReply) {
        holdFirstReply = false;
        await replyGate.promise;
      }
    },
  });
  t.after(async () => {
    replyGate.resolve();
    await worker.shutdownAndWait();
  });

  // Generation 1 opens for participant A (sdk-message-1); participant B queues in FIFO under guarded steering.
  worker.pushUserTurn('Participant A question', meta('part-a', 'teams', { actorAadId: 'user-a' }), undefined, steeringGuarded);
  await settle();
  session.emit({ type: 'user.message', data: { messageId: 'sdk-message-1', delivery: 'idle', content: 'Participant A question' } });
  session.emit({ type: 'assistant.turn_start', data: { turnId: '0' } });
  await settle();

  worker.pushUserTurn('Participant B question', meta('part-b', 'teams', { actorAadId: 'user-b' }), undefined, steeringGuarded);
  await settle();
  assert.equal(worker.dispatcher.queueDepth(), 1);

  // Owner steers immediately into generation 1 (sdk-message-2), queued by CLI behind the finishing turn.
  worker.pushUserTurn('Owner follow-up', meta('owner-steer', 'teams', { actorAadId: 'owner' }), undefined, steeringGuarded);
  await settle();
  assert.equal(session.sends.length, 2);
  assert.equal(session.sends[1].mode, 'immediate');

  // Turn 1 emits task_complete whose reply delivery blocks managedEventTail.
  session.emit({
    type: 'session.task_complete',
    id: 'tc-part-a',
    data: { summary: '<reply>Answer for Participant A</reply>' },
  });
  await settle();

  // While deliverReply is still awaiting Teams, CLI stops Turn 1 and starts Turn 2 for sdk-message-2.
  session.emit({
    type: 'session.autopilot_stopped',
    id: 'stop-part-a',
    data: { requestId: 'sdk-message-1', reason: 'task_complete' },
  });
  session.emit({
    type: 'user.message',
    data: { messageId: 'sdk-message-2', delivery: 'queued', content: 'Owner follow-up' },
  });
  session.emit({ type: 'assistant.turn_start', data: { turnId: '0' } });

  // Release the blocked Teams reply so managedEventTail drains stop-part-a, user.message, and turn_start.
  replyGate.resolve();
  await settle();

  // Generation 1 MUST remain active for Owner follow-up; it must NOT prematurely mark owner-steer answered or drop nativeSdkTurnInFlight.
  assert.deepEqual(calls.completed, [], 'must not prematurely finalize generation 1 before queued immediate turn finishes');
  assert.equal(worker.dispatcher.currentGeneration(), 1, 'generation 1 must stay active through the queued immediate follow-up');
  assert.equal(worker.nativeSdkTurnInFlight, true, 'earlier autopilot_stopped must not clobber newer assistant.turn_start sync state');
  assert.equal(worker.dispatcher.queueDepth(), 1, 'participant B remains queued until generation 1 completes');

  // Queued Owner follow-up finishes -> generation 1 finalizes cleanly and dequeues Participant B as generation 2.
  session.emit({
    type: 'session.task_complete',
    id: 'tc-owner-steer',
    data: { summary: '<reply>Answer for Owner</reply>' },
  });
  session.emit({
    type: 'session.autopilot_stopped',
    id: 'stop-owner-steer',
    data: { requestId: 'sdk-message-2', reason: 'task_complete' },
  });
  session.emit({ type: 'session.idle', data: {} });
  await settle();

  assert.deepEqual(calls.completed, [['part-a', 'owner-steer']]);
  assert.equal(worker.dispatcher.currentGeneration(), 2, 'FIFO-queued Participant B must dequeue into generation 2');
  assert.equal(worker.dispatcher.queueDepth(), 0);
  assert.equal(session.sends.length, 3);
  assert.equal(session.sends[2].prompt, 'Participant B question');

  // Clean up generation 2.
  session.emit({ type: 'user.message', data: { messageId: 'sdk-message-3', delivery: 'idle', content: 'Participant B question' } });
  session.emit({ type: 'assistant.turn_start', data: { turnId: '0' } });
  session.emit({ type: 'session.task_complete', id: 'tc-part-b', data: { summary: '<reply>Answer for Participant B</reply>' } });
  session.emit({ type: 'session.autopilot_stopped', id: 'stop-part-b', data: { requestId: 'sdk-message-3', reason: 'task_complete' } });
  session.emit({ type: 'session.idle', data: {} });
  await settle();

  assert.deepEqual(calls.completed, [['part-a', 'owner-steer'], ['part-b']]);
  assert.equal(worker.isBusy(), false);
});

const prompts = (session) => session.sends.map((s) => s.prompt);

test('native autopilot source=system turn finalizes on assistant.idle after task_complete when background work suppresses session.idle', async t => {
  const session = makeFakeSession();
  const { worker, calls } = makeWorker(session, { ownerAadId: 'owner', agentMode: 'autopilot' });
  t.after(() => worker.shutdownAndWait());
  worker.pushUserTurn('Monitor event', { source: 'system', scenario: 'external-monitor' });
  await settle();
  assert.equal(session.sends[0].source, 'system');
  assert.equal(session.sends[0].agentMode, 'autopilot');
  session.emit({ type: 'assistant.turn_start', data: {} });
  worker.pushUserTurn('Owner follow-up', meta('owner-1', 'teams', { actorAadId: 'owner' }), undefined, steeringNormal);
  await settle();
  assert.deepEqual(prompts(session), ['Monitor event']);
  session.emit({ type: 'session.task_complete', id: 'sys-done', data: { summary: '<silent/>' } });
  session.emit({ type: 'assistant.turn_end', data: {} });
  session.emit({ type: 'assistant.idle', data: {} });
  await settle();
  assert.deepEqual(calls.completed, [[]]);
  assert.deepEqual(prompts(session), ['Monitor event', 'Owner follow-up']);
  session.emit({ type: 'assistant.turn_start', data: {} });
  session.emit({ type: 'session.task_complete', id: 'owner-done', data: { summary: '<reply>All good.</reply>' } });
  session.emit({ type: 'session.autopilot_stopped', data: { requestId: 'sdk-message-2', reason: 'task_complete' } });
  await settle();
  assert.deepEqual(calls.completed, [[], ['owner-1']]);
  assert.equal(worker.isBusy(), false);
});

test('trailing session.idle after completed source=system assistant.idle does not prematurely finalize a queued source=system turn', async t => {
  const session = makeFakeSession();
  const { worker, calls } = makeWorker(session, { ownerAadId: 'owner', agentMode: 'autopilot' });
  t.after(() => worker.shutdownAndWait());
  worker.pushUserTurn('System one', { source: 'system', scenario: 'external-monitor' });
  await settle();
  session.emit({ type: 'assistant.turn_start', data: {} });
  worker.pushUserTurn('System two', { source: 'system' });
  await settle();
  session.emit({ type: 'session.task_complete', id: 'sys-1-done', data: { summary: '<silent/>' } });
  session.emit({ type: 'assistant.idle', data: {} });
  await settle();
  assert.deepEqual(prompts(session), ['System one', 'System two']);
  session.emit({ type: 'session.idle', data: { mode: 'autopilot' } });
  await settle();
  assert.deepEqual(calls.completed, [[]], 'trailing session.idle from System one must not finalize System two before it runs');
  assert.equal(worker.isBusy(), true);
  session.emit({ type: 'assistant.turn_start', data: {} });
  session.emit({ type: 'assistant.message', data: { content: '<reply>System two done.</reply>' } });
  session.emit({ type: 'session.idle', data: { mode: 'autopilot' } });
  await settle();
  assert.deepEqual(calls.completed, [[], []]);
  assert.equal(worker.isBusy(), false);
});

test('aborted session.idle before turn_start is not swallowed after completed source=system assistant.idle', async t => {
  const session = makeFakeSession();
  const { worker, calls } = makeWorker(session, { ownerAadId: 'owner', agentMode: 'autopilot' });
  t.after(() => worker.shutdownAndWait());
  worker.pushUserTurn('System A', { source: 'system', scenario: 'external-monitor' });
  await settle();
  session.emit({ type: 'assistant.turn_start', data: {} });
  worker.pushUserTurn('System B', { source: 'system' });
  worker.pushUserTurn('Owner C', meta('owner-c', 'teams', { actorAadId: 'owner' }), undefined, steeringNormal);
  await settle();
  session.emit({ type: 'session.task_complete', id: 'sys-a-done', data: { summary: '<silent/>' } });
  session.emit({ type: 'assistant.idle', data: {} });
  await settle();
  assert.deepEqual(prompts(session), ['System A', 'System B']);
  const aborted = await worker.abortCurrentTurn();
  assert.equal(aborted, true);
  session.emit({ type: 'session.idle', data: { mode: 'autopilot', aborted: true } });
  await settle();
  assert.deepEqual(prompts(session), ['System A', 'System B', 'Owner C']);
  session.emit({ type: 'assistant.turn_start', data: {} });
  session.emit({ type: 'session.task_complete', id: 'owner-c-done', data: { summary: '<reply>C done.</reply>' } });
  session.emit({ type: 'session.autopilot_stopped', data: { requestId: 'sdk-message-3', reason: 'task_complete' } });
  await settle();
  assert.deepEqual(calls.completed, [[], [], ['owner-c']]);
  assert.equal(worker.isBusy(), false);
});

test('back-to-back native turn_start after completed source=system assistant.idle preserves stopGuardedTurn visibility during onTurnEnd', async t => {
  const session = makeFakeSession();
  const holdTurnEnd = deferred();
  const { worker } = makeWorker(session, {
    ownerAadId: 'owner',
    agentMode: 'autopilot',
    onTurnEnd: async () => { await holdTurnEnd.promise; },
  });
  t.after(async () => { holdTurnEnd.resolve(); await worker.shutdownAndWait(); });
  worker.pushUserTurn('System A', { source: 'system', scenario: 'external-monitor' });
  await settle();
  session.emit({ type: 'assistant.turn_start', data: {} });
  session.emit({ type: 'session.task_complete', id: 'sys-a-done', data: { summary: '<silent/>' } });
  session.emit({ type: 'assistant.idle', data: {} });
  session.emit({ type: 'assistant.turn_start', data: {} });
  await settle();
  const stop = await worker.stopGuardedTurn();
  assert.equal(stop.active, true);
  assert.equal(session.abortCalls, 1);
  holdTurnEnd.resolve();
  session.emit({ type: 'session.idle', data: { mode: 'autopilot', aborted: true } });
  await settle();
  assert.equal(worker.isBusy(), false);
});
