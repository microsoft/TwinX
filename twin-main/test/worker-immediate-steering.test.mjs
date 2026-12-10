import assert from 'node:assert/strict';
import { tmpdir } from 'node:os';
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
    async abort() {},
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
