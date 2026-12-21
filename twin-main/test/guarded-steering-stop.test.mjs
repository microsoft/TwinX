// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { canGuardedSteer, parseGuardedStopCommand } from '../dist/agent/guarded-steering.js';
import { ConversationWorker } from '../dist/agent/worker.js';
import { Orchestrator } from '../dist/agent/orchestrator.js';
import { openDb, migrate } from '../dist/db.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { EventsRepo } from '../dist/repo/events.js';
import { PendingEventsRepo } from '../dist/repo/pending-events.js';

const CHANNEL_THREAD = '19:abc123@thread.tacv2;messageid=1111';
const SIBLING_THREAD = '19:abc123@thread.tacv2;messageid=2222';
const guarded = { mode: 'steering', classification: 'normal', steeringProfile: 'guarded' };

test('guarded steering accepts the owner in an owner-only test chat', () => {
  assert.equal(canGuardedSteer({
    ownerAadId: 'OWNER-OID',
    opener: { source: 'test-chat', aadId: 'owner-oid' },
    incoming: { source: 'test-chat', aadId: 'owner-oid' },
  }), true);
  assert.equal(canGuardedSteer({
    ownerAadId: 'owner-oid',
    opener: { source: 'test-chat', aadId: 'owner-oid' },
    incoming: { source: 'test-chat', aadId: 'different-user' },
  }), false);
});

test('guarded steering is about identity, not conversation type', () => {
  // A 1:1 and a group chat satisfy the same identity rules a channel thread
  // does; before this, both silently degraded to sequential delivery.
  for (const opener of [{ source: 'teams', aadId: 'owner-oid' }]) {
    assert.equal(canGuardedSteer({
      ownerAadId: 'owner-oid', opener, incoming: { source: 'teams', aadId: 'owner-oid' },
    }), true);
  }
  // The original requester may steer their own turn anywhere.
  assert.equal(canGuardedSteer({
    ownerAadId: 'owner-oid',
    opener: { source: 'teams', aadId: 'requester-oid' },
    incoming: { source: 'teams', aadId: 'requester-oid' },
  }), true);
  // A bystander still cannot.
  assert.equal(canGuardedSteer({
    ownerAadId: 'owner-oid',
    opener: { source: 'teams', aadId: 'requester-oid' },
    incoming: { source: 'teams', aadId: 'someone-else' },
  }), false);
  // MRI is the fallback when no AAD id is known.
  assert.equal(canGuardedSteer({
    ownerAadId: 'owner-oid',
    opener: { source: 'teams', mri: '29:abc' },
    incoming: { source: 'teams', mri: '29:abc' },
  }), true);
  assert.equal(canGuardedSteer({
    ownerAadId: 'owner-oid',
    opener: { source: 'teams', mri: '29:abc' },
    incoming: { source: 'teams', mri: '29:def' },
  }), false);
});

test('Teams and console share the same owner identity without trusting other sources', () => {
  for (const [from, to] of [['teams', 'web-ui'], ['web-ui', 'teams']]) {
    assert.equal(canGuardedSteer({
      ownerAadId: 'OWNER-OID',
      opener: { source: from, aadId: 'owner-oid' },
      incoming: { source: to, aadId: 'OWNER-OID' },
    }), true);
  }
  assert.equal(canGuardedSteer({
    ownerAadId: 'owner-oid',
    opener: { source: 'teams', aadId: 'requester-oid' },
    incoming: { source: 'web-ui', aadId: 'requester-oid' },
  }), true);
  assert.equal(canGuardedSteer({
    ownerAadId: 'owner-oid',
    opener: { source: 'teams', aadId: 'requester-oid' },
    incoming: { source: 'web-ui', aadId: 'other-oid' },
  }), false);
  for (const source of ['schedule', 'twin-subagent']) {
    assert.equal(canGuardedSteer({
      ownerAadId: 'owner-oid',
      opener: { source: 'teams', aadId: 'owner-oid' },
      incoming: { source, aadId: 'owner-oid' },
    }), false);
  }
});

const settle = async (ticks = 8) => {
  for (let i = 0; i < ticks; i += 1) {
    await new Promise((resolve) => setTimeout(resolve, 0));
  }
};

const deferred = () => {
  let resolve;
  let reject;
  const promise = new Promise((res, rej) => {
    resolve = res;
    reject = rej;
  });
  return { promise, resolve, reject };
};

function makeManualClock(start = 1_000) {
  let now = start;
  let nextId = 1;
  const timers = new Map();
  return {
    clock: () => now,
    setTimer(callback, delayMs) {
      const timer = { id: nextId++ };
      timers.set(timer, { callback, at: now + delayMs });
      return timer;
    },
    clearTimer(timer) {
      timers.delete(timer);
    },
    pending: () => timers.size,
  };
}

function makeSession({ openerGate, abortBehaviors = [] } = {}) {
  let handler = () => {};
  let normalSends = 0;
  return {
    sessionId: 'sdk-guarded-stop',
    sends: [],
    abortCalls: 0,
    on(callback) {
      handler = callback;
      return () => { handler = () => {}; };
    },
    send(input) {
      const message = typeof input === 'string' ? { prompt: input } : { ...input };
      this.sends.push(message);
      if (message.mode === undefined) {
        normalSends += 1;
        if (normalSends === 1 && openerGate) return openerGate.promise;
      }
      return Promise.resolve(`sdk-${this.sends.length}`);
    },
    getEvents: async () => [],
    abort() {
      this.abortCalls += 1;
      const behavior = abortBehaviors[this.abortCalls - 1] ?? {};
      if (behavior.emitIdle) {
        handler({ type: 'session.idle', data: { aborted: true } });
      }
      if (behavior.gate) return behavior.gate.promise;
      if (behavior.error) return Promise.reject(behavior.error);
      return Promise.resolve();
    },
    disconnect: async () => {},
    emit(event) {
      handler(event);
    },
  };
}

function makeWorker(sessionFactory, overrides = {}) {
  const timer = makeManualClock();
  const calls = {
    delivered: [],
    canceledBuffered: [],
    canceledActive: [],
    completed: [],
    failed: [],
    replies: [],
    order: [],
  };
  const worker = new ConversationWorker({
    conversationId: CHANNEL_THREAD,
    ownerAadId: 'owner-aad',
    systemPrompt: 'system',
    workspaceDir: process.cwd(),
    sessionFactory,
    onSessionId() {},
    onReply: async (text) => { calls.replies.push(text); },
    onDelivered: (id) => { calls.delivered.push(id); },
    onMessagesCanceled: (ids) => {
      calls.canceledBuffered.push(ids);
      calls.order.push(`buffered:${ids.join(',')}`);
    },
    onTurnCanceled: (ids) => {
      calls.canceledActive.push(ids);
      calls.order.push(`active:${ids.join(',')}`);
    },
    onTurnComplete: (ids) => {
      calls.completed.push(ids);
      calls.order.push(`complete:${ids.join(',')}`);
    },
    onMessageFailed: (id, error) => { calls.failed.push({ id, error: error.message }); },
    clock: timer.clock,
    setTimer: timer.setTimer,
    clearTimer: timer.clearTimer,
    log() {},
    ...overrides,
  });
  return { worker, calls, timer };
}

function userMeta(id, aadId = 'requester-aad', receivedAtMs = 1_000) {
  return {
    originEventId: id,
    source: 'teams',
    actorAadId: aadId,
    actorMri: `29:${aadId}`,
    receivedAtMs,
  };
}

function orchestratorFixture({
  globalMode,
  conversationMode = 'steering',
  conversationProfile = 'guarded',
} = {}) {
  const db = openDb(join(mkdtempSync(join(tmpdir(), 'twin-guarded-stop-')), 'twin.db'));
  migrate(db);
  const conversations = new ConversationsRepo(db);
  const events = new EventsRepo(db);
  const pendingEvents = new PendingEventsRepo(db);
  conversations.upsertOnActivity({
    id: CHANNEL_THREAD,
    kind: 'channel',
    serviceUrl: 'https://smba.example/',
  });
  conversations.setMessageProcessingMode(CHANNEL_THREAD, conversationMode);
  conversations.setSteeringProfile(CHANNEL_THREAD, conversationProfile);
  const sent = [];
  const orchestrator = new Orchestrator({
    ownerUpn: 'owner@example.com',
    ownerAadId: 'owner-aad',
    conversations,
    events,
    pendingEvents,
    schedules: {},
    globalMessageProcessingMode: globalMode,
    log() {},
  });
  orchestrator.sendOneActivity = async (_conv, _activity, text) => {
    sent.push(text);
  };
  return {
    db,
    conversations,
    events,
    pendingEvents,
    orchestrator,
    sent,
    conv: conversations.getEffective(CHANNEL_THREAD),
  };
}

function stopEvent(overrides = {}) {
  return {
    conversationId: CHANNEL_THREAD,
    serviceUrl: 'https://smba.example/',
    text: '/stop',
    controlText: '<at>Jiaqi Twin (You)</at> /stop',
    botMentioned: true,
    actorName: 'Requester',
    actorAadId: 'requester-aad',
    actorMri: '29:requester',
    provenanceSource: 'teams',
    eventSource: 'user',
    activityId: 'stop-command',
    kind: 'channel',
    ...overrides,
  };
}

test('parseGuardedStopCommand accepts only exact mentioned /stop commands', () => {
  for (const controlText of [
    '<at>Jiaqi Twin (You)</at> /stop',
    '<at>Jiaqi Twin (You)</at>, /STOP',
    '/stop <at>Jiaqi Twin (You)</at>',
  ]) {
    assert.equal(parseGuardedStopCommand({ controlText, botMentioned: true }), true);
  }
  for (const controlText of [
    '<at>Jiaqi Twin (You)</at> please /stop',
    '<at>Jiaqi Twin (You)</at> /stop now',
    '<at>Jiaqi Twin (You)</at> <at>Ada</at> /stop',
    '/stop',
  ]) {
    assert.equal(
      parseGuardedStopCommand({ controlText, botMentioned: controlText !== '/stop' }),
      false,
    );
  }
});

test('stopGuardedTurn reports idle without changing the session', async () => {
  const session = makeSession();
  const { worker } = makeWorker(async () => session);
  assert.deepEqual(await worker.stopGuardedTurn(), {
    active: false,
    stopped: false,
    abortIssued: false,
    abortCount: 0,
    canceledBufferedEventIds: [],
    activeEventIdsScheduledForCancel: [],
    ordinaryQueueDepth: 0,
  });
  assert.equal(session.abortCalls, 0);
});

test('stopGuardedTurn reports idle once finalization has already started', async () => {
  const session = makeSession();
  const turnEndGate = deferred();
  const { worker, calls } = makeWorker(async () => session, {
    onTurnEnd: () => turnEndGate.promise,
  });
  worker.pushUserTurn('A', userMeta('a'), undefined, guarded);
  await settle();
  session.emit({ type: 'session.idle', data: {} });
  await settle();
  assert.equal(worker.currentActor(), undefined, 'finalizing opener no longer authorizes requester control');

  const result = await worker.stopGuardedTurn();
  assert.equal(result.active, false);
  assert.equal(result.stopped, false);
  assert.equal(result.abortCount, 0);
  assert.equal(session.abortCalls, 0);

  turnEndGate.resolve();
  await settle();
  assert.deepEqual(calls.canceledActive, []);
  assert.deepEqual(calls.completed, [['a']]);
});

test('acknowledged opener stop preserves FIFO and cancels active opener plus admitted guarded updates before completion', async () => {
  const session = makeSession({ abortBehaviors: [{ emitIdle: true }] });
  const { worker, calls } = makeWorker(async () => session);
  worker.pushUserTurn('A', userMeta('a'), undefined, guarded);
  await settle();
  worker.pushUserTurn('steered', userMeta('b'), undefined, guarded);
  worker.pushUserTurn('ordinary', userMeta('c', 'other-aad'), undefined, guarded);
  await settle();

  const result = await worker.stopGuardedTurn();
  await settle();
  assert.deepEqual(result, {
    active: true,
    stopped: true,
    abortIssued: true,
    abortCount: 1,
    canceledBufferedEventIds: [],
    activeEventIdsScheduledForCancel: ['a', 'b'],
    ordinaryQueueDepth: 1,
  });
  assert.equal(session.abortCalls, 1);
  assert.deepEqual(calls.canceledActive, [['a', 'b']]);
  assert.deepEqual(calls.order.slice(-2), ['active:a,b', 'complete:a,b']);
  assert.equal(session.sends.at(-1).prompt, 'ordinary');
});

test('stop during session creation prevents the stale opener send and uses no abort', async () => {
  const sessionGate = deferred();
  const session = makeSession();
  const { worker, calls } = makeWorker(() => sessionGate.promise);
  worker.pushUserTurn('A', userMeta('a', 'requester-aad', 900), undefined, guarded);
  worker.pushUserTurn('buffered', userMeta('b'), undefined, guarded);
  worker.pushUserTurn('ordinary', userMeta('c', 'other-aad'), undefined, guarded);

  const result = await worker.stopGuardedTurn();
  assert.deepEqual(result, {
    active: true,
    stopped: true,
    abortIssued: false,
    abortCount: 0,
    canceledBufferedEventIds: ['b'],
    activeEventIdsScheduledForCancel: ['a'],
    ordinaryQueueDepth: 1,
  });
  sessionGate.resolve(session);
  await settle();
  assert.equal(session.abortCalls, 0);
  assert.deepEqual(session.sends.map((send) => send.prompt), ['ordinary']);
  assert.deepEqual(calls.canceledActive, [['a']]);
});

test('unresolved opener waits for acknowledgement and requires a second abort', async () => {
  const openerGate = deferred();
  const session = makeSession({
    openerGate,
    abortBehaviors: [{ emitIdle: true }, { emitIdle: true }],
  });
  const { worker, calls } = makeWorker(async () => session);
  worker.pushUserTurn('A', userMeta('a'), undefined, guarded);
  await settle();
  worker.pushUserTurn('ordinary', userMeta('c', 'other-aad'), undefined, guarded);

  let settled = false;
  const stopping = worker.stopGuardedTurn().then((result) => {
    settled = true;
    return result;
  });
  await settle();
  assert.equal(settled, false);
  assert.equal(session.abortCalls, 1);
  assert.deepEqual(calls.completed, []);

  openerGate.resolve('opener-ack');
  const result = await stopping;
  await settle();
  assert.equal(session.abortCalls, 2);
  assert.equal(result.abortCount, 2);
  assert.equal(result.stopped, true);
  assert.deepEqual(calls.canceledActive, [['a']]);
  assert.equal(session.sends.at(-1).prompt, 'ordinary');
});

test('second abort rejection restores the acknowledged turn and preserves active/FIFO ids', async () => {
  const openerGate = deferred();
  const session = makeSession({
    openerGate,
    abortBehaviors: [
      { emitIdle: true },
      { error: new Error('second abort rejected') },
    ],
  });
  const { worker, calls } = makeWorker(async () => session);
  worker.pushUserTurn('A', userMeta('a'), undefined, guarded);
  await settle();
  worker.pushUserTurn('ordinary', userMeta('c', 'other-aad'), undefined, guarded);

  const stopping = worker.stopGuardedTurn();
  await settle();
  openerGate.resolve('opener-ack');
  const result = await stopping;
  assert.equal(result.stopped, false);
  assert.equal(result.abortIssued, false);
  assert.equal(result.abortCount, 1);
  assert.match(result.error, /second abort rejected/);
  assert.deepEqual(calls.canceledActive, []);
  assert.deepEqual(calls.completed, []);
  assert.deepEqual(session.sends.map((send) => send.prompt), ['A']);

  session.emit({ type: 'session.idle', data: {} });
  await settle();
  assert.deepEqual(calls.completed, [['a']]);
  assert.equal(session.sends.at(-1).prompt, 'ordinary');
});

test('first abort rejection restores opener readiness if the unresolved send acknowledged meanwhile', async () => {
  const openerGate = deferred();
  const firstAbort = deferred();
  const session = makeSession({
    openerGate,
    abortBehaviors: [{ gate: firstAbort }],
  });
  const { worker, timer } = makeWorker(async () => session);
  worker.pushUserTurn('A', userMeta('a'), undefined, guarded);
  await settle();

  const stopping = worker.stopGuardedTurn();
  await settle();
  openerGate.resolve('opener-ack');
  await settle();
  firstAbort.reject(new Error('first abort rejected'));
  const result = await stopping;
  assert.equal(result.stopped, false);
  assert.equal(result.abortCount, 0);

  worker.pushUserTurn('B', userMeta('b', 'requester-aad', 1_100), undefined, guarded);
  await settle();
  assert.equal(timer.pending(), 0, 'immediate Guarded admission uses no batching timer');
  assert.equal(session.sends.at(-1).prompt, 'B', 'acknowledged opener resumes immediate Guarded admission');
  assert.equal(session.sends.at(-1).mode, 'immediate');
});

test('abort rejection discards its stale idle and waits for a later natural boundary', async () => {
  const session = makeSession({
    abortBehaviors: [{ emitIdle: true, error: new Error('abort rejected') }],
  });
  const { worker, calls } = makeWorker(async () => session);
  worker.pushUserTurn('A', userMeta('a'), undefined, guarded);
  await settle();
  worker.pushUserTurn('ordinary', userMeta('c', 'other-aad'), undefined, guarded);

  const result = await worker.stopGuardedTurn();
  await settle();
  assert.equal(result.stopped, false);
  assert.deepEqual(calls.canceledActive, []);
  assert.deepEqual(calls.completed, []);
  assert.deepEqual(session.sends.map((send) => send.prompt), ['A']);

  session.emit({ type: 'session.idle', data: {} });
  await settle();
  assert.deepEqual(calls.completed, [['a']]);
  assert.equal(session.sends.at(-1).prompt, 'ordinary');
});

test('concurrent guarded stops share one generation-scoped abort operation', async () => {
  const abortGate = deferred();
  const session = makeSession({
    abortBehaviors: [{ gate: abortGate }],
  });
  const { worker } = makeWorker(async () => session);
  worker.pushUserTurn('A', userMeta('a'), undefined, guarded);
  await settle();

  const first = worker.stopGuardedTurn();
  const second = worker.stopGuardedTurn();
  assert.equal(first, second);
  assert.equal(session.abortCalls, 1);

  abortGate.resolve();
  const [firstResult, secondResult] = await Promise.all([first, second]);
  assert.deepEqual(firstResult, secondResult);
  assert.equal(firstResult.abortCount, 1);
  assert.equal(session.abortCalls, 1);
});

test('terminal session error ends an in-flight stop without reporting cancellation success', async () => {
  const abortGate = deferred();
  const session = makeSession({
    abortBehaviors: [{ gate: abortGate }],
  });
  const { worker, calls } = makeWorker(async () => session);
  worker.pushUserTurn('A', userMeta('a'), undefined, guarded);
  await settle();

  const stopping = worker.stopGuardedTurn();
  await settle();
  session.emit({ type: 'session.error', data: { message: 'session broke' } });
  const outcome = await Promise.race([
    stopping.then((result) => ({ kind: 'result', result })),
    new Promise((resolve) => setTimeout(() => resolve({ kind: 'pending' }), 50)),
  ]);
  if (outcome.kind === 'pending') abortGate.resolve();
  const result = outcome.kind === 'result' ? outcome.result : await stopping;
  await settle();

  assert.equal(outcome.kind, 'result', 'terminal boundary must release the stop without waiting for abort');
  assert.equal(result.stopped, false);
  assert.equal(result.abortIssued, false);
  assert.match(result.error, /session broke/);
  assert.deepEqual(calls.failed.map((entry) => entry.id), ['a']);
  assert.deepEqual(calls.canceledActive, []);
  assert.deepEqual(calls.completed, [['a']]);

  abortGate.resolve();
  await settle();
  assert.deepEqual(calls.canceledActive, []);
});

test('terminal failure wins the abort race but stop waits for failure finalization', async () => {
  const abortGate = deferred();
  const turnEndGate = deferred();
  const session = makeSession({
    abortBehaviors: [{ gate: abortGate }],
  });
  const { worker } = makeWorker(async () => session, {
    onTurnEnd: () => turnEndGate.promise,
  });
  worker.pushUserTurn('A', userMeta('a'), undefined, guarded);
  await settle();

  let settled = false;
  const stopping = worker.stopGuardedTurn().then((result) => {
    settled = true;
    return result;
  });
  await settle();
  session.emit({ type: 'session.error', data: { message: 'terminal failure' } });
  await settle();
  abortGate.resolve();
  await settle();
  assert.equal(settled, false, 'terminal result waits for onTurnEnd failure finalization');

  turnEndGate.resolve();
  const result = await stopping;
  assert.equal(result.stopped, false);
  assert.match(result.error, /terminal failure/);
});

test('authorized guarded updates arriving during stop are canceled instead of queued or sent', async () => {
  const openerGate = deferred();
  const firstAbort = deferred();
  const session = makeSession({
    openerGate,
    abortBehaviors: [{ gate: firstAbort }, { emitIdle: true }],
  });
  const { worker, calls, timer } = makeWorker(async () => session);
  worker.pushUserTurn('A', userMeta('a'), undefined, guarded);
  await settle();

  const stopping = worker.stopGuardedTurn();
  await settle();
  worker.pushUserTurn('late update', userMeta('late'), undefined, guarded);
  assert.deepEqual(calls.canceledBuffered, [['late']]);
  assert.equal(timer.pending(), 0);

  firstAbort.resolve();
  await settle();
  openerGate.resolve('opener-ack');
  const result = await stopping;
  await settle();
  assert.equal(result.stopped, true);
  assert.deepEqual(session.sends.map((send) => send.prompt), ['A']);
});

test('stop cutoff cancels a delayed pre-stop arrival but allows a newly received message', async () => {
  const session = makeSession({
    abortBehaviors: [{ emitIdle: true }],
  });
  const { worker, calls } = makeWorker(async () => session);
  worker.pushUserTurn('A', userMeta('a', 'requester-aad', 900), undefined, guarded);
  await settle();
  const stopped = await worker.stopGuardedTurn();
  await settle();
  assert.equal(stopped.stopped, true);

  worker.pushUserTurn('delayed image', userMeta('delayed', 'requester-aad', 950), undefined, guarded);
  assert.deepEqual(calls.canceledBuffered, [['delayed']]);
  assert.deepEqual(session.sends.map((send) => send.prompt), ['A']);

  worker.pushUserTurn('new request', userMeta('new', 'requester-aad', 1_100), undefined, guarded);
  await settle();
  assert.deepEqual(session.sends.map((send) => send.prompt), ['A', 'new request']);
});

test('stop cutoff uses relay receive time instead of the worker clock domain', async () => {
  const session = makeSession({
    abortBehaviors: [{ emitIdle: true }],
  });
  const timer = makeManualClock(5_000);
  const { worker, calls } = makeWorker(async () => session, {
    clock: timer.clock,
    setTimer: timer.setTimer,
    clearTimer: timer.clearTimer,
  });
  worker.pushUserTurn('A', userMeta('a', 'requester-aad', 900), undefined, guarded);
  await settle();
  const stopped = await worker.stopGuardedTurn(1_000);
  await settle();
  assert.equal(stopped.stopped, true);

  worker.pushUserTurn('after stop', userMeta('after', 'requester-aad', 1_050), undefined, guarded);
  await settle();
  assert.deepEqual(calls.canceledBuffered, []);
  assert.deepEqual(session.sends.map((send) => send.prompt), ['A', 'after stop']);
});

test('stop admission barrier remains active until asynchronous turn finalization completes', async () => {
  const turnEndGate = deferred();
  const session = makeSession({
    abortBehaviors: [{ emitIdle: true }],
  });
  const { worker, calls } = makeWorker(async () => session, {
    onTurnEnd: () => turnEndGate.promise,
  });
  worker.pushUserTurn('A', userMeta('a'), undefined, guarded);
  await settle();

  let settled = false;
  const stopping = worker.stopGuardedTurn().then((result) => {
    settled = true;
    return result;
  });
  await settle();
  assert.equal(settled, false);
  worker.pushUserTurn('late finalizing update', userMeta('late'), undefined, guarded);
  assert.deepEqual(calls.canceledBuffered, [['late']]);

  turnEndGate.resolve();
  const result = await stopping;
  await settle();
  assert.equal(result.stopped, true);
  assert.deepEqual(session.sends.map((send) => send.prompt), ['A']);
});

test('opener rejection finalizes the canceled generation even when the first abort also rejects', async () => {
  const openerGate = deferred();
  const firstAbort = deferred();
  const session = makeSession({
    openerGate,
    abortBehaviors: [{ gate: firstAbort }],
  });
  const { worker, calls } = makeWorker(async () => session);
  worker.pushUserTurn('A', userMeta('a'), undefined, guarded);
  await settle();
  worker.pushUserTurn('ordinary', userMeta('c', 'other-aad'), undefined, guarded);

  const stopping = worker.stopGuardedTurn();
  await settle();
  openerGate.reject(new Error('opener rejected'));
  await settle();
  firstAbort.reject(new Error('first abort rejected'));
  const result = await stopping;
  await settle();

  assert.equal(result.stopped, true);
  assert.equal(result.abortIssued, false);
  assert.equal(result.abortCount, 0);
  assert.deepEqual(calls.canceledActive, [['a']]);
  assert.deepEqual(calls.completed, [['a']]);
  assert.equal(session.sends.at(-1).prompt, 'ordinary');
});

test('same-channel threads keep independent opener identity, immediate sends, workers, and stop effects', async () => {
  const firstSession = makeSession({ abortBehaviors: [{ emitIdle: true }] });
  const secondSession = makeSession();
  const first = makeWorker(async () => firstSession, {
    conversationId: CHANNEL_THREAD,
  });
  const second = makeWorker(async () => secondSession, {
    conversationId: SIBLING_THREAD,
  });

  first.worker.pushUserTurn('A1', userMeta('a1', 'requester-one'), undefined, guarded);
  second.worker.pushUserTurn('A2', userMeta('a2', 'requester-two'), undefined, guarded);
  await settle();
  first.worker.pushUserTurn('B1', userMeta('b1', 'requester-one'), undefined, guarded);
  second.worker.pushUserTurn('B2', userMeta('b2', 'requester-two'), undefined, guarded);
  await settle();

  assert.equal(first.timer.pending(), 0);
  assert.equal(second.timer.pending(), 0);
  assert.equal(firstSession.sends[1].prompt, 'B1');
  assert.equal(secondSession.sends[1].prompt, 'B2');
  assert.equal(first.worker.currentActor().aadId, 'requester-one');
  assert.equal(second.worker.currentActor().aadId, 'requester-two');

  const stopped = await first.worker.stopGuardedTurn();
  await settle();
  assert.deepEqual(stopped.canceledBufferedEventIds, []);
  assert.deepEqual(stopped.activeEventIdsScheduledForCancel, ['a1', 'b1']);
  assert.equal(firstSession.abortCalls, 1);
  assert.equal(secondSession.abortCalls, 0);
  assert.deepEqual(first.calls.canceledActive, [['a1', 'b1']]);
  assert.deepEqual(second.calls.canceledActive, []);
});

test('orchestrator accepts requester stop, records control status, and sends the active warning', async () => {
  const h = orchestratorFixture();
  let stops = 0;
  h.orchestrator.workers.set(CHANNEL_THREAD, {
    lastTurnAt: Date.now(),
    worker: {
      isTurnInFlight: () => true,
      currentActor: () => ({
        aadId: 'REQUESTER-AAD',
        mri: '29:requester',
        source: 'teams',
        turnId: 'active-a',
      }),
      async stopGuardedTurn() {
        stops += 1;
        return {
          active: true,
          stopped: true,
          abortIssued: true,
          abortCount: 1,
          canceledBufferedEventIds: ['buffered-b'],
          activeEventIdsScheduledForCancel: ['active-a'],
          ordinaryQueueDepth: 1,
        };
      },
    },
  });

  assert.equal(await h.orchestrator.tryHandleGuardedStop(stopEvent(), h.conv), true);
  assert.equal(stops, 1);
  assert.equal(h.events.get('stop-command').deliveryStatus, 'answered');
  assert.equal(h.pendingEvents.depth(CHANNEL_THREAD), 0);
  assert.deepEqual(h.sent, [
    'Stopped. Twin will not request new model actions. Already-started external or tool work may still finish.',
  ]);
});

test('orchestrator accepts owner idle stop but lets non-owner idle stop follow normal FIFO', async () => {
  const h = orchestratorFixture();
  assert.equal(await h.orchestrator.tryHandleGuardedStop(stopEvent({
    actorName: 'Owner',
    actorAadId: 'OWNER-AAD',
    actorMri: '29:owner',
  }), h.conv), true);
  assert.equal(h.events.get('stop-command').deliveryStatus, 'answered');
  assert.deepEqual(h.sent, ['Nothing is currently running in this thread.']);

  assert.equal(await h.orchestrator.tryHandleGuardedStop(stopEvent({
    activityId: 'non-owner-idle-stop',
    actorAadId: 'other-aad',
    actorMri: '29:other',
  }), h.conv), false);
  assert.equal(h.events.get('non-owner-idle-stop'), undefined);
});

test('global guarded steering enables /stop even when the chat is sequential and open', async () => {
  const h = orchestratorFixture({
    globalMode: 'steering-guarded',
    conversationMode: 'sequential',
    conversationProfile: 'open',
  });
  assert.equal(await h.orchestrator.tryHandleGuardedStop(stopEvent({
    actorAadId: 'OWNER-AAD',
    actorMri: '29:owner',
  }), h.conv), true);
  assert.deepEqual(h.sent, ['Nothing is currently running in this thread.']);
});

test('global open steering does not enable guarded /stop on a guarded chat', async () => {
  const h = orchestratorFixture({ globalMode: 'steering-open' });
  assert.equal(await h.orchestrator.tryHandleGuardedStop(stopEvent({
    actorAadId: 'OWNER-AAD',
    actorMri: '29:owner',
  }), h.conv), false);
  assert.equal(h.events.get('stop-command'), undefined);
});

test('orchestrator leaves unauthorized active stop for normal admission', async () => {
  const h = orchestratorFixture();
  h.orchestrator.workers.set(CHANNEL_THREAD, {
    lastTurnAt: Date.now(),
    worker: {
      isTurnInFlight: () => true,
      currentActor: () => ({
        aadId: 'requester-aad',
        mri: '29:requester',
        source: 'teams',
      }),
      async stopGuardedTurn() {
        throw new Error('must not be called');
      },
    },
  });
  assert.equal(await h.orchestrator.tryHandleGuardedStop(stopEvent({
    actorAadId: 'other-aad',
    actorMri: '29:other',
  }), h.conv), false);
  assert.equal(h.events.get('stop-command'), undefined);
});

test('orchestrator marks the stop command failed when abort is rejected and preserves active status', async () => {
  const h = orchestratorFixture();
  h.events.append({
    id: 'active-a',
    conversationId: CHANNEL_THREAD,
    source: 'user',
    actorKind: 'user',
    kind: 'message',
    text: 'active',
    raw: {},
    deliveryStatus: 'delivered',
  });
  h.orchestrator.workers.set(CHANNEL_THREAD, {
    lastTurnAt: Date.now(),
    worker: {
      isTurnInFlight: () => true,
      currentActor: () => ({
        aadId: 'requester-aad',
        mri: '29:requester',
        source: 'teams',
      }),
      async stopGuardedTurn() {
        return {
          active: true,
          stopped: false,
          abortIssued: false,
          abortCount: 0,
          canceledBufferedEventIds: ['buffered-b'],
          activeEventIdsScheduledForCancel: [],
          ordinaryQueueDepth: 1,
          error: 'abort rejected',
        };
      },
    },
  });

  assert.equal(await h.orchestrator.tryHandleGuardedStop(stopEvent(), h.conv), true);
  assert.equal(h.events.get('stop-command').deliveryStatus, 'failed');
  assert.equal(h.events.get('active-a').deliveryStatus, 'delivered');
  assert.deepEqual(h.sent, [
    'Twin could not stop the current turn. Buffered guarded updates were canceled, but the current work may continue.',
  ]);
});
