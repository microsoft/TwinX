// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { restartCopilotRuntime } from '../dist/agent/restart-copilot.js';
import {
  ConversationLifecycleError,
  SessionLifecycleCoordinator,
} from '../dist/agent/session-lifecycle.js';
import { Orchestrator } from '../dist/agent/orchestrator.js';
import { ConversationWorker, SESSION_INIT_TIMEOUT_CODE } from '../dist/agent/worker.js';
import { TestChatRegistry, TestChatLifecycleError } from '../dist/test-chats/registry.js';
import { pendingChannelThreadId } from '../dist/repo/conversations.js';
import { parsePeerToolArgs } from '../dist/agent/peer-tools.js';

function deferred() {
  let resolve;
  let reject;
  const promise = new Promise((res, rej) => {
    resolve = res;
    reject = rej;
  });
  return { promise, resolve, reject };
}

function emptyRestartable() {
  return {
    withRuntimeRestart: action => action(),
    suspendWorkersForRestart: async () => ({ stopped: 0, resume: async () => 0 }),
  };
}

test('restartCopilotRuntime proceeds to CLI stop/start when a worker settles with 60s SESSION_INIT_TIMEOUT during shutdown', { timeout: 5_000 }, async () => {
  let now = 1_700_000_000_000;
  let scheduledDeadline = null;
  const deadlineScheduled = deferred();
  const resumeEntered = deferred();
  const resumeGate = deferred();
  let disconnectedLateSession = 0;
  const worker = new ConversationWorker({
    conversationId: 'conv-timed-out-resume',
    resumeSessionId: 'stale-sdk-session',
    systemPrompt: 'test',
    clock: () => now,
    setTimer: (fn, delayMs) => {
      if (delayMs === 60_000) {
        scheduledDeadline = fn;
        deadlineScheduled.resolve();
      }
      return { delayMs };
    },
    clearTimer: () => {},
    clientFactory: async () => ({
      createSession: () => new Promise(() => {}),
      resumeSession: () => {
        resumeEntered.resolve();
        return resumeGate.promise;
      },
      listModels: async () => [],
    }),
    onSessionId: () => {},
    onReply: async () => {},
    log: () => {},
  });

  const warmPromise = worker.warmUp('stale-sdk-session').catch(err => err);
  await Promise.all([deadlineScheduled.promise, resumeEntered.promise]);
  assert.equal(typeof scheduledDeadline, 'function');
  now += 60_004;
  scheduledDeadline();
  const initErr = await warmPromise;
  assert.equal(initErr.code, SESSION_INIT_TIMEOUT_CODE);
  assert.match(initErr.message, /Stage: resumeSession/);

  const host = Object.create(Orchestrator.prototype);
  host.lifecycle = new SessionLifecycleCoordinator();
  host.opts = {
    conversations: { getEffective: () => ({ id: 'conv-timed-out-resume', enabled: true }) },
    sessions: { get: () => ({ mainSessionId: 'stale-sdk-session' }) },
  };
  host.workers = new Map([['conv-timed-out-resume', { worker }]]);
  host.cancelMessageQueue = () => [];
  host.readActiveTurnSnapshot = () => null;
  host.captureInterruptedTurn = () => null;
  host.detachWorker = (id) => host.workers.delete(id);
  const resumed = [];
  host.getOrCreateWorker = (conv) => ({
    warmUp: async (sid) => { resumed.push(`${conv.id}:${sid}`); },
  });

  let stopped = 0;
  let started = 0;
  const restartPromise = restartCopilotRuntime({
    conversations: host,
    testChats: emptyRestartable(),
    local: { withSharedRuntimeRestart: action => action(0) },
    stop: async () => { stopped += 1; },
    start: async () => { started += 1; },
  });

  await new Promise(resolve => setImmediate(resolve));
  resumeGate.resolve({
    sessionId: 'stale-sdk-session',
    on: () => () => {},
    getEvents: async () => [],
    abort: async () => {},
    disconnect: async () => { disconnectedLateSession += 1; },
    send: async () => 'msg-1',
  });

  const result = await restartPromise;
  assert.equal(disconnectedLateSession, 1, 'late session opened after 60s deadline must still disconnect');
  assert.equal(stopped, 1, 'shared CLI stop must still run');
  assert.equal(started, 1, 'replacement shared CLI must start');
  assert.equal(result.convWorkers, 1);
  assert.equal(result.resumedConvWorkers, 1);
  assert.deepEqual(resumed, ['conv-timed-out-resume:stale-sdk-session']);
});

test('ConversationWorker.shutdownAndWait strictly rejects SESSION_INIT_TIMEOUT when allowRpcTimeout is false', { timeout: 5_000 }, async () => {
  let now = 1_700_000_000_000;
  let scheduledDeadline = null;
  const deadlineScheduled = deferred();
  const resumeEntered = deferred();
  const resumeGate = deferred();
  let disconnectedLateSession = 0;
  const worker = new ConversationWorker({
    conversationId: 'conv-strict-init-timeout',
    resumeSessionId: 'stale-sdk-session',
    systemPrompt: 'test',
    clock: () => now,
    setTimer: (fn, delayMs) => {
      if (delayMs === 60_000) {
        scheduledDeadline = fn;
        deadlineScheduled.resolve();
      }
      return { delayMs };
    },
    clearTimer: () => {},
    clientFactory: async () => ({
      createSession: () => new Promise(() => {}),
      resumeSession: () => {
        resumeEntered.resolve();
        return resumeGate.promise;
      },
      listModels: async () => [],
    }),
    onSessionId: () => {},
    onReply: async () => {},
    log: () => {},
  });

  const warmPromise = worker.warmUp('stale-sdk-session').catch(err => err);
  await Promise.all([deadlineScheduled.promise, resumeEntered.promise]);
  assert.equal(typeof scheduledDeadline, 'function');
  now += 60_005;
  scheduledDeadline();
  const initErr = await warmPromise;
  assert.equal(initErr.code, SESSION_INIT_TIMEOUT_CODE);
  assert.match(initErr.message, /Stage: resumeSession/);

  const shutdownRejection = assert.rejects(
    worker.shutdownAndWait(false),
    /worker session cleanup failed \(session creation: Copilot session initialization timed out/,
  );
  await new Promise(resolve => setImmediate(resolve));
  resumeGate.resolve({
    sessionId: 'stale-sdk-session',
    on: () => () => {},
    getEvents: async () => [],
    abort: async () => {},
    disconnect: async () => { disconnectedLateSession += 1; },
    send: async () => 'msg-1',
  });

  await shutdownRejection;
  assert.equal(disconnectedLateSession, 1);
});

test('ConversationWorker.shutdownAndWait gates disconnected-client and unrelated errors on allowRpcTimeout', async () => {
  // 1. pendingSession disconnected-client: allowed only when allowRpcTimeout: true
  for (const allowRpcTimeout of [true, false]) {
    let rejectGate;
    const gate = new Promise((_, reject) => { rejectGate = reject; });
    const createEntered = deferred();
    const worker = new ConversationWorker({
      conversationId: `conv-init-disc-${allowRpcTimeout}`,
      systemPrompt: 'test',
      clientFactory: async () => ({
        createSession: () => { createEntered.resolve(); return gate; },
        resumeSession: () => new Promise(() => {}),
        listModels: async () => [],
      }),
      onSessionId: () => {},
      onReply: async () => {},
      log: () => {},
    });
    const warm = worker.warmUp().catch(() => {});
    await createEntered.promise;

    const shutdown = worker.shutdownAndWait(false, { allowRpcTimeout });
    const assertion = allowRpcTimeout
      ? shutdown
      : assert.rejects(shutdown, /worker session cleanup failed \(session creation: Client not connected\)/);
    await new Promise(resolve => setImmediate(resolve));
    rejectGate(new Error(allowRpcTimeout ? 'Client disconnected during session initialization' : 'Client not connected'));
    await assertion;
    await warm;
  }

  // 2. pendingSession unrelated error: still rejects even when allowRpcTimeout: true
  {
    let rejectGate;
    const gate = new Promise((_, reject) => { rejectGate = reject; });
    const createEntered = deferred();
    const worker = new ConversationWorker({
      conversationId: 'conv-init-unrelated',
      systemPrompt: 'test',
      clientFactory: async () => ({
        createSession: () => { createEntered.resolve(); return gate; },
        resumeSession: () => new Promise(() => {}),
        listModels: async () => [],
      }),
      onSessionId: () => {},
      onReply: async () => {},
      log: () => {},
    });
    const warm = worker.warmUp().catch(() => {});
    await createEntered.promise;
    const shutdownRejection = assert.rejects(
      worker.shutdownAndWait(false, { allowRpcTimeout: true }),
      /worker session cleanup failed \(session creation: unexpected init failure\)/,
    );
    await new Promise(resolve => setImmediate(resolve));
    rejectGate(new Error('unexpected init failure'));
    await shutdownRejection;
    await warm;
  }

  // 3. abort / disconnect disconnected-client vs unrelated errors
  const makeLiveWorker = async (abortErr, disconnectErr) => {
    const worker = new ConversationWorker({
      conversationId: 'conv-live-cleanup',
      systemPrompt: 'test',
      sessionFactory: async () => ({
        sessionId: 'live-sdk-session',
        on: () => () => {},
        getEvents: async () => [],
        send: async () => 'msg-1',
        abort: () => abortErr ? Promise.reject(abortErr) : Promise.resolve(),
        disconnect: () => disconnectErr ? Promise.reject(disconnectErr) : Promise.resolve(),
      }),
      onSessionId: () => {},
      onReply: async () => {},
      log: () => {},
    });
    await worker.warmUp();
    return worker;
  };

  const disposedErr = Object.assign(new Error('Pending response rejected since connection got disposed'), { code: -32097 });
  const notConnectedErr = new Error('Client not connected');

  const tolerated = await makeLiveWorker(disposedErr, notConnectedErr);
  await tolerated.shutdownAndWait(false, { allowRpcTimeout: true });

  const strict = await makeLiveWorker(disposedErr, notConnectedErr);
  await assert.rejects(
    strict.shutdownAndWait(false, { allowRpcTimeout: false }),
    /worker session cleanup failed \(abort: Pending response rejected since connection got disposed; disconnect: Client not connected\)/,
  );

  const unrelated = await makeLiveWorker(new Error('unexpected abort failure'), null);
  await assert.rejects(
    unrelated.shutdownAndWait(false, { allowRpcTimeout: true }),
    /worker session cleanup failed \(abort: unexpected abort failure\)/,
  );
});

test('parsePeerToolArgs accepts start_task text up to 28,000 chars and rejects 28,001 chars', () => {
  const targetBotId = '22222222-2222-4222-8222-222222222222';
  assert.equal(
    parsePeerToolArgs({ action: 'start_task', targetBotId, text: 'x'.repeat(28_000) }).text.length,
    28_000,
  );
  assert.throws(() => parsePeerToolArgs({ action: 'start_task', targetBotId, text: 'x'.repeat(28_001) }));
});

function familyHost() {
  const log = [];
  const host = Object.create(Orchestrator.prototype);
  host.lifecycle = new SessionLifecycleCoordinator();
  host.log = () => {};
  const convs = {
    parent: { id: 'parent', kind: 'channel', enabled: true },
    child: { id: 'child', kind: 'channel', enabled: true, collaborationParentId: 'parent' },
  };
  const sessions = {
    parent: { mainSessionId: 'parent-session' },
    child: { mainSessionId: 'child-session' },
  };
  host.opts = {
    conversations: {
      get: id => convs[id] ?? null,
      getEffective: id => convs[id] ?? null,
    },
    sessions: {
      get: id => sessions[id] ?? null,
      hasConfiguredModelChange: () => false,
    },
    pendingEvents: { depth: () => 0, clear: () => [], eventIds: () => [] },
    events: { markCanceled: () => {} },
  };
  host.threadRouteStores = { conversations: host.opts.conversations, sessions: host.opts.sessions };
  host.workers = new Map([
    ['parent', { worker: { currentSessionId: () => 'parent-session', shutdownAndWait: async () => {} } }],
    ['child', { worker: { currentSessionId: () => 'child-session', shutdownAndWait: async () => {} } }],
  ]);
  host.cancelMessageQueue = () => [];
  host.readActiveTurnSnapshot = () => null;
  host.captureInterruptedTurn = () => null;
  host.detachWorker = id => host.workers.delete(id);
  return { host, log };
}

test('60s SESSION_INIT_TIMEOUT keeps /stop, /new-session, and /restart consistent without locking out /restart-copilot confirm', async () => {
  let now = 1_700_000_000_000;
  let scheduledDeadline = null;
  const deadlineScheduled = deferred();
  const resumeEntered = deferred();
  const resumeGate = deferred();
  const convId = 'a:conv-init-timeout';
  const worker = new ConversationWorker({
    conversationId: convId,
    resumeSessionId: 'wedged-sdk-session',
    systemPrompt: 'test',
    controlRpcTimeoutMs: 40,
    clock: () => now,
    setTimer: (fn, delayMs) => {
      if (delayMs === 60_000) {
        scheduledDeadline = fn;
        deadlineScheduled.resolve();
      }
      return { delayMs };
    },
    clearTimer: () => {},
    clientFactory: async () => ({
      createSession: () => new Promise(() => {}),
      resumeSession: () => {
        resumeEntered.resolve();
        return resumeGate.promise;
      },
      listModels: async () => [],
    }),
    onSessionId: () => {},
    onReply: async () => {},
    log: () => {},
  });

  const warmPromise = worker.warmUp('wedged-sdk-session').catch(err => err);
  await Promise.all([resumeEntered.promise, deadlineScheduled.promise]);
  assert.equal(typeof scheduledDeadline, 'function');
  now += 60_002;
  scheduledDeadline();
  const initErr = await warmPromise;
  assert.equal(initErr.code, SESSION_INIT_TIMEOUT_CODE);
  assert.equal(worker.isBusy(), true);
  assert.equal(worker.isTurnInFlight(), false);
  assert.equal(worker.hasIsolatedSessionInitialization(), true);

  const host = Object.create(Orchestrator.prototype);
  host.lifecycle = new SessionLifecycleCoordinator();
  host.log = () => {};
  host.opts = {
    conversations: {
      get: id => id === convId ? { id: convId, kind: 'personal', enabled: true } : null,
      getEffective: id => id === convId ? { id: convId, kind: 'personal', enabled: true } : null,
    },
    sessions: {
      get: id => id === convId ? { mainSessionId: 'wedged-sdk-session' } : null,
      hasConfiguredModelChange: () => false,
    },
    pendingEvents: { depth: () => 0, clear: () => [], eventIds: () => [] },
    events: { markCanceled: () => {} },
  };
  host.threadRouteStores = { conversations: host.opts.conversations, sessions: host.opts.sessions };
  host.workers = new Map([[convId, { worker }]]);
  host.cancelMessageQueue = () => [];
  host.readActiveTurnSnapshot = () => null;
  host.captureInterruptedTurn = () => null;
  host.detachWorker = id => host.workers.delete(id);
  const resumed = [];
  host.getOrCreateWorker = conv => ({
    warmUp: async sid => { resumed.push(`${conv.id}:${sid}`); },
  });

  // 1. /stop clearly reports timed-out pending initialization instead of claiming an idle no-op.
  const stopReply = await host.runTeamsCommand(convId, 'stop', '');
  assert.equal(stopReply.ok, true);
  assert.match(stopReply.text, /session initialization timed out/i);
  assert.match(stopReply.text, /\/restart-copilot confirm/);

  // 2. /new-session confirm rejects with CONVERSATION_BUSY and actionable recovery guidance.
  await assert.rejects(
    host.startNewSession(convId),
    err => err instanceof ConversationLifecycleError
      && err.code === 'CONVERSATION_BUSY'
      && /session initialization timed out/i.test(err.message)
      && /\/restart-copilot confirm/.test(err.message),
  );

  // 3. /restart fails fast without holding SessionLifecycleCoordinator or detaching the owning worker.
  await assert.rejects(
    host.restartConversationWorker(convId),
    err => err instanceof ConversationLifecycleError
      && err.code === 'CONVERSATION_BUSY'
      && /\/restart-copilot confirm/.test(err.message),
  );
  assert.equal(host.lifecycle.isLocked(convId), false, '/restart must release per-conversation lifecycle lock');
  assert.equal(host.workers.get(convId)?.worker, worker, 'isolated worker must stay attached to prevent dual-session spawn');

  // 4. Subsequent /new-session confirm does NOT misreport "already being started".
  await assert.rejects(
    host.startNewSession(convId),
    err => err instanceof ConversationLifecycleError
      && err.code === 'CONVERSATION_BUSY'
      && !/already being started/i.test(err.message),
  );

  // 5. /restart-copilot confirm is NOT locked out and recovers cleanly.
  let stopped = 0;
  let started = 0;
  const result = await restartCopilotRuntime({
    conversations: host,
    testChats: emptyRestartable(),
    stop: async () => { stopped += 1; },
    start: async () => { started += 1; },
  });
  assert.equal(stopped, 1);
  assert.equal(started, 1);
  assert.equal(result.convWorkers, 1);
  assert.equal(result.resumedConvWorkers, 1);
  assert.deepEqual(resumed, [`${convId}:wedged-sdk-session`]);
  assert.equal(host.lifecycle.hasMaintenance(), false);
});

test('/restart bounds pre-timeout wedged pendingSession, preserves ownership until settlement, and never locks out /restart-copilot confirm', async () => {
  // Part A: /restart times out boundedly on hung resumeSession; /restart-copilot confirm still recovers via forceStop.
  {
    const convId = 'a:conv-pretimeout-recover';
    const resumeGate = deferred();
    const resumeEntered = deferred();
    const worker = new ConversationWorker({
      conversationId: convId,
      resumeSessionId: 'hung-sdk-1',
      systemPrompt: 'test',
      controlRpcTimeoutMs: 40,
      setTimer: () => ({}),
      clearTimer: () => {},
      clientFactory: async () => ({
        createSession: () => new Promise(() => {}),
        resumeSession: () => { resumeEntered.resolve(); return resumeGate.promise; },
        listModels: async () => [],
      }),
      onSessionId: () => {},
      onReply: async () => {},
      log: () => {},
    });
    const warm = worker.warmUp('hung-sdk-1').catch(() => {});
    await resumeEntered.promise;

    const host = Object.create(Orchestrator.prototype);
    host.lifecycle = new SessionLifecycleCoordinator();
    host.log = () => {};
    host.opts = {
      conversations: {
        get: id => id === convId ? { id: convId, kind: 'personal', enabled: true } : null,
        getEffective: id => id === convId ? { id: convId, kind: 'personal', enabled: true } : null,
      },
      sessions: {
        get: id => id === convId ? { mainSessionId: 'hung-sdk-1' } : null,
        hasConfiguredModelChange: () => false,
      },
      pendingEvents: { depth: () => 0, clear: () => [], eventIds: () => [] },
      events: { markCanceled: () => {} },
    };
    host.threadRouteStores = { conversations: host.opts.conversations, sessions: host.opts.sessions };
    host.workers = new Map([[convId, { worker }]]);
    host.cancelMessageQueue = () => [];
    host.readActiveTurnSnapshot = () => null;
    host.captureInterruptedTurn = () => null;
    host.detachWorker = id => host.workers.delete(id);
    const resumed = [];
    host.getOrCreateWorker = conv => ({ warmUp: async sid => { resumed.push(`${conv.id}:${sid}`); } });

    const t0 = Date.now();
    await assert.rejects(
      host.restartConversationWorker(convId),
      err => err instanceof ConversationLifecycleError
        && err.code === 'CONVERSATION_BUSY'
        && /timed out/i.test(err.message),
    );
    assert.ok(Date.now() - t0 < 2_000, '/restart must fail boundedly instead of hanging forever');
    assert.equal(host.lifecycle.isLocked(convId), false);
    assert.equal(host.workers.get(convId)?.worker, worker, 'worker must stay attached while pendingSession is unsettled');
    assert.equal(worker.isBusy(), true);

    let stopped = 0;
    let started = 0;
    const result = await restartCopilotRuntime({
      conversations: host,
      testChats: emptyRestartable(),
      stop: async () => { stopped += 1; },
      start: async () => { started += 1; },
    });
    assert.equal(stopped, 1);
    assert.equal(started, 1);
    assert.equal(result.convWorkers, 1);
    assert.equal(result.resumedConvWorkers, 1);
    assert.deepEqual(resumed, [`${convId}:hung-sdk-1`]);
    void warm;
  }

  // Part B: If the hung resumeSession later settles on the live CLI, late disconnect runs and the worker auto-detaches.
  {
    const convId = 'a:conv-late-settle';
    const resumeGate = deferred();
    const resumeEntered = deferred();
    let lateDisconnects = 0;
    const worker = new ConversationWorker({
      conversationId: convId,
      resumeSessionId: 'hung-sdk-2',
      systemPrompt: 'test',
      controlRpcTimeoutMs: 40,
      setTimer: () => ({}),
      clearTimer: () => {},
      clientFactory: async () => ({
        createSession: () => new Promise(() => {}),
        resumeSession: () => { resumeEntered.resolve(); return resumeGate.promise; },
        listModels: async () => [],
      }),
      onSessionId: () => {},
      onReply: async () => {},
      log: () => {},
    });
    const warm = worker.warmUp('hung-sdk-2').catch(() => {});
    await resumeEntered.promise;

    const host = Object.create(Orchestrator.prototype);
    host.lifecycle = new SessionLifecycleCoordinator();
    host.log = () => {};
    host.opts = {
      conversations: {
        get: id => id === convId ? { id: convId, kind: 'personal', enabled: true } : null,
        getEffective: id => id === convId ? { id: convId, kind: 'personal', enabled: true } : null,
      },
      sessions: {
        get: id => id === convId ? { mainSessionId: 'hung-sdk-2' } : null,
        hasConfiguredModelChange: () => false,
      },
      pendingEvents: { depth: () => 0, clear: () => [], eventIds: () => [] },
      events: { markCanceled: () => {} },
    };
    host.threadRouteStores = { conversations: host.opts.conversations, sessions: host.opts.sessions };
    host.workers = new Map([[convId, { worker }]]);
    host.cancelMessageQueue = () => [];
    host.readActiveTurnSnapshot = () => null;
    host.captureInterruptedTurn = () => null;
    host.detachWorker = id => host.workers.delete(id);

    await assert.rejects(
      host.restartConversationWorker(convId),
      err => err instanceof ConversationLifecycleError && err.code === 'CONVERSATION_BUSY',
    );
    assert.equal(host.workers.get(convId)?.worker, worker);

    resumeGate.resolve({
      sessionId: 'hung-sdk-2',
      on: () => () => {},
      getEvents: async () => [],
      abort: async () => {},
      disconnect: async () => { lateDisconnects += 1; },
      send: async () => 'msg-1',
    });
    await worker.waitForPendingSessionInitialization();
    await new Promise(resolve => setImmediate(resolve));
    await warm;
    assert.equal(lateDisconnects, 1, 'late-resolving session must still disconnect cleanly');
    assert.equal(worker.hasPendingSessionInitialization(), false);
    assert.equal(host.workers.has(convId), false, 'dead worker must auto-detach once late cleanup settles');
  }
});

test('shutdown of a bound channel post locks its provisional worker before cancelling queued work', async () => {
  const { host } = familyHost();
  const channelScopeId = '19:channel@thread.tacv2';
  const threadId = `${channelScopeId};messageid=123`;
  const owner = pendingChannelThreadId(channelScopeId, 'post');
  host.opts.externalToolPolicy = { enabled: () => false };
  host.threadRouteStores = {
    conversations: { get: id => ({ id, kind: 'channel' }), promotePendingThread() {} },
    occurrences: { findOccurrenceByThread: () => ({ id: 'post', channelScopeId, threadId }) },
  };
  let cancelled = 0, drained = 0;
  host.cancelMessageQueue = () => { cancelled++; return []; };
  const worker = {
    hasPendingSessionInitialization: () => true,
    shutdownAndWait: async () => {
      drained++;
      assert.equal(host.lifecycle.isLocked(owner), true);
      throw Object.assign(new Error('initialization timed out'), { code: 'RPC_CONTROL_TIMEOUT' });
    },
  };
  host.workers = new Map([[owner, { worker }]]);
  await host.lifecycle.runExclusive(owner, () => Error('busy'), async () => {
    await assert.rejects(host.shutdownWorkerDetailed(threadId), { code: 'CONVERSATION_BUSY' });
    assert.equal(cancelled, 0);
  });
  await assert.rejects(host.shutdownWorkerDetailed(threadId), { code: 'CONVERSATION_BUSY' });
  assert.equal(drained, 1);
  assert.equal(host.workers.get(owner)?.worker, worker);
  assert.equal(host.lifecycle.hasMaintenance(), false);
});

for (const outcome of ['rejected', 'timeout', 'closed']) {
  test(`late disconnect after shutdown timeout: ${outcome}`, async t => {
    t.mock.timers.enable({ apis: ['setTimeout'] });
    const { host } = familyHost();
    const entered = deferred(), opened = deferred(), disconnecting = deferred();
    const worker = new ConversationWorker({
      conversationId: 'parent', systemPrompt: 'test', controlRpcTimeoutMs: 40,
      sessionFactory: () => { entered.resolve(); return opened.promise; },
      onSessionId() {}, onReply: async () => {}, log() {},
    });
    host.workers = new Map([['parent', { worker }]]);
    const warm = worker.warmUp();
    await entered.promise;
    const shutdown = assert.rejects(host.shutdownWorkerDetailed('parent'), { code: 'CONVERSATION_BUSY' });
    await new Promise(resolve => setImmediate(resolve));
    t.mock.timers.tick(40);
    await shutdown;
    opened.resolve({
      sessionId: 'parent-session', send: async () => 'message',
      disconnect: async () => {
        disconnecting.resolve();
        if (outcome === 'timeout') return new Promise(() => {});
        if (outcome === 'closed') throw Object.assign(new Error('Connection is closed.'), { code: 1 });
        throw new Error('disconnect failed');
      },
    });
    await Promise.all([warm, disconnecting.promise]);
    t.mock.timers.tick(40);
    await worker.waitForPendingSessionInitialization();
    await new Promise(resolve => setImmediate(resolve));
    const isolated = outcome !== 'closed';
    assert.equal(worker.hasIsolatedSessionInitialization(), isolated);
    assert.equal(host.workers.has('parent'), isolated);
    if (!isolated) return;
    await assert.rejects(host.shutdownWorkerDetailed('parent'), { code: 'CONVERSATION_BUSY' });
    host.getOrCreateWorker = () => ({ warmUp: async () => {} });
    const result = await restartCopilotRuntime({
      conversations: host, testChats: emptyRestartable(), stop: async () => {}, start: async () => {},
    });
    assert.equal(result.resumedConvWorkers, 1);
  });
}

test('warmUp({ waitForInitialization: true }) bounds post-timeout wait, releases restoration fences, and keeps isolated worker ownership', async t => {
  t.mock.timers.enable({ apis: ['setTimeout'] });
  const gate = deferred();
  const { host, log } = familyHost();
  const wedgedWorker = new ConversationWorker({
    conversationId: 'parent',
    systemPrompt: 'test',
    workspaceDir: process.cwd(),
    resumeSessionId: 'parent-session',
    sessionFactory: () => gate.promise,
    onSessionId: () => {},
    onReply: async () => {},
    log() {},
  });
  host.getOrCreateWorker = conv => {
    if (conv.id === 'parent') {
      host.workers.set('parent', { worker: wedgedWorker });
      return wedgedWorker;
    }
    log.push(`child-created:${conv.id}`);
    return { warmUp: async () => { log.push(`child-warmed:${conv.id}`); } };
  };

  const first = host.withRuntimeRestart(async () => (await host.suspendWorkersForRestart()).resume())
    .catch(err => err);
  await new Promise(resolve => setImmediate(resolve));

  // At 20s, global restoration admission times out while parent and child stay fenced.
  t.mock.timers.tick(20_000);
  await new Promise(resolve => setImmediate(resolve));
  assert.match((await first).message, /restoration timed out/);
  assert.equal(host.lifecycle.isLocked('parent'), true);
  assert.equal(host.lifecycle.isLocked('child'), true);

  // At 60s, ensureSession hits SESSION_INIT_TIMEOUT; warmUp holds the fence briefly (10s) for cleanup.
  t.mock.timers.tick(40_000);
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(host.lifecycle.isLocked('parent'), true);
  assert.equal(wedgedWorker.hasIsolatedSessionInitialization(), true);

  // At 70s (+10s bounded cleanup wait), warmUp releases the restoration fences cleanly.
  t.mock.timers.tick(10_000);
  await new Promise(resolve => setImmediate(resolve));
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(host.lifecycle.isLocked('parent'), false, 'parent fence must release after bounded warmUp wait');
  assert.equal(host.lifecycle.isLocked('child'), false, 'child fence must release after parent failure');
  assert.deepEqual(host.maintenanceSnapshot(), { global: false, restoring: [] });
  assert.equal(log.includes('child-warmed:child'), false, 'child must never warm up after failed parent');
  assert.equal(host.workers.get('parent')?.worker, wedgedWorker, 'wedged worker stays attached owning isolated initialization');
  assert.equal(wedgedWorker.isBusy(), true);
});

test('restartCopilotRuntime safely preempts timed-out restoration fences while never preempting active maintenance or non-timed-out restorations', async t => {
  t.mock.timers.enable({ apis: ['setTimeout'] });
  const parentGate = deferred();
  const { host, log } = familyHost();
  let parentAttempts = 0;
  host.getOrCreateWorker = conv => {
    const attempt = conv.id === 'parent' ? ++parentAttempts : 1;
    const fakeWorker = {
      currentSessionId: () => `${conv.id}-session`,
      shutdownAndWait: async () => {},
      warmUp: async () => {
        log.push(`warm:${conv.id}:${attempt}`);
        if (conv.id === 'parent' && attempt === 1) await parentGate.promise;
      },
    };
    host.workers.set(conv.id, { worker: fakeWorker });
    return fakeWorker;
  };

  // Start first restart; parent warmUp hangs, keeping parent and child fenced.
  const first = host.withRuntimeRestart(async () => (await host.suspendWorkersForRestart()).resume())
    .catch(err => err);
  await new Promise(resolve => setImmediate(resolve));

  // Before RESTORE_WAIT_MS (20s), restoration is NOT timed out — restartCopilotRuntime must NOT preempt it.
  await assert.rejects(
    restartCopilotRuntime({
      conversations: host,
      testChats: emptyRestartable(),
      stop: async () => { log.push('must-not-stop'); },
      start: async () => { log.push('must-not-start'); },
    }),
    /maintenance/,
  );
  assert.equal(log.includes('must-not-stop'), false);

  // At 20s, restoration times out and releases global barrier while keeping timedOut restoration fences.
  t.mock.timers.tick(20_000);
  await new Promise(resolve => setImmediate(resolve));
  assert.match((await first).message, /restoration timed out/);
  assert.equal(host.maintenanceSnapshot().restoring.every(r => r.timedOut), true);

  // Non-preempting withRuntimeRestart (e.g. setExternalToolMode) still rejects.
  await assert.rejects(host.withRuntimeRestart(async () => {}), /maintenance/);

  // Unrelated active non-restoration maintenance on another conversation still blocks restartCopilotRuntime.
  const activeOpGate = deferred();
  const activeOp = host.lifecycle.runExclusive('unrelated-chat', () => Error('busy'), () => activeOpGate.promise);
  await assert.rejects(
    restartCopilotRuntime({
      conversations: host,
      testChats: emptyRestartable(),
      stop: async () => { log.push('must-not-stop-active'); },
      start: async () => {},
    }),
    /maintenance/,
  );
  assert.equal(log.includes('must-not-stop-active'), false);
  activeOpGate.resolve();
  await activeOp;

  // If testChats rejects during barrier acquisition, conversations' timed-out restoration fences must stay intact.
  const restoringKeysBeforeAbort = host.maintenanceSnapshot().restoring.map(r => r.key).sort();
  assert.deepEqual(restoringKeysBeforeAbort, ['child', 'parent']);
  await assert.rejects(
    restartCopilotRuntime({
      conversations: host,
      testChats: {
        withRuntimeRestart: async () => { throw new Error('testChats busy'); },
        suspendWorkersForRestart: async () => { throw new Error('must not suspend'); },
      },
      stop: async () => { log.push('must-not-stop-inner-busy'); },
      start: async () => {},
    }),
    /testChats busy/,
  );
  assert.equal(log.includes('must-not-stop-inner-busy'), false);
  assert.deepEqual(
    host.maintenanceSnapshot().restoring.map(r => r.key).sort(),
    restoringKeysBeforeAbort,
    'aborted barrier acquisition must not clear conversations timed-out restoration fences',
  );
  assert.equal(host.lifecycle.isLocked('parent'), true);

  // Now restartCopilotRuntime preempts the timed-out restoration fences, stops/starts CLI, and recovers cleanly.
  let stopped = 0;
  let started = 0;
  const recovered = await restartCopilotRuntime({
    conversations: host,
    testChats: emptyRestartable(),
    stop: async () => { stopped += 1; },
    start: async () => { started += 1; },
  });
  assert.equal(stopped, 1);
  assert.equal(started, 1);
  assert.equal(recovered.convWorkers, 1);
  assert.equal(recovered.resumedConvWorkers, 1);
  assert.deepEqual(host.maintenanceSnapshot(), { global: false, restoring: [] });

  // Late settlement of preempted parentGate must NOT spawn stale child workers or corrupt maintenance state.
  const logCountBeforeLateSettle = log.length;
  parentGate.resolve();
  await new Promise(resolve => setImmediate(resolve));
  await new Promise(resolve => setImmediate(resolve));
  assert.deepEqual(host.maintenanceSnapshot(), { global: false, restoring: [] });
  assert.equal(log.length, logCountBeforeLateSettle, 'preempted stale child restoration must not warm after generation invalidation');
});

test('TestChatRegistry.restart fails fast after 60s SESSION_INIT_TIMEOUT without locking out restartCopilotRuntime', async () => {
  let now = 1_700_000_000_000;
  let scheduledDeadline = null;
  const deadlineScheduled = deferred();
  const resumeEntered = deferred();
  const resumeGate = deferred();
  const testChatId = 'tc-init-timeout';
  const worker = new ConversationWorker({
    conversationId: `test.${testChatId}`,
    resumeSessionId: 'tc-wedged-sdk',
    systemPrompt: 'test',
    controlRpcTimeoutMs: 40,
    clock: () => now,
    setTimer: (fn, delayMs) => {
      if (delayMs === 60_000) {
        scheduledDeadline = fn;
        deadlineScheduled.resolve();
      }
      return { delayMs };
    },
    clearTimer: () => {},
    clientFactory: async () => ({
      createSession: () => new Promise(() => {}),
      resumeSession: () => { resumeEntered.resolve(); return resumeGate.promise; },
      listModels: async () => [],
    }),
    onSessionId: () => {},
    onReply: async () => {},
    log: () => {},
  });

  const warm = worker.warmUp('tc-wedged-sdk').catch(err => err);
  await Promise.all([resumeEntered.promise, deadlineScheduled.promise]);
  assert.equal(typeof scheduledDeadline, 'function');
  now += 60_003;
  scheduledDeadline();
  const initErr = await warm;
  assert.equal(initErr.code, SESSION_INIT_TIMEOUT_CODE);

  const registry = Object.create(TestChatRegistry.prototype);
  registry.lifecycle = new SessionLifecycleCoordinator();
  registry.mono = { drop: () => {} };
  registry.log = () => {};
  registry.opts = {
    conversations: { getEffective: () => ({ id: 'base-conv', enabled: true }) },
    testChats: { get: () => ({ id: testChatId, baseConversationId: 'base-conv', sdkSessionId: 'tc-wedged-sdk' }) },
  };
  registry.workers = new Map([[testChatId, { worker, baseConversationId: 'base-conv' }]]);
  const resumed = [];
  registry.getOrSpawnWorker = id => ({ warmUp: async sid => { resumed.push(`${id}:${sid}`); } });

  await assert.rejects(
    registry.restart(testChatId),
    err => err instanceof TestChatLifecycleError && err.code === 'TEST_CHAT_BUSY',
  );
  assert.equal(registry.lifecycle.isLocked(testChatId), false);
  assert.equal(registry.workers.get(testChatId)?.worker, worker);

  let stopped = 0;
  const result = await restartCopilotRuntime({
    conversations: emptyRestartable(),
    testChats: registry,
    stop: async () => { stopped += 1; },
    start: async () => {},
  });
  assert.equal(stopped, 1);
  assert.equal(result.testChatWorkers, 1);
  assert.equal(result.resumedTestChatWorkers, 1);
  assert.deepEqual(resumed, [`${testChatId}:tc-wedged-sdk`]);
});

test('failedSession.disconnect() rejection (cleanupSucceeded=false) never loops waitForPendingSessionInitialization and preserves isolation', async () => {
  let now = 1_700_000_000_000;
  let scheduledDeadline = null;
  const deadlineScheduled = deferred();
  const resumeEntered = deferred();
  const resumeGate = deferred();
  const convId = 'a:conv-cleanup-failed';
  const worker = new ConversationWorker({
    conversationId: convId,
    resumeSessionId: 'cleanup-fail-sdk',
    systemPrompt: 'test',
    controlRpcTimeoutMs: 40,
    clock: () => now,
    setTimer: (fn, delayMs) => {
      if (delayMs === 60_000) {
        scheduledDeadline = fn;
        deadlineScheduled.resolve();
      }
      return { delayMs };
    },
    clearTimer: () => {},
    clientFactory: async () => ({
      createSession: () => new Promise(() => {}),
      resumeSession: () => { resumeEntered.resolve(); return resumeGate.promise; },
      listModels: async () => [],
    }),
    onSessionId: () => {},
    onReply: async () => {},
    log: () => {},
  });

  const warmPromise = worker.warmUp('cleanup-fail-sdk').catch(err => err);
  await Promise.all([resumeEntered.promise, deadlineScheduled.promise]);
  assert.equal(typeof scheduledDeadline, 'function');
  now += 60_005;
  scheduledDeadline();
  const initErr = await warmPromise;
  assert.equal(initErr.code, SESSION_INIT_TIMEOUT_CODE);

  // Resolve resumeSession late with a session whose disconnect() throws, so cleanupSucceeded=false
  // leaves worker.sessionInitialization pointing at the already-settled rejected promise.
  const disconnectCalled = deferred();
  resumeGate.resolve({
    sessionId: 'cleanup-fail-sdk',
    on: () => () => {},
    getEvents: async () => [],
    abort: async () => {},
    disconnect: async () => {
      disconnectCalled.resolve();
      throw new Error('disconnect failed during init cleanup');
    },
    send: async () => 'msg-1',
  });
  await disconnectCalled.promise;
  await new Promise(resolve => setImmediate(resolve));

  // waitForPendingSessionInitialization() must resolve promptly (no infinite microtask loop)
  // while the worker stays permanently isolated.
  await worker.waitForPendingSessionInitialization();
  assert.equal(worker.hasPendingSessionInitialization(), true);
  assert.equal(worker.hasIsolatedSessionInitialization(), true);
  assert.equal(worker.isBusy(), true);

  // Non-allowRpcTimeout suspendWorkersForRestart (e.g. setExternalToolMode) must also terminate cleanly
  // and keep the permanently isolated worker attached in host.workers.
  const host = Object.create(Orchestrator.prototype);
  host.lifecycle = new SessionLifecycleCoordinator();
  host.log = () => {};
  host.opts = {
    conversations: {
      get: id => id === convId ? { id: convId, kind: 'personal', enabled: true } : null,
      getEffective: id => id === convId ? { id: convId, kind: 'personal', enabled: true } : null,
    },
    sessions: {
      get: id => id === convId ? { mainSessionId: 'cleanup-fail-sdk' } : null,
      hasConfiguredModelChange: () => false,
    },
    pendingEvents: { depth: () => 0, clear: () => [], eventIds: () => [] },
    events: { markCanceled: () => {} },
  };
  host.threadRouteStores = { conversations: host.opts.conversations, sessions: host.opts.sessions };
  host.workers = new Map([[convId, { worker }]]);
  host.cancelMessageQueue = () => [];
  host.readActiveTurnSnapshot = () => null;
  host.captureInterruptedTurn = () => null;
  host.detachWorker = id => host.workers.delete(id);
  const resumed = [];
  host.getOrCreateWorker = conv => ({ warmUp: async sid => { resumed.push(`${conv.id}:${sid}`); } });

  await assert.rejects(
    host.withRuntimeRestart(() => host.suspendWorkersForRestart()),
    /Worker lifecycle operation failed/,
  );
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(host.workers.get(convId)?.worker, worker, 'permanently isolated worker must stay attached');
  assert.equal(host.lifecycle.hasMaintenance(), false);

  // /restart-copilot confirm still recovers cleanly by stopping and restarting the shared CLI.
  let stopped = 0;
  let started = 0;
  const recovered = await restartCopilotRuntime({
    conversations: host,
    testChats: emptyRestartable(),
    stop: async () => { stopped += 1; },
    start: async () => { started += 1; },
  });
  assert.equal(stopped, 1);
  assert.equal(started, 1);
  assert.equal(recovered.convWorkers, 1);
  assert.equal(recovered.resumedConvWorkers, 1);
  assert.deepEqual(resumed, [`${convId}:cleanup-fail-sdk`]);
});
