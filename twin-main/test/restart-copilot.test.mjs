import test from 'node:test';
import assert from 'node:assert/strict';
import { restartCopilotRuntime } from '../dist/agent/restart-copilot.js';
import { SessionLifecycleCoordinator } from '../dist/agent/session-lifecycle.js';
import { Orchestrator } from '../dist/agent/orchestrator.js';
import { ConversationWorker, SESSION_INIT_TIMEOUT_CODE } from '../dist/agent/worker.js';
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

test('restartCopilotRuntime proceeds to CLI stop/start when a worker settles with 60s SESSION_INIT_TIMEOUT during shutdown', async () => {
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

test('ConversationWorker.shutdownAndWait strictly rejects SESSION_INIT_TIMEOUT when allowRpcTimeout is false', async () => {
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
