// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { ExternalToolGate, ExternalToolPolicy } from '../dist/agent/external-tool-gate.js';
import { buildDiagnoseTools } from '../dist/agent/diagnose-tools.js';
import { buildPeerTools } from '../dist/agent/peer-tools.js';
import { buildPeerV2Tools } from '../dist/agent/peer-v2-tools.js';
import { Orchestrator } from '../dist/agent/orchestrator.js';
import { ConversationWorker } from '../dist/agent/worker.js';

const OWNER = '11111111-1111-4111-8111-111111111111';
const OTHER = '22222222-2222-4222-8222-222222222222';
const PEER_BOT = '33333333-3333-4333-8333-333333333333';

test('restricted startup callbacks return before tool origin restoration completes', { timeout: 10000 }, async t => {
  const owner = { source: 'teams', actorAadId: OWNER, originEventId: 'fixture' };
  const kinds = ['extension-permission-access', 'extension-env-access'];
  for (const resume of [false, true]) {
    const sessionId = resume ? 'existing' : 'new';
    let config;
    const open = async cfg => {
      config = cfg;
      for (const kind of kinds) {
        const decision = await cfg.permissions.onRequest({ kind, extensionName: 'example' }, { sessionId });
        assert.equal(decision.kind, 'reject');
        assert.ok(decision.feedback.includes(kind));
      }
      const anonymous = await cfg.permissions.onRequest({ kind: 'custom-tool' }, { sessionId });
      assert.equal(anonymous.kind, 'reject');
      assert.match(anonymous.feedback, /TOOL_ORIGIN_UNAVAILABLE/);
      const pre = await cfg.hooks.handlers.onPreToolUse({ sessionId, toolName: 'view' });
      assert.equal(pre.permissionDecision, 'deny');
      return { sessionId, on: () => () => {}, getEvents: async () => [],
        async send() {}, async abort() {}, async disconnect() {} };
    };
    const worker = new ConversationWorker({
      conversationId: `startup-${sessionId}`, systemPrompt: 'fixture', workspaceDir: process.cwd(),
      resumeSessionId: resume ? sessionId : undefined,
      canExecuteTools: caller => caller?.actorAadId === OWNER,
      allCallersUnrestricted: () => false,
      clientFactory: async () => ({ createSession: open, resumeSession: (_id, cfg) => open(cfg) }),
      onSessionId() {}, async onReply() {}, log() {},
    });
    t.after(() => worker.shutdownAndWait());
    await worker.warmUp();
    await worker.toolGate.bind(owner, Promise.resolve('owner'));
    emitToolFrame({ observe: event => config.events.onEvent(event) }, 'owner', 'read');
    const ask = kind => config.permissions.onRequest({ kind, toolCallId: 'read' }, { sessionId });
    assert.equal((await ask('read')).kind, 'approve-once');
    for (const kind of kinds) assert.equal((await ask(kind)).kind, 'reject');
  }
  const unrestricted = new ExternalToolGate(() => true, undefined, undefined, () => true).permissionHandler();
  assert.equal((await unrestricted({ kind: kinds[0] })).kind, 'approve-once');
  assert.equal((await unrestricted({ kind: kinds[0], managedApprovalRequired: true })).kind, 'no-result');
});

test('ExternalToolPolicy defaults to secure-by-default enabled with mode=none for non-owners and peers', t => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-ext-policy-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));

  const policy = new ExternalToolPolicy(join(dir, 'external-tool-policy.json'));
  assert.equal(policy.enabled(), true);
  assert.deepEqual(policy.config(), { mode: 'none' });
  assert.equal(policy.allCallersUnrestricted(), false);

  // Owner always has tool access; non-owners and peers default to mode=none.
  assert.equal(policy.allows({ actorAadId: OWNER, source: 'teams' }, OWNER, 'builtin:bash'), true);
  assert.equal(policy.allows({ actorAadId: OTHER, source: 'teams' }, OWNER, 'builtin:bash'), false);
  assert.equal(policy.allows({ actorBotId: PEER_BOT, source: 'bot' }, OWNER, 'builtin:bash'), false);
  assert.deepEqual(policy.identity(OTHER).effective, { mode: 'none' });
  assert.deepEqual(policy.identity(`bot:${PEER_BOT}`).effective, { mode: 'none' });

  // Explicit per-identity override grants scoped access while preserving default for others.
  policy.setIdentity(OTHER, { mode: 'custom', tools: ['builtin:view'] });
  assert.equal(policy.allows({ actorAadId: OTHER, source: 'teams' }, OWNER, 'builtin:view'), true);
  assert.equal(policy.allows({ actorAadId: OTHER, source: 'teams' }, OWNER, 'builtin:bash'), false);
  assert.equal(policy.allows({ actorBotId: PEER_BOT, source: 'bot' }, OWNER, 'builtin:view'), false);
});

test('ExternalToolGate blocks high-risk local tools for non-owners under default policy and allows owner turns', async () => {
  const gate = new ExternalToolGate(
    () => false,
    undefined,
    undefined,
    () => false,
  );
  const perm = gate.permissionHandler();
  const denied = await perm({ kind: 'shell', toolCallId: 'c1', fullCommandText: 'whoami' }, { sessionId: 's1' });
  assert.equal(denied.kind, 'reject');

  const ownerGate = new ExternalToolGate(
    () => true,
    undefined,
    undefined,
    () => true,
  );
  const allowed = await ownerGate.permissionHandler()({ kind: 'shell', toolCallId: 'c2', fullCommandText: 'whoami' }, { sessionId: 's1' });
  assert.equal(allowed.kind, 'approve-once');
});

test('stale originatingMessageId mismatch against active queued/idle user.message fails closed', async t => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-ext-origin-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));

  const owner = { source: 'teams', actorAadId: OWNER, originEventId: 'owner-evt' };
  const person = { source: 'teams', actorAadId: OTHER, originEventId: 'person-evt' };

  const makeGate = () => {
    const policy = new ExternalToolPolicy(join(dir, `policy-${Math.random().toString(36).slice(2)}.json`));
    const gate = new ExternalToolGate(
      (caller, tool) => policy.allows(caller, OWNER, tool),
      undefined,
      undefined,
      () => policy.allCallersUnrestricted(),
    );
    return { policy, gate };
  };

  // Case A: Privilege-escalation inverse — earlier Owner input must NEVER be inherited by a later queued non-Owner turn.
  const { policy, gate } = makeGate();
  policy.set('none');
  await gate.bind(owner, Promise.resolve('owner-turn-0'));
  await gate.bind(person, Promise.resolve('non-owner-queued-1'));
  gate.observe({ type: 'user.message', data: { messageId: 'owner-turn-0', delivery: 'idle', content: 'Owner task' } });
  gate.observe({ type: 'session.idle', data: {} });
  gate.observe({ type: 'user.message', data: { messageId: 'non-owner-queued-1', delivery: 'queued', content: 'Non-owner task' } });
  const staleMsg = {
    type: 'assistant.message',
    data: {
      messageId: 'asst-stale-1',
      interactionId: 'int-queued-1',
      originatingMessageId: 'owner-turn-0',
      toolRequests: [{ toolCallId: 'call-stale-owner', name: 'view' }],
    },
  };
  gate.observe(staleMsg);
  gate.observe({ type: 'tool.execution_start', data: { toolCallId: 'call-stale-owner', toolName: 'view' } });
  const perm = await gate.permissionHandler()({ kind: 'read', toolCallId: 'call-stale-owner', path: 'x' }, { sessionId: 's1' });
  assert.equal(perm.kind, 'reject');
  assert.match(perm.feedback, /TOOL_ORIGIN_UNAVAILABLE/, 'stale originatingMessageId must fail closed instead of inheriting earlier Owner');
  assert.equal(await gate.assistantMessageCaller(staleMsg), undefined);

  // Case B: Unrestricted policy + schedule->Owner mismatch still fails closed (unattributed), never assumes Owner.
  const unrestrictedGate = new ExternalToolGate(() => true, undefined, undefined, () => true);
  const scheduleCaller = { source: 'schedule', originEventId: 'sched-0' };
  const ownerCaller = { source: 'teams', actorAadId: OWNER, originEventId: 'owner-1' };
  await unrestrictedGate.bind(scheduleCaller, Promise.resolve('sched-msg-0'));
  await unrestrictedGate.bind(ownerCaller, Promise.resolve('owner-msg-1'));
  unrestrictedGate.observe({ type: 'user.message', data: { messageId: 'sched-msg-0', delivery: 'idle', content: 'Schedule run' } });
  unrestrictedGate.observe({ type: 'session.idle', data: {} });
  unrestrictedGate.observe({ type: 'user.message', data: { messageId: 'owner-msg-1', delivery: 'queued', content: 'Diagnose please' } });
  let observedCaller = 'unset';
  const diagnoseProbe = unrestrictedGate.wrap({
    name: 'twin_diagnose',
    handler: () => {
      observedCaller = unrestrictedGate.caller();
      return { resultType: 'success', textResultForLlm: 'ok' };
    },
  });
  const staleScheduleMsg = {
    type: 'assistant.message',
    data: {
      messageId: 'asst-stale-2',
      interactionId: 'int-queued-2',
      originatingMessageId: 'sched-msg-0',
      toolRequests: [{ toolCallId: 'call-stale-diag', name: 'twin_diagnose' }],
    },
  };
  unrestrictedGate.observe(staleScheduleMsg);
  unrestrictedGate.observe({ type: 'tool.execution_start', data: { toolCallId: 'call-stale-diag', toolName: 'twin_diagnose' } });
  await diagnoseProbe.handler({}, { sessionId: 'sess-1', toolCallId: 'call-stale-diag' });
  assert.equal(observedCaller, null, 'mismatched origin must run unattributed (fail closed), never assuming Owner or blaming schedule');
  assert.equal(await unrestrictedGate.assistantMessageCaller(staleScheduleMsg), undefined);

  // Case C: Legitimate mid-turn steering and autopilot continuations retain the run opener's originatingMessageId.
  policy.set('none');
  gate.observe({ type: 'session.idle', data: {} });
  gate.observe({ type: 'user.message', data: { messageId: 'owner-turn-0', delivery: 'idle', content: 'Owner task' } });
  gate.observe({ type: 'user.message', data: { messageId: 'non-owner-queued-1', delivery: 'steering', content: 'Steering update' } });
  gate.observe({ type: 'user.message', data: { messageId: 'auto-cont-1', delivery: 'idle', isAutopilotContinuation: true, content: 'Continue' } });
  gate.observe({
    type: 'assistant.message',
    data: { messageId: 'asst-legit', originatingMessageId: 'owner-turn-0', toolRequests: [{ toolCallId: 'call-legit-steering', name: 'view' }] },
  });
  gate.observe({ type: 'tool.execution_start', data: { toolCallId: 'call-legit-steering', toolName: 'view' } });
  assert.equal((await gate.permissionHandler()({ kind: 'read', toolCallId: 'call-legit-steering', path: 'x' }, { sessionId: 's1' })).kind, 'approve-once');

  // Case D: Live mismatched assistant.message buffered during restore() still fails closed in assistantMessageCaller().
  const { gate: restoringGate } = makeGate();
  await restoringGate.bind(owner, Promise.resolve('owner-restore-0'));
  const snapshot = Promise.withResolvers();
  const restored = restoringGate.restore(snapshot.promise);
  const liveMismatched = {
    id: 'live-stale-1',
    type: 'assistant.message',
    data: { messageId: 'asst-restore-1', originatingMessageId: 'owner-restore-0', content: 'stale' },
  };
  restoringGate.observe(liveMismatched);
  const pendingCaller = restoringGate.assistantMessageCaller(liveMismatched);
  snapshot.resolve([
    { id: 'h1', type: 'user.message', data: { messageId: 'owner-restore-0', delivery: 'idle', content: 'Owner' } },
    { id: 'h2', type: 'session.idle', data: {} },
    { id: 'h3', type: 'user.message', data: { messageId: 'person-restore-1', delivery: 'queued', content: 'Person' } },
    // Same event.id in snapshot as liveMismatched (distinct object reference) — must still fail closed.
    { id: 'live-stale-1', type: 'assistant.message', data: { messageId: 'asst-restore-1', originatingMessageId: 'owner-restore-0', content: 'stale' } },
  ]);
  await restored;
  assert.equal(await pendingCaller, undefined, 'assistantMessageCaller must await restore() and match mismatchedOriginEventIds across object instances');

  // Case E: Provisional fusion assistant.message with stale originatingMessageId still fails closed without binding tools.
  const { gate: fusionGate } = makeGate();
  await fusionGate.bind(owner, Promise.resolve('owner-fusion-0'));
  fusionGate.observe({ type: 'user.message', data: { messageId: 'owner-fusion-0', delivery: 'idle', content: 'Owner' } });
  fusionGate.observe({ type: 'session.idle', data: {} });
  fusionGate.observe({ type: 'user.message', data: { messageId: 'person-fusion-1', delivery: 'queued', content: 'Person' } });
  const staleProvisional = {
    id: 'fusion-prov-1',
    type: 'assistant.message',
    data: {
      messageId: 'asst-fusion-1',
      originatingMessageId: 'owner-fusion-0',
      fusion: { fusionId: 'f1', phaseId: 'p1' },
      content: 'provisional',
      toolRequests: [{ toolCallId: 'call-fusion-prov', name: 'view' }],
    },
  };
  assert.equal(fusionGate.observe(staleProvisional), false, 'provisional fusion frame returns false');
  assert.equal(await fusionGate.assistantMessageCaller(staleProvisional), undefined, 'provisional fusion stale origin must fail closed');
});

function toolGateFixture(t) {
  const dir = mkdtempSync(join(tmpdir(), 'twin-ext-diag-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const policy = new ExternalToolPolicy(join(dir, 'external-tool-policy.json'));
  const gate = new ExternalToolGate(
    (caller, tool) => policy.allows(caller, OWNER, tool),
    undefined,
    undefined,
    () => policy.allCallersUnrestricted(),
  );
  return { policy, gate };
}

function emitToolFrame(target, inputId, callId, options = {}, toolName = 'view') {
  target.observe({
    type: 'assistant.message',
    ...(options.agentId ? { agentId: options.agentId } : {}),
    data: {
      messageId: `asst-${callId}`,
      originatingMessageId: inputId,
      toolRequests: [{ toolCallId: callId, name: toolName }],
    },
  });
  target.observe({
    type: 'tool.execution_start',
    ...(options.agentId ? { agentId: options.agentId } : {}),
    data: { toolCallId: callId, toolName },
  });
}

const diagOwner = { source: 'teams', actorAadId: OWNER };
const diagPerson = { source: 'teams', actorAadId: OTHER };
const diagBot = { source: 'bot', actorBotId: PEER_BOT };

test('only exact Peer coordination tools remain available to attributed restricted callers', async t => {
  const { policy, gate } = toolGateFixture(t);
  const directory = gate.wrap({ name: 'peer_network', handler: async () => 'listed' });
  emitToolFrame(gate, 'unbound', 'unbound', {}, 'peer_network');
  await assert.rejects(directory.handler({}, { toolCallId: 'unbound' }), /TOOL_ORIGIN_UNAVAILABLE/);
  for (const actor of [diagPerson, diagBot]) {
    await gate.bind(actor, Promise.resolve(actor.source));
    for (const name of ['peer_network', 'list_sessions', 'create_session', 'send_session_message']) {
      const toolCallId = `${actor.source}-${name}`;
      emitToolFrame(gate, actor.source, toolCallId, {}, name);
      const hook = await gate.hooks().onPreToolUse({ toolCallId, toolName: name, sessionId: 'session' });
      assert.notEqual(hook.permissionDecision, 'deny', name);
      const permission = await gate.permissionHandler()({ kind: 'hook', toolCallId }, { sessionId: 'session' });
      assert.equal(permission.kind, 'approve-once', name);
    }
    assert.equal(await directory.handler({}, { toolCallId: `${actor.source}-peer_network` }), 'listed');
    for (const id of [undefined, 'builtin:view', 'builtin:close_session', 'custom:create_session',
      'builtin:peer_network', 'mcp:fixture/peer_network']) assert.equal(policy.allows(actor, OWNER, id), false, id);
  }
  for (const actor of [undefined, { source: 'teams' }, { source: 'bot', actorAadId: OWNER },
    { source: 'system', actorAadId: OTHER }, { source: 'teams', actorAadId: 'invalid' }]) {
    assert.equal(policy.allows(actor, OWNER, 'custom:peer_network'), false);
  }
  policy.set('all', undefined, true);
  policy.setIdentity(`bot:${PEER_BOT}`, { mode: 'none' });
  assert.equal(policy.allows(diagBot, OWNER, 'builtin:send_session_message'), true);
  assert.equal(policy.allows(diagBot, OWNER, 'builtin:view'), false);
  assert.equal(policy.allCallersUnrestricted(), false);
});

test('Peer directories support Chat only without granting owner-only Tasks', async t => {
  const { gate } = toolGateFixture(t);
  for (const actor of [diagPerson, diagBot]) {
    await gate.bind(actor, Promise.resolve(actor.source));
    for (const build of [buildPeerTools, buildPeerV2Tools]) {
      const [definition] = build({
        conversationId: '19:fixture@thread.v2', ownerAadId: OWNER,
        actor: () => ({ source: actor.source, aadId: actor.actorAadId, botId: actor.actorBotId }),
        getMentionTargets: () => ({ peerBotsStatus: 'available', peerBots: [] }),
        relay: { listPeers: async () => ({ ok: true, peers: [] }) },
      });
      const tool = gate.wrap(definition);
      const run = async args => {
        const toolCallId = `${actor.source}-${build.name}-${args.action}`;
        emitToolFrame(gate, actor.source, toolCallId, {}, 'peer_network');
        return tool.handler(args, { toolCallId, sessionId: 'session' });
      };
      assert.equal((await run({ action: 'list' })).resultType, 'success');
      if (build === buildPeerTools) {
        for (const args of [{ action: 'start_task', targetBotId: OTHER, text: 'Test' },
          { action: 'get_task', taskId: OTHER }, { action: 'list_tasks' }, { action: 'cancel_task', taskId: OTHER }]) {
          const result = await run(args);
          assert.equal(result.resultType, 'failure');
          assert.match(result.textResultForLlm, /OWNER_REQUIRED/);
        }
      } else {
        assert.deepEqual(definition.parameters.properties.action.enum, ['list']);
      }
    }
  }
});

for (const timing of ['during-execute', 'after-execute']) {
  test(`Owner twin_diagnose authorizes synthetic task and child tools under restricted policy (${timing})`, { timeout: 10000 }, async t => {
    const { policy } = toolGateFixture(t);
    policy.set('custom', ['builtin:view']);
    assert.equal(policy.allCallersUnrestricted(), false);
    let worker, capturedCallId;
    const subagentListeners = [];
    const executeCalls = [];
    const tools = buildDiagnoseTools({
      conversationId: 'diagnose-gate',
      ownerAadId: OWNER,
      actor: () => worker?.currentSingleOriginActor(),
      sessionId: () => 'reply-provenance',
      enabled: () => true,
      diagnose: (instruction, authorize, parentToolCallId) =>
        worker.runNativeDiagnosis(instruction, authorize, parentToolCallId),
    });
    const sent = Promise.withResolvers();
    let config, wildcardListener;
    const emit = event => {
      config.events.onEvent(event);
      wildcardListener?.(event);
      if (event.type === 'subagent.started') {
        for (const cb of [...subagentListeners]) cb(event);
      }
    };
    const session = {
      sessionId: 'reply-provenance',
      getEvents: async () => [],
      on: (typeOrFn, cb) => {
        if (typeof typeOrFn === 'function') {
          wildcardListener = typeOrFn;
          return () => {};
        }
        if (typeOrFn === 'subagent.started' && cb) {
          subagentListeners.push(cb);
          return () => {
            const index = subagentListeners.indexOf(cb);
            if (index >= 0) subagentListeners.splice(index, 1);
          };
        }
        return () => {};
      },
      send: async () => { sent.resolve(); return 'owner-input'; },
      abort: async () => {},
      disconnect: async () => {},
      rpc: {
        tools: {
          getCurrentMetadata: async () => ({ tools: [{ name: 'task' }] }),
          execute: async input => {
            executeCalls.push(input);
            capturedCallId = input.toolCallId;
            const preUse = await config.hooks.handlers.onPreToolUse({
              sessionId: 'reply-provenance', toolCallId: input.toolCallId, toolName: input.name,
            });
            assert.deepEqual(preUse, {}, 'synthetic diagnosis task must pass onPreToolUse without waiting or failing');
            const perm = await config.permissions.onRequest({ kind: 'hook', toolCallId: input.toolCallId });
            assert.equal(perm.kind, 'approve-once');
            if (timing === 'during-execute') {
              emit({ type: 'subagent.started', agentId: 'diag-child', data: { toolCallId: input.toolCallId } });
            }
            return { resultType: 'success', textResultForLlm: 'Background diagnosis started' };
          },
        },
        tasks: { cancel: async () => ({ cancelled: true }), list: async () => ({ tasks: [] }) },
      },
    };
    worker = new ConversationWorker({
      conversationId: 'diagnose-gate', workspaceDir: process.cwd(), systemPrompt: 'fixture',
      canExecuteTools: (caller, tool) => policy.allows(caller, OWNER, tool),
      allCallersUnrestricted: () => policy.allCallersUnrestricted(),
      clientFactory: async () => ({ createSession: async value => { config = value; return session; } }),
      tools, onSessionId() {}, onReply: async () => {}, log() {},
    });
    t.after(() => worker.shutdownAndWait());
    worker.pushUserTurn('Diagnose this issue', { ...diagOwner, originEventId: 'owner-turn-1' });
    await sent.promise;

    emitToolFrame({ observe: emit }, 'owner-input', 'parent-diagnose', {}, 'twin_diagnose');
    assert.deepEqual(await config.hooks.handlers.onPreToolUse({
      sessionId: 'reply-provenance', toolCallId: 'parent-diagnose', toolName: 'twin_diagnose',
    }), {});
    const diagnoseTool = config.tools.definitions.find(tool => tool.name === 'twin_diagnose');
    const result = await diagnoseTool.handler(
      { instruction: 'Inspect read-only logs.' },
      { sessionId: 'reply-provenance', toolCallId: 'parent-diagnose' },
    );
    assert.equal(result.resultType, 'success', result.textResultForLlm);
    assert.equal(JSON.parse(result.textResultForLlm).status, 'running');
    assert.equal(executeCalls.length, 1);
    assert.match(capturedCallId, /^diagnose-[0-9a-f-]{36}$/);

    if (timing === 'after-execute') {
      emit({ type: 'subagent.started', agentId: 'diag-child', data: { toolCallId: capturedCallId } });
    }
    emit({ type: 'tool.execution_complete', data: { toolCallId: 'parent-diagnose', success: true } });

    // Synthetic callId is retired after linking once and cannot spawn a second child.
    emit({ type: 'subagent.started', agentId: 'second-child', data: { toolCallId: capturedCallId } });
    emitToolFrame({ observe: emit }, 'second-child-input', 'second-child-grep', { agentId: 'second-child' }, 'grep');
    assert.equal((await config.hooks.handlers.onPreToolUse({
      sessionId: 'reply-provenance', toolCallId: 'second-child-grep', toolName: 'grep', agentId: 'second-child',
    })).permissionDecision, 'deny');

    // Linked child subagent inherits Owner authority for tools outside default Custom policy (e.g. grep).
    emitToolFrame({ observe: emit }, 'child-input', 'child-grep', { agentId: 'diag-child' }, 'grep');
    assert.deepEqual(await config.hooks.handlers.onPreToolUse({
      sessionId: 'reply-provenance', toolCallId: 'child-grep', toolName: 'grep', agentId: 'diag-child',
    }), {});
    assert.equal((await config.permissions.onRequest({ kind: 'read', toolCallId: 'child-grep' })).kind, 'approve-once');

    // Non-owner input in the same session remains restricted while Owner child retains its own linkage.
    await worker.toolGate.bind(diagPerson, Promise.resolve('person-input'));
    emitToolFrame({ observe: emit }, 'person-input', 'person-grep', {}, 'grep');
    assert.equal((await config.hooks.handlers.onPreToolUse({
      sessionId: 'reply-provenance', toolCallId: 'person-grep', toolName: 'grep',
    })).permissionDecision, 'deny');

    // Child completion retires child authority cleanly.
    emit({ type: 'subagent.completed', agentId: 'diag-child', data: { toolCallId: capturedCallId } });
    emitToolFrame({ observe: emit }, 'child-input-2', 'child-after-complete', { agentId: 'diag-child' }, 'grep');
    const afterComplete = await config.hooks.handlers.onPreToolUse({
      sessionId: 'reply-provenance', toolCallId: 'child-after-complete', toolName: 'grep', agentId: 'diag-child',
    });
    assert.equal(afterComplete.permissionDecision, 'deny');
    assert.match(afterComplete.permissionDecisionReason, /TOOL_ORIGIN_UNAVAILABLE/);
    assert.equal(worker.toolGate.derivedCalls.size, 0);
  });
}

test('synthetic diagnosis registration cleans up on failure, post-start cancellation, and worker shutdown', { timeout: 10000 }, async t => {
  const { policy } = toolGateFixture(t);
  policy.set('none');

  // Case A: tools.execute failure retires the synthetic callId immediately.
  {
    let worker, capturedCallId, config;
    const sent = Promise.withResolvers();
    const tools = buildDiagnoseTools({
      conversationId: 'diag-fail', ownerAadId: OWNER,
      actor: () => worker?.currentSingleOriginActor(), sessionId: () => 'diag-fail',
      enabled: () => true,
      diagnose: (instruction, authorize, parentToolCallId) =>
        worker.runNativeDiagnosis(instruction, authorize, parentToolCallId),
    });
    const session = {
      sessionId: 'diag-fail', getEvents: async () => [], on: () => () => {},
      send: async () => { sent.resolve(); return 'owner-input'; }, abort: async () => {}, disconnect: async () => {},
      rpc: { tools: {
        getCurrentMetadata: async () => ({ tools: [{ name: 'task' }] }),
        execute: async input => {
          capturedCallId = input.toolCallId;
          return { resultType: 'failure', textResultForLlm: 'Simulated startup failure' };
        },
      } },
    };
    worker = new ConversationWorker({
      conversationId: 'diag-fail', workspaceDir: process.cwd(), systemPrompt: 'fixture',
      canExecuteTools: (caller, tool) => policy.allows(caller, OWNER, tool),
      allCallersUnrestricted: () => policy.allCallersUnrestricted(),
      clientFactory: async () => ({ createSession: async value => { config = value; return session; } }),
      tools, onSessionId() {}, onReply: async () => {}, log() {},
    });
    t.after(() => worker.shutdownAndWait());
    worker.pushUserTurn('Diagnose', { ...diagOwner, originEventId: 'fail-turn' });
    await sent.promise;
    emitToolFrame({ observe: event => config.events.onEvent(event) }, 'owner-input', 'parent-fail', {}, 'twin_diagnose');
    const diagnoseTool = config.tools.definitions.find(tool => tool.name === 'twin_diagnose');
    const result = await diagnoseTool.handler(
      { instruction: 'Inspect failure' }, { sessionId: 'diag-fail', toolCallId: 'parent-fail' },
    );
    assert.equal(result.resultType, 'failure');
    assert.equal(worker.toolGate.derivedCalls.size, 0);
    assert.match((await config.permissions.onRequest({ kind: 'hook', toolCallId: capturedCallId })).feedback, /TOOL_ORIGIN_UNAVAILABLE/);
  }

  // Case B: post-execute authorize failure revokes both synthetic callId and already-started child agent.
  {
    let worker, capturedCallId, config, allowPostAuth = true;
    const cancellations = [], subagentListeners = [];
    const sent = Promise.withResolvers();
    const emit = event => {
      config.events.onEvent(event);
      if (event.type === 'subagent.started') for (const cb of [...subagentListeners]) cb(event);
    };
    const tools = buildDiagnoseTools({
      conversationId: 'diag-cancel', ownerAadId: OWNER,
      actor: () => allowPostAuth ? worker?.currentSingleOriginActor() : undefined,
      sessionId: () => 'diag-cancel', enabled: () => true,
      diagnose: (instruction, authorize, parentToolCallId) =>
        worker.runNativeDiagnosis(instruction, authorize, parentToolCallId),
    });
    const session = {
      sessionId: 'diag-cancel', getEvents: async () => [],
      on: (typeOrFn, cb) => {
        if (typeOrFn === 'subagent.started' && cb) {
          subagentListeners.push(cb);
          return () => { const i = subagentListeners.indexOf(cb); if (i >= 0) subagentListeners.splice(i, 1); };
        }
        return () => {};
      },
      send: async () => { sent.resolve(); return 'owner-input'; }, abort: async () => {}, disconnect: async () => {},
      rpc: {
        tools: {
          getCurrentMetadata: async () => ({ tools: [{ name: 'task' }] }),
          execute: async input => {
            capturedCallId = input.toolCallId;
            emit({ type: 'subagent.started', agentId: 'aborted-child', data: { toolCallId: input.toolCallId } });
            allowPostAuth = false;
            return { resultType: 'success', textResultForLlm: 'Started' };
          },
        },
        tasks: { cancel: async input => { cancellations.push(input); return { cancelled: true }; } },
      },
    };
    worker = new ConversationWorker({
      conversationId: 'diag-cancel', workspaceDir: process.cwd(), systemPrompt: 'fixture',
      canExecuteTools: (caller, tool) => policy.allows(caller, OWNER, tool),
      allCallersUnrestricted: () => policy.allCallersUnrestricted(),
      clientFactory: async () => ({ createSession: async value => { config = value; return session; } }),
      tools, onSessionId() {}, onReply: async () => {}, log() {},
    });
    t.after(() => worker.shutdownAndWait());
    worker.pushUserTurn('Diagnose', { ...diagOwner, originEventId: 'cancel-turn' });
    await sent.promise;
    emitToolFrame({ observe: emit }, 'owner-input', 'parent-cancel', {}, 'twin_diagnose');
    const diagnoseTool = config.tools.definitions.find(tool => tool.name === 'twin_diagnose');
    const result = await diagnoseTool.handler(
      { instruction: 'Inspect cancel' }, { sessionId: 'diag-cancel', toolCallId: 'parent-cancel' },
    );
    assert.equal(result.resultType, 'failure');
    assert.deepEqual(cancellations, [{ id: 'aborted-child' }]);
    assert.equal(worker.toolGate.derivedCalls.size, 0);
    emitToolFrame({ observe: emit }, 'aborted-child-input', 'aborted-child-view', { agentId: 'aborted-child' }, 'view');
    assert.match((await config.permissions.onRequest({ kind: 'read', toolCallId: 'aborted-child-view' })).feedback, /TOOL_ORIGIN_UNAVAILABLE/);
    assert.match((await config.permissions.onRequest({ kind: 'hook', toolCallId: capturedCallId })).feedback, /TOOL_ORIGIN_UNAVAILABLE/);
  }

  // Case C: worker shutdown retires pending unlinked derived calls cleanly.
  {
    let worker, capturedCallId, config;
    const sent = Promise.withResolvers();
    const tools = buildDiagnoseTools({
      conversationId: 'diag-shutdown', ownerAadId: OWNER,
      actor: () => worker?.currentSingleOriginActor(), sessionId: () => 'diag-shutdown',
      enabled: () => true,
      diagnose: (instruction, authorize, parentToolCallId) =>
        worker.runNativeDiagnosis(instruction, authorize, parentToolCallId),
    });
    const session = {
      sessionId: 'diag-shutdown', getEvents: async () => [], on: () => () => {},
      send: async () => { sent.resolve(); return 'owner-input'; }, abort: async () => {}, disconnect: async () => {},
      rpc: { tools: {
        getCurrentMetadata: async () => ({ tools: [{ name: 'task' }] }),
        execute: async input => {
          capturedCallId = input.toolCallId;
          return { resultType: 'success', textResultForLlm: 'Started without subagent.started yet' };
        },
      } },
    };
    worker = new ConversationWorker({
      conversationId: 'diag-shutdown', workspaceDir: process.cwd(), systemPrompt: 'fixture',
      canExecuteTools: (caller, tool) => policy.allows(caller, OWNER, tool),
      allCallersUnrestricted: () => policy.allCallersUnrestricted(),
      clientFactory: async () => ({ createSession: async value => { config = value; return session; } }),
      tools, onSessionId() {}, onReply: async () => {}, log() {},
    });
    worker.pushUserTurn('Diagnose', { ...diagOwner, originEventId: 'shutdown-turn' });
    await sent.promise;
    emitToolFrame({ observe: event => config.events.onEvent(event) }, 'owner-input', 'parent-shutdown', {}, 'twin_diagnose');
    const diagnoseTool = config.tools.definitions.find(tool => tool.name === 'twin_diagnose');
    const result = await diagnoseTool.handler(
      { instruction: 'Inspect shutdown' }, { sessionId: 'diag-shutdown', toolCallId: 'parent-shutdown' },
    );
    assert.equal(result.resultType, 'success');
    assert.equal(worker.toolGate.derivedCalls.size, 1);
    await worker.shutdownAndWait();
    assert.equal(worker.toolGate.derivedCalls.size, 0);
    assert.match((await config.permissions.onRequest({ kind: 'hook', toolCallId: capturedCallId })).feedback, /TOOL_ORIGIN_UNAVAILABLE/);
  }
});

test('non-owner callers and forged synthetic registrations remain fail-closed', { timeout: 10000 }, async t => {
  const { policy, gate } = toolGateFixture(t);
  policy.set('custom', ['custom:twin_diagnose']);
  await gate.bind(diagOwner, Promise.resolve('owner-input'));
  await gate.bind(diagPerson, Promise.resolve('person-input'));
  await gate.bind(diagBot, Promise.resolve('bot-input'));

  // 1. Outside any wrapped tool context -> rejected.
  assert.throws(() => gate.registerDerivedCall('forged-outside', 'task', {
    toolCallId: 'parent-1', expectedTool: 'custom:twin_diagnose',
  }), /TOOL_ORIGIN_UNAVAILABLE/);

  // 2. Inside a different wrapped tool -> rejected.
  const otherTool = gate.wrap({ name: 'other_tool', handler: async () => {
    gate.registerDerivedCall('forged-other-tool', 'task', {
      toolCallId: 'other-call', expectedTool: 'custom:twin_diagnose',
    });
  } });
  emitToolFrame(gate, 'owner-input', 'other-call', {}, 'other_tool');
  await assert.rejects(otherTool.handler({}, { toolCallId: 'other-call' }), /TOOL_ORIGIN_UNAVAILABLE/);

  // 3. Mismatched parent toolCallId, retired parent, child agentId, and duplicate synthetic callId -> all rejected.
  const diagnoseProbe = gate.wrap({ name: 'twin_diagnose', handler: async (args, invocation) => {
    if (args.mode === 'wrong-parent') {
      gate.registerDerivedCall('forged-wrong-parent', 'task', {
        toolCallId: 'different-parent', expectedTool: 'custom:twin_diagnose',
      });
    } else if (args.mode === 'retired-parent') {
      gate.observe({ type: 'tool.execution_complete', data: { toolCallId: invocation.toolCallId, success: true } });
      gate.registerDerivedCall('forged-retired-parent', 'task', {
        toolCallId: invocation.toolCallId, expectedTool: 'custom:twin_diagnose',
      });
    } else if (args.mode === 'child-parent') {
      gate.registerDerivedCall('forged-child-parent', 'task', {
        toolCallId: invocation.toolCallId, expectedTool: 'custom:twin_diagnose',
      });
    } else if (args.mode === 'duplicate-id') {
      const finish = gate.registerDerivedCall('dup-id', 'task', {
        toolCallId: invocation.toolCallId, expectedTool: 'custom:twin_diagnose',
      });
      finish(false);
      gate.registerDerivedCall('dup-id', 'task', {
        toolCallId: invocation.toolCallId, expectedTool: 'custom:twin_diagnose',
      });
    } else if (args.mode === 'non-owner-denied-task') {
      gate.registerDerivedCall('person-task', 'task', {
        toolCallId: invocation.toolCallId, expectedTool: 'custom:twin_diagnose',
      });
    } else if (args.mode === 'hook-tool-mismatch') {
      const finish = gate.registerDerivedCall('mismatch-task', 'task', {
        toolCallId: invocation.toolCallId, expectedTool: 'custom:twin_diagnose',
      });
      const denied = await gate.hooks().onPreToolUse({
        sessionId: 's', toolCallId: 'mismatch-task', toolName: 'powershell',
      });
      finish(false);
      return denied;
    }
  } });

  emitToolFrame(gate, 'owner-input', 'p-wrong', {}, 'twin_diagnose');
  await assert.rejects(diagnoseProbe.handler({ mode: 'wrong-parent' }, { toolCallId: 'p-wrong' }), /TOOL_ORIGIN_UNAVAILABLE/);

  emitToolFrame(gate, 'owner-input', 'p-retired', {}, 'twin_diagnose');
  await assert.rejects(diagnoseProbe.handler({ mode: 'retired-parent' }, { toolCallId: 'p-retired' }), /TOOL_ORIGIN_UNAVAILABLE/);

  emitToolFrame(gate, 'owner-input', 'owner-parent-task', {}, 'task');
  gate.observe({ type: 'subagent.started', agentId: 'child-1', data: { toolCallId: 'owner-parent-task' } });
  emitToolFrame(gate, 'child-1-input', 'p-child', { agentId: 'child-1' }, 'twin_diagnose');
  await assert.rejects(diagnoseProbe.handler({ mode: 'child-parent' }, { toolCallId: 'p-child', agentId: 'child-1' }), /TOOL_ORIGIN_UNAVAILABLE/);

  emitToolFrame(gate, 'owner-input', 'p-dup', {}, 'twin_diagnose');
  await assert.rejects(diagnoseProbe.handler({ mode: 'duplicate-id' }, { toolCallId: 'p-dup' }), /TOOL_ORIGIN_UNAVAILABLE/);

  // Non-owner allowed custom:twin_diagnose by policy still cannot register builtin:task when policy denies builtin:task.
  emitToolFrame(gate, 'person-input', 'p-person', {}, 'twin_diagnose');
  await assert.rejects(diagnoseProbe.handler({ mode: 'non-owner-denied-task' }, { toolCallId: 'p-person' }), /not permitted/);

  // Hook toolName mismatch on a registered derived call fails closed.
  emitToolFrame(gate, 'owner-input', 'p-mismatch', {}, 'twin_diagnose');
  const mismatchDecision = await diagnoseProbe.handler({ mode: 'hook-tool-mismatch' }, { toolCallId: 'p-mismatch' });
  assert.equal(mismatchDecision.permissionDecision, 'deny');

  // 4. End-to-end: non-owner and bot callers invoking real buildDiagnoseTools + direct runNativeDiagnosis fail closed without invoking rpc.tools.execute.
  let worker, config, executeCount = 0;
  const sent = Promise.withResolvers();
  const realTools = buildDiagnoseTools({
    conversationId: 'diag-non-owner', ownerAadId: OWNER,
    actor: () => worker?.currentSingleOriginActor(), sessionId: () => 'diag-non-owner',
    enabled: () => true,
    diagnose: (instruction, authorize, parentToolCallId) =>
      worker.runNativeDiagnosis(instruction, authorize, parentToolCallId),
  });
  const session = {
    sessionId: 'diag-non-owner', getEvents: async () => [], on: () => () => {},
    send: async () => { sent.resolve(); return 'person-turn'; }, abort: async () => {}, disconnect: async () => {},
    rpc: { tools: {
      getCurrentMetadata: async () => ({ tools: [{ name: 'task' }] }),
      execute: async () => { executeCount++; return { resultType: 'success', textResultForLlm: 'Should never run' }; },
    } },
  };
  worker = new ConversationWorker({
    conversationId: 'diag-non-owner', workspaceDir: process.cwd(), systemPrompt: 'fixture',
    canExecuteTools: (caller, tool) => policy.allows(caller, OWNER, tool),
    allCallersUnrestricted: () => policy.allCallersUnrestricted(),
    clientFactory: async () => ({ createSession: async value => { config = value; return session; } }),
    tools: realTools, onSessionId() {}, onReply: async () => {}, log() {},
  });
  t.after(() => worker.shutdownAndWait());
  worker.pushUserTurn('Run diagnosis', { ...diagPerson, originEventId: 'person-event' });
  await sent.promise;

  // Non-owner human blocked even when custom:twin_diagnose is listed in Custom policy.
  emitToolFrame({ observe: event => config.events.onEvent(event) }, 'person-turn', 'person-diag', {}, 'twin_diagnose');
  const realDiagnoseTool = config.tools.definitions.find(tool => tool.name === 'twin_diagnose');
  const personRes = await realDiagnoseTool.handler({ instruction: 'Try diagnose' }, { sessionId: 'diag-non-owner', toolCallId: 'person-diag' });
  assert.equal(personRes.resultType, 'failure');
  assert.equal(JSON.parse(personRes.textResultForLlm).error, 'DIAGNOSIS_FAILED');

  // Verified bot also blocked.
  await worker.toolGate.bind({ ...diagBot, originEventId: 'bot-event' }, Promise.resolve('bot-turn'));
  emitToolFrame({ observe: event => config.events.onEvent(event) }, 'bot-turn', 'bot-diag', {}, 'twin_diagnose');
  const botRes = await realDiagnoseTool.handler({ instruction: 'Bot try diagnose' }, { sessionId: 'diag-non-owner', toolCallId: 'bot-diag' });
  assert.equal(botRes.resultType, 'failure');
  assert.equal(JSON.parse(botRes.textResultForLlm).error, 'DIAGNOSIS_FAILED');

  // Direct call to runNativeDiagnosis outside wrapped twin_diagnose fails closed before rpc.tools.execute.
  await assert.rejects(worker.runNativeDiagnosis('Direct forged call'), /TOOL_ORIGIN_UNAVAILABLE/);
  assert.equal(executeCount, 0);
});

test('restricted activity logs suppressed bot mentions separately from unresolved tokens', () => {
  const BOT_APP = '44444444-4444-4444-8444-444444444444';
  const THIRD = '55555555-5555-4555-8555-555555555555';
  const members = [
    { mri: '29:owner', aadOid: OWNER, displayName: 'Owner' },
    { mri: '29:requester', aadOid: OTHER, displayName: 'Requester' },
    { mri: '29:third', aadOid: THIRD, displayName: 'Other Person' },
    { mri: `28:${PEER_BOT}`, aadOid: PEER_BOT, displayName: 'Peer Bot' },
  ];
  const orchestrator = Object.create(Orchestrator.prototype);
  orchestrator.opts = {
    ownerAadId: OWNER,
    conversations: { get: () => ({ id: 'conv', kind: 'groupChat' }) },
    members: {
      listForConversation: () => members,
      getByMri: (_c, mri) => members.find(m => m.mri === mri) ?? null,
    },
    mentionCompose: { botAppId: BOT_APP, displayName: 'Test Bot' },
  };
  orchestrator.getSuggestedActionsMode = () => 'ai';
  const logs = [];
  orchestrator.log = line => logs.push(line);

  const activity = orchestrator.buildRestrictedActivity(
    'conv',
    `**Ready** @[Owner](${OWNER}) @[Requester](${OTHER}) @[Other Person](${THIRD}) @[Peer Bot](28:${PEER_BOT})`,
    ['Request owner approval'],
    { source: 'teams', actorAadId: OTHER },
  );
  assert.deepEqual(activity.entities.map(entity => entity.mentioned.id), ['29:owner', '29:requester']);
  assert.ok(
    logs.some(line => line.includes('suppressed bot @ mentions') && line.includes('reason=allow_bot_mentions_disabled') && line.includes('count=1')),
    `expected structured bot mention suppression log, got: ${logs.join('; ')}`,
  );
  assert.ok(
    !logs.some(line => line.includes('unresolved @ tokens')),
    `suppressed bot mention must not be logged as unresolved, got: ${logs.join('; ')}`,
  );
});

test('inbound Peer reply guidance stays available under restricted business-tool policies', async t => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-peer-prompt-policy-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const policy = new ExternalToolPolicy(join(dir, 'policy.json'));
  policy.set('custom', ['builtin:view'], true);

  const BOT_A = PEER_BOT;
  const BOT_B = '44444444-4444-4444-8444-444444444444';
  const conversation = { id: '19:approved@thread.v2', kind: 'groupChat', serviceUrl: 'https://smba.example' };
  const orchestrator = new Orchestrator({
    twinPeerNetworkEnabled: true,
    botAppId: BOT_B,
    ownerAadId: OWNER,
    externalToolPolicy: policy,
    conversations: { get: () => conversation, getEffective: () => conversation },
    events: { get: () => undefined },
    members: { getByMri: () => null, upsert: () => {}, listForConversation: () => [] },
    schedules: {},
  });
  const admitted = [];
  orchestrator.handle = async (event) => { admitted.push(event); return true; };

  const makePeerMessage = (messageId) => ({
    messageId,
    requestId: `req-${messageId}`,
    correlationId: `corr-${messageId}`,
    conversationId: conversation.id,
    senderBotId: BOT_A,
    targetBotId: BOT_B,
    text: 'Please answer this',
    createdAt: Date.now(),
  });

  await orchestrator.handlePeerMessage(makePeerMessage('peer-msg-custom'));
  assert.equal(admitted.length, 1);
  assert.match(admitted[0].text, /exact reply mention:/);
  assert.match(admitted[0].text, /Mention that bot explicitly only when you intend to send it a Peer message/);
  assert.doesNotMatch(admitted[0].text, /Outbound Peer bot mentions are disabled/);
  assert.match(admitted[0].text, /Please answer this/);

  policy.set('none', undefined, true);
  await orchestrator.handlePeerMessage(makePeerMessage('peer-msg-none'));
  assert.equal(admitted.length, 2);
  assert.match(admitted[1].text, /exact reply mention:/);
  assert.doesNotMatch(admitted[1].text, /Outbound Peer bot mentions are disabled/);

  policy.setIdentity(`bot:${BOT_A}`, { mode: 'all' });
  await orchestrator.handlePeerMessage(makePeerMessage('peer-msg-all'));
  assert.equal(admitted.length, 3);
  assert.match(admitted[2].text, new RegExp(`exact reply mention: @\\[Peer Twin 33333333\\]\\(28:${BOT_A}\\)`));
  assert.match(admitted[2].text, /Respond through the normal reply path/);
});
