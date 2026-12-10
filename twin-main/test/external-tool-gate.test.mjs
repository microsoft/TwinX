import assert from 'node:assert/strict';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { ExternalToolGate, ExternalToolPolicy } from '../dist/agent/external-tool-gate.js';

const OWNER = '11111111-1111-4111-8111-111111111111';
const OTHER = '22222222-2222-4222-8222-222222222222';
const PEER_BOT = '33333333-3333-4333-8333-333333333333';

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
