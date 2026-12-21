// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { ExternalToolPolicy } from '../dist/agent/external-tool-gate.js';
import { openDb, migrate } from '../dist/db.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { SessionsRepo } from '../dist/repo/sessions.js';
import { EventsRepo } from '../dist/repo/events.js';
import { PendingEventsRepo } from '../dist/repo/pending-events.js';
import { SchedulesRepo } from '../dist/schedule/repo.js';
import { Orchestrator } from '../dist/agent/orchestrator.js';
import { ConversationWorker } from '../dist/agent/worker.js';

const channel = '19:team@thread.tacv2';
const parent = `${channel};messageid=1`, child = `${channel};messageid=2`;
const parentId = '11111111-1111-4111-8111-111111111111';
const childId = '22222222-2222-4222-8222-222222222222';
const otherId = '33333333-3333-4333-8333-333333333333';
const sibling = `${channel};messageid=4`, siblingId = '44444444-4444-4444-8444-444444444444';
const ownerAadId = 'dddddddd-4444-4444-8444-444444444444';

async function fixture(t, { fromParent = false, onResumeTarget, externalToolPolicy } = {}) {
  const db = openDb(':memory:');
  migrate(db);
  const conversations = new ConversationsRepo(db);
  const sessions = new SessionsRepo(db);
  const other = `${channel};messageid=3`;
  for (const [id, sessionId] of [[parent, parentId], [child, childId], [other, otherId], [sibling, siblingId]]) {
    conversations.upsertOnActivity({ id, kind: 'channel', serviceUrl: 'https://example.test/', tenantId: 'tenant' });
    sessions.upsert(id, sessionId);
  }
  conversations.markCollaborationParent(parent);
  for (const id of [child, sibling, other]) {
    conversations.bindCollaboration(id, 'aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa',
      id === other ? `${channel};messageid=5` : parent);
    conversations.setDisplayName(id, id === sibling ? 'Second task' : 'First task');
  }
  const resumed = [], sent = [], optedIn = new Set();
  const sourceId = fromParent ? parentId : childId;
  const sourceSent = Promise.withResolvers(), targetSent = Promise.withResolvers();
  let sourceConfig, targetConfig;
  const client = {
    createSession: async () => assert.fail('must not replace a saved session'),
    resumeSession: async (sessionId, config) => {
      resumed.push(sessionId);
      if (sessionId === sourceId) sourceConfig = config;
      else {
        targetConfig = config;
        onResumeTarget?.(conversations);
      }
      const policy = { enabled: false, scope: 'in-process' };
      let currentMode = 'interactive';
      return {
        sessionId,
        rpc: {
          name: { set: async () => {} },
          model: { switchTo: async () => ({ status: 'applied' }) },
          agent: { deselect: async () => {}, select: async () => {} },
          tools: { getCurrentMetadata: async () => ({ tools: [] }) },
          mode: {
            get: async () => currentMode,
            set: async ({ mode }) => {
              currentMode = mode;
              return { mode, modeApplied: true };
            },
          },
          permissions: { getMode: async () => ({ mode: 'autopilot' }), setMode: async () => {} },
          management: {
            list: async () => ({ sessions: [...optedIn].filter(id => id !== sessionId)
              .map(id => ({ sessionId: id, name: 'Live task', state: 'idle' })) }),
            configure: async req => {
              if (req.enabled) optedIn.add(sessionId);
              if (req.enabled !== undefined) policy.message = req.enabled;
              Object.assign(policy, req, req.tools);
              return { ...policy };
            },
            message: async req => {
              assert.ok(optedIn.has(req.targetSessionId), 'target must opt in before delivery');
              sent.push(req.targetSessionId);
              return { accepted: true };
            },
          },
        },
        setSessionCreationHandler: async () => {}, setModel: async () => {},
        on: () => () => {}, getEvents: async () => [],
        send: async input => {
          (sessionId === sourceId ? sourceSent : targetSent).resolve(input);
          return 'message';
        },
        abort: async () => {}, disconnect: async () => {},
      };
    },
  };
  const host = new Orchestrator({
    botAppId: 'bbbbbbbb-bbbb-4bbb-8bbb-bbbbbbbbbbbb', ownerAadId, externalToolPolicy,
    twinPeerNetworkEnabled: true, twinPeerV2Enabled: true, conversations, sessions,
    events: new EventsRepo(db), pendingEvents: new PendingEventsRepo(db), schedules: new SchedulesRepo(db),
    createWorker: opts => new ConversationWorker({ ...opts, clientFactory: async () => client }),
  });
  t.after(async () => { await host.shutdown(); db.close(); });
  const source = host.getOrCreateWorker(conversations.getEffective(fromParent ? parent : child));
  await source.warmUp(sourceId);
  const tool = name => sourceConfig.tools.definitions.find(def => def.name === name);
  const send = id => tool('send_session_message').handler({ session_id: id, message: 'report' },
    { sessionId: sourceId, toolCallId: id, signal: new AbortController().signal });
  const list = async (args = {}) => (await tool('list_sessions').handler(args,
    { sessionId: sourceId, toolCallId: 'list' })).sessions;
  return { send, list, resumed, sent, sessions, conversations, host, source, sourceConfig, sourceSent, targetSent,
    get targetConfig() { return targetConfig; } };
}

test('a resumed child wakes only its saved parent before reporting', async t => {
  const f = await fixture(t);
  await assert.rejects(f.send(otherId), /outside this conversation/);
  assert.deepEqual(f.resumed, [childId]);
  assert.equal((await f.send(parentId)).accepted, true);
  assert.deepEqual(f.resumed, [childId, parentId]);
  assert.deepEqual(f.sent, [parentId]);
});

test('a failed parent resume neither replaces the session nor sends the report', async t => {
  const f = await fixture(t, { onResumeTarget: () => { throw new Error('Session not found'); } });
  await assert.rejects(f.send(parentId), /Session not found/);
  assert.equal(f.sessions.get(parent).mainSessionId, parentId);
  assert.deepEqual(f.sent, []);
});

test('disabling the channel during parent resume prevents delivery', async t => {
  const f = await fixture(t, { onResumeTarget: conversations => conversations.setEnabled(channel, false) });
  await assert.rejects(f.send(parentId), /parent changed/);
  assert.deepEqual(f.sent, []);
});

test('a parent lists only its saved children without waking them, then prefers live entries', async t => {
  const f = await fixture(t, { fromParent: true });
  f.conversations.setWorkspaceDir(channel, process.cwd());
  const cold = await f.list({ cwd: process.cwd() });
  assert.deepEqual(cold.map(s => s.sessionId).sort(), [childId, siblingId]);
  assert.ok(cold.every(s => s.state === 'cold' && s.parentSessionId === parentId && s.cwd === process.cwd()));
  assert.deepEqual(await f.list({ cwd: join(process.cwd(), 'another') }), []);
  await assert.rejects(f.send(otherId), /outside this conversation/);
  assert.deepEqual(f.resumed, [parentId]);
  assert.equal((await f.send(childId)).accepted, true);
  const mixed = await f.list();
  assert.deepEqual(mixed.map(s => s.sessionId).sort(), [childId, siblingId]);
  assert.equal(mixed.find(s => s.sessionId === childId).name, 'Live task');
  assert.equal((await f.send('Second task')).sessionId, siblingId);
  assert.deepEqual(f.sent, [childId, siblingId]);
  assert.deepEqual(f.resumed, [parentId, childId, siblingId]);
});

test('ambiguous saved names and failed resumes never create or message a replacement', async t => {
  const f = await fixture(t, { fromParent: true, onResumeTarget: () => { throw new Error('Session not found'); } });
  f.conversations.setDisplayName(sibling, 'First task');
  await assert.rejects(f.send('First task'), /ambiguous/);
  assert.deepEqual(f.resumed, [parentId]);
  await assert.rejects(f.send(childId), /Session not found/);
  assert.equal(f.sessions.get(child).mainSessionId, childId);
  assert.deepEqual(f.sent, []);
});

test('a channel disabled before or during resume cannot receive a follow-up', async t => {
  const f = await fixture(t, { fromParent: true, onResumeTarget: conversations => conversations.setEnabled(channel, false) });
  f.conversations.setEnabled(channel, false);
  assert.deepEqual(await f.list(), []);
  await assert.rejects(f.send(childId), /child is unavailable/);
  assert.deepEqual(f.resumed, [parentId]);
  f.conversations.setEnabled(channel, true);
  await assert.rejects(f.send(childId), /child changed/);
  assert.deepEqual(f.sent, []);
});

test('a parent that becomes a child during resume loses access to its saved targets', async t => {
  const f = await fixture(t, {
    fromParent: true,
    onResumeTarget: conversations => conversations.bindCollaboration(parent, 'cccccccc-cccc-4ccc-8ccc-cccccccccccc'),
  });
  await assert.rejects(f.send(childId), /child changed/);
  assert.ok(!(await f.list()).some(session => session.sessionId === siblingId));
  assert.deepEqual(f.sent, []);
});

async function followUpPermission(t, actorAadId) {
  const dir = mkdtempSync(join(tmpdir(), 'peer-resume-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const externalToolPolicy = new ExternalToolPolicy(join(dir, 'policy.json'));
  const f = await fixture(t, { fromParent: true, externalToolPolicy });
  f.host.displayBoundSessionMessage = async () => {};
  f.host.opts.events.append({ id: 'turn', conversationId: parent, source: 'teams', actorKind: 'user',
    kind: 'message', text: 'Follow up', raw: {} });
  f.source.pushUserTurn('Follow up', { source: 'teams', actorAadId, originEventId: 'turn' });
  await f.sourceSent.promise;
  await new Promise(resolve => setImmediate(resolve));
  f.sourceConfig.events.onEvent({ type: 'assistant.message', data: { originatingMessageId: 'message',
    toolRequests: [{ toolCallId: childId, name: 'send_session_message' }] } });
  f.sourceConfig.events.onEvent({ type: 'tool.execution_start',
    data: { toolCallId: childId, toolName: 'send_session_message' } });
  assert.equal((await f.send(childId)).accepted, true);
  assert.match((await f.targetSent.promise).prompt, /report/);
  await new Promise(resolve => setImmediate(resolve));
  f.targetConfig.events.onEvent({ type: 'assistant.message', data: { originatingMessageId: 'message',
    toolRequests: [{ toolCallId: 'read', name: 'view' }] } });
  f.targetConfig.events.onEvent({ type: 'tool.execution_start', data: { toolCallId: 'read', toolName: 'view' } });
  const permission = await f.targetConfig.permissions.onRequest({ kind: 'read', toolCallId: 'read', path: 'example' });
  assert.deepEqual(f.resumed, [parentId, childId]);
  assert.deepEqual(f.sent, []);
  return permission.kind;
}

test('an owner follow-up resumes the child with owner permissions', { timeout: 10_000 }, async t => {
  assert.equal(await followUpPermission(t, ownerAadId), 'approve-once');
});

test('a Chat only follow-up reaches its child without granting read access', { timeout: 10_000 }, async t => {
  assert.equal(await followUpPermission(t, otherId), 'reject');
});

test('idle Peer 2.0 parent and child workers evict past maxLoadedWorkers and still cold-wake bidirectionally', async t => {
  const f = await fixture(t, { fromParent: true });
  // Wake the child too so both parent and child workers are loaded.
  assert.equal((await f.send(childId)).accepted, true);
  assert.equal(f.host.workers.size, 2);

  f.host.setIdleWorkerEvictionConfig({ enabled: true, maxLoadedWorkers: 1 });

  // Pending event on the child blocks eviction of both child (pending-events) and parent (peer-collaboration-active).
  f.host.opts.events.append({
    id: 'pending-child-ev', conversationId: child, source: 'teams', actorKind: 'user',
    kind: 'message', text: 'Working', raw: {},
  });
  f.host.opts.pendingEvents.enqueue('pending-child-ev', child);
  const blocked = await f.host.evictIdleWorkers(Date.now() + 10 * 60_000);
  assert.equal(blocked.evicted.length, 0);
  assert.equal(blocked.skippedByReason['pending-events'], 1);
  assert.equal(blocked.skippedByReason['peer-collaboration-active'], 1);
  assert.equal(f.host.workers.size, 2);

  // Clear pending event -> oldest idle Peer 2.0 worker evicts cleanly down to cap=1.
  f.host.opts.pendingEvents.deleteByIds(['pending-child-ev']);
  const sweep = await f.host.evictIdleWorkers(Date.now() + 10 * 60_000);
  assert.equal(sweep.evicted.length, 1);
  assert.equal(f.host.workers.size, 1);

  // Cold-wake works cleanly after eviction: wake the evicted worker via a new send.
  const evictedId = sweep.evicted[0].conversationId;
  if (evictedId === child) {
    assert.equal((await f.send(childId)).accepted, true);
  } else {
    const wokeParent = f.host.getOrCreateWorker(f.conversations.getEffective(parent));
    await wokeParent.warmUp(parentId);
  }
  assert.equal(f.host.workers.size, 2);
});

test('withPeerSessionMessageOp resolves target before acquiring ref-count so sessions.listAll() errors do not leak', async t => {
  const f = await fixture(t, { fromParent: true });
  // Load a second worker so cap=1 requires evicting the older parent worker.
  const siblingWorker = f.host.getOrCreateWorker(f.conversations.getEffective(sibling));
  await siblingWorker.warmUp(siblingId);
  assert.equal(f.host.workers.size, 2);
  f.host.setIdleWorkerEvictionConfig({ enabled: true, maxLoadedWorkers: 1 });

  const origListAll = f.sessions.listAll.bind(f.sessions);
  let calls = 0;
  f.sessions.listAll = () => {
    calls += 1;
    // Call 1 is isAllowedTarget(); call 2 is withPeerSessionMessageOp().
    if (calls === 2) throw new Error('sqlite listAll boom');
    return origListAll();
  };
  try {
    await assert.rejects(f.send(childId), /sqlite listAll boom/);
    assert.equal(calls, 2);
  } finally {
    f.sessions.listAll = origListAll;
  }

  // No leaked activePeerCollaborationOps ref-count -> idle parent (oldest) evicts cleanly.
  const sweep = await f.host.evictIdleWorkers(Date.now() + 10 * 60_000);
  assert.equal(sweep.evicted.length, 1);
  assert.equal(sweep.evicted[0].conversationId, parent);
  assert.deepEqual(sweep.skippedByReason, {});
});
