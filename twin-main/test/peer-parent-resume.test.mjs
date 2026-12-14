import test from 'node:test';
import assert from 'node:assert/strict';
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

async function fixture(t, onResumeParent) {
  const db = openDb(':memory:');
  migrate(db);
  const conversations = new ConversationsRepo(db);
  const sessions = new SessionsRepo(db);
  for (const [id, sessionId] of [[parent, parentId], [child, childId], [`${channel};messageid=3`, otherId]]) {
    conversations.upsertOnActivity({ id, kind: 'channel', serviceUrl: 'https://example.test/', tenantId: 'tenant' });
    sessions.upsert(id, sessionId);
  }
  conversations.markCollaborationParent(parent);
  conversations.bindCollaboration(child, 'aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa', parent);
  const resumed = [], sent = [], optedIn = new Set();
  let tool;
  const client = {
    createSession: async () => assert.fail('must not replace a saved session'),
    resumeSession: async (sessionId, config) => {
      resumed.push(sessionId);
      if (sessionId === childId) tool = config.tools.definitions.find(def => def.name === 'send_session_message');
      if (sessionId === parentId) onResumeParent?.(conversations);
      const policy = { enabled: false, scope: 'in-process' };
      return {
        sessionId,
        rpc: {
          name: { set: async () => {} },
          agent: { deselect: async () => {}, select: async () => {} },
          tools: { getCurrentMetadata: async () => ({ tools: [] }) },
          mode: { get: async () => 'autopilot', set: async ({ mode }) => ({ mode, modeApplied: true }) },
          permissions: { getMode: async () => ({ mode: 'autopilot' }), setMode: async () => {} },
          management: {
            configure: async req => {
              if (req.enabled) optedIn.add(sessionId);
              if (req.enabled !== undefined) policy.message = req.enabled;
              Object.assign(policy, req, req.tools);
              return { ...policy };
            },
            message: async req => {
              assert.ok(optedIn.has(req.targetSessionId), 'parent must opt in before delivery');
              sent.push(req.targetSessionId);
              return { accepted: true };
            },
          },
        },
        setSessionCreationHandler: async () => {}, setModel: async () => {},
        on: () => () => {}, getEvents: async () => [], send: async () => 'message',
        abort: async () => {}, disconnect: async () => {},
      };
    },
  };
  const host = new Orchestrator({
    botAppId: 'bbbbbbbb-bbbb-4bbb-8bbb-bbbbbbbbbbbb', ownerAadId: 'owner',
    twinPeerNetworkEnabled: true, twinPeerV2Enabled: true, conversations, sessions,
    events: new EventsRepo(db), pendingEvents: new PendingEventsRepo(db), schedules: new SchedulesRepo(db),
    createWorker: opts => new ConversationWorker({ ...opts, clientFactory: async () => client }),
  });
  t.after(async () => { await host.shutdown(); db.close(); });
  await host.getOrCreateWorker(conversations.getEffective(child)).warmUp(childId);
  const send = id => tool.handler({ session_id: id, message: 'report' }, { sessionId: childId, toolCallId: id });
  return { send, resumed, sent, sessions };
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
  const f = await fixture(t, () => { throw new Error('Session not found'); });
  await assert.rejects(f.send(parentId), /Session not found/);
  assert.equal(f.sessions.get(parent).mainSessionId, parentId);
  assert.deepEqual(f.sent, []);
});

test('disabling the channel during parent resume prevents delivery', async t => {
  const f = await fixture(t, conversations => conversations.setEnabled(channel, false));
  await assert.rejects(f.send(parentId), /parent changed/);
  assert.deepEqual(f.sent, []);
});
