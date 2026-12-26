// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { test } from 'node:test';
import assert from 'node:assert/strict';

import {
  QUEUED_REACTION_TYPE,
  isKnownReactionType,
  TokenBucket,
  inboundReactionTargetFromActivity,
  QueuedReactionTracker,
} from '../dist/agent/reaction-ack.js';
import { ConversationWorker } from '../dist/agent/worker.js';
import { Orchestrator } from '../dist/agent/orchestrator.js';
import { openDb, migrate } from '../dist/db.js';
import { BotMessagesRepo } from '../dist/repo/bot-messages.js';
import { ConversationMembersRepo } from '../dist/repo/conversation-members.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { EventsRepo } from '../dist/repo/events.js';
import { PendingEventsRepo } from '../dist/repo/pending-events.js';
import { SessionsRepo } from '../dist/repo/sessions.js';
import { SchedulesRepo } from '../dist/schedule/repo.js';
import { handleActivity } from '../dist/server.js';

function chatMessage(over = {}) {
  return {
    type: 'message',
    id: 'A-chat',
    from: { id: '29:user1', role: 'user' },
    recipient: { id: '28:bot1' },
    serviceUrl: 'https://smba.trafficmanager.net/amer/',
    conversation: {
      id: '19:oneonone@thread.v2',
      conversationType: 'personal',
      tenantId: 'tenant-1',
      name: undefined,
    },
    ...over,
  };
}

function channelMessage(over = {}) {
  return {
    type: 'message',
    id: 'A-chan',
    from: { id: '29:user1', role: 'user' },
    recipient: { id: '28:bot1' },
    serviceUrl: 'https://smba.trafficmanager.net/amer/',
    conversation: {
      id: '19:chan@thread.tacv2',
      conversationType: 'channel',
      tenantId: 'tenant-1',
      name: 'General',
    },
    ...over,
  };
}

test('QUEUED_REACTION_TYPE is official Teams holdon and excluded from REACTION_CATALOG', () => {
  assert.equal(QUEUED_REACTION_TYPE, 'holdon');
  assert.ok(!isKnownReactionType(QUEUED_REACTION_TYPE));
});

test('QueuedReactionTracker: immediate ack skips holdon; queued adds holdon then swaps remove+add in order', async () => {
  const calls = [];
  let now = 0;
  let releaseHoldonAdd;
  const holdonGate = new Promise((resolve) => { releaseHoldonAdd = resolve; });
  const tracker = new QueuedReactionTracker({
    limiter: new TokenBucket(2, 2, 0),
    now: () => now,
    rnd: () => 0, // catalog[0] = 'like'
  });

  const target1 = inboundReactionTargetFromActivity(chatMessage({ id: 'msg-immediate' }));
  await tracker.ackImmediate({
    target: target1,
    send: async (instr) => { calls.push(instr); return {}; },
    getConfig: () => ({ mode: 'always', emoji: 'random' }),
  });
  assert.deepEqual(
    calls.map((c) => [c.activityId, c.op, c.reactionType]),
    [['msg-immediate', 'add', 'like']],
  );
  assert.equal(tracker.size(), 0);

  // Queued message: holdon add is still in-flight when onAdmitted fires; remove must wait for it.
  now = 1_000;
  const target2 = inboundReactionTargetFromActivity(chatMessage({ id: 'msg-queued' }));
  const addDone = tracker.markQueued({
    eventId: 'msg-queued',
    workerConversationId: 'conv-1',
    target: target2,
    send: async (instr) => {
      if (instr.op === 'add' && instr.reactionType === 'holdon') await holdonGate;
      calls.push(instr);
      return {};
    },
    getConfig: () => ({ mode: 'always', emoji: '1f440_eyes' }),
  });
  assert.equal(tracker.size(), 1);

  const admittedDone = tracker.onAdmitted('msg-queued');
  assert.equal(tracker.size(), 0);
  // Before holdon add resolves, neither remove nor normal add has been sent.
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(calls.length, 1);

  now = 2_000;
  releaseHoldonAdd();
  await Promise.all([addDone, admittedDone]);
  assert.deepEqual(
    calls.map((c) => [c.activityId, c.op, c.reactionType]),
    [
      ['msg-immediate', 'add', 'like'],
      ['msg-queued', 'add', 'holdon'],
      ['msg-queued', 'remove', 'holdon'],
      ['msg-queued', 'add', '1f440_eyes'],
    ],
  );
});

test('QueuedReactionTracker: respects mode off, chat/channel filter, and suppression without leaking entries', async () => {
  const calls = [];
  const tracker = new QueuedReactionTracker({
    limiter: new TokenBucket(10, 10, 0),
    now: () => 0,
  });
  const send = async (instr) => { calls.push(instr); return {}; };

  // mode: 'off' sends nothing and stores nothing.
  await tracker.markQueued({
    eventId: 'e-off',
    workerConversationId: 'conv-1',
    target: inboundReactionTargetFromActivity(chatMessage({ id: 'e-off' })),
    send,
    getConfig: () => ({ mode: 'off', emoji: 'like' }),
  });
  // mode: 'chat' skips channel message.
  await tracker.markQueued({
    eventId: 'e-chan',
    workerConversationId: 'conv-2',
    target: inboundReactionTargetFromActivity(channelMessage({ id: 'e-chan' })),
    send,
    getConfig: () => ({ mode: 'chat', emoji: 'like' }),
  });
  // shouldSuppress skips even when mode is 'always'.
  await tracker.markQueued({
    eventId: 'e-sup',
    workerConversationId: 'conv-3',
    target: inboundReactionTargetFromActivity(chatMessage({ id: 'e-sup' })),
    send,
    getConfig: () => ({ mode: 'always', emoji: 'like' }),
    shouldSuppress: () => true,
  });
  assert.equal(calls.length, 0);
  assert.equal(tracker.size(), 0);

  // Mode switched to 'off' mid-queue: removes placed holdon and does not add normal receipt.
  let mode = 'always';
  await tracker.markQueued({
    eventId: 'e-toggle',
    workerConversationId: 'conv-4',
    target: inboundReactionTargetFromActivity(chatMessage({ id: 'e-toggle' })),
    send,
    getConfig: () => ({ mode, emoji: 'like' }),
  });
  mode = 'off';
  await tracker.onAdmitted('e-toggle');
  assert.deepEqual(
    calls.map((c) => [c.activityId, c.op, c.reactionType]),
    [
      ['e-toggle', 'add', 'holdon'],
      ['e-toggle', 'remove', 'holdon'],
    ],
  );
});

test('QueuedReactionTracker: default bucket (0ms opener, 100ms queued, 200ms admitted) schedules remove+add without stranding holdon', async () => {
  const calls = [];
  let now = 0;
  let nextTimerId = 1;
  const timers = new Map();
  const tracker = new QueuedReactionTracker({
    limiter: new TokenBucket(2, 2, 0),
    now: () => now,
    rnd: () => 0, // catalog[0] = 'like'
    setTimer: (fn, ms) => {
      const id = nextTimerId++;
      timers.set(id, { at: now + ms, fn });
      return id;
    },
    clearTimer: (id) => { timers.delete(id); },
  });
  const send = async (instr) => { calls.push({ t: now, id: instr.activityId, op: instr.op, type: instr.reactionType }); return {}; };
  const cfg = () => ({ mode: 'always', emoji: 'like' });

  // 0 ms: opener consumes 1 token (2 -> 1).
  await tracker.ackImmediate({ target: inboundReactionTargetFromActivity(chatMessage({ id: 'm-open' })), send, getConfig: cfg });
  // 100 ms: queued consumes 1 token (1.2 -> 0.2).
  now = 100;
  await tracker.markQueued({
    eventId: 'm-q',
    workerConversationId: 'conv-1',
    target: inboundReactionTargetFromActivity(chatMessage({ id: 'm-q' })),
    send,
    getConfig: cfg,
  });
  // 200 ms: admitted with only 0.4 tokens — must retain active cleanup and schedule remove, not drop it.
  now = 200;
  const admitted = tracker.onAdmitted('m-q');
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(tracker.size(), 0);
  assert.equal(tracker.activeCount(), 1);
  assert.equal(timers.size, 1);
  assert.deepEqual(calls, [
    { t: 0, id: 'm-open', op: 'add', type: 'like' },
    { t: 100, id: 'm-q', op: 'add', type: 'holdon' },
  ]);

  // Advance clock to first timer (~500 ms -> >= 1.0 token) -> remove('holdon') executes and schedules add('like').
  const [firstId, firstTimer] = [...timers.entries()][0];
  assert.ok(firstTimer.at >= 500 && firstTimer.at <= 502, `expected ~500ms wake, got ${firstTimer.at}`);
  timers.delete(firstId);
  now = firstTimer.at;
  firstTimer.fn();
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(timers.size, 1);
  assert.deepEqual(calls.at(-1), { t: firstTimer.at, id: 'm-q', op: 'remove', type: 'holdon' });

  // Advance clock to second timer (~1000 ms -> >= 1.0 token) -> add('like') executes and clears active tracking.
  const [secondId, secondTimer] = [...timers.entries()][0];
  assert.ok(secondTimer.at >= 1000 && secondTimer.at <= 1002, `expected ~1000ms wake, got ${secondTimer.at}`);
  timers.delete(secondId);
  now = secondTimer.at;
  secondTimer.fn();
  await admitted;
  assert.equal(tracker.activeCount(), 0);
  assert.equal(timers.size, 0);
  assert.deepEqual(
    calls.map((c) => [c.id, c.op, c.type]),
    [
      ['m-open', 'add', 'like'],
      ['m-q', 'add', 'holdon'],
      ['m-q', 'remove', 'holdon'],
      ['m-q', 'add', 'like'],
    ],
  );
});

test('QueuedReactionTracker: cancel and cancelConversation remove applied/late holdon without normal ack; clear cancels pending timers', async () => {
  const calls = [];
  let now = 0;
  let nextTimerId = 1;
  const timers = new Map();
  let releaseLateAdd;
  const lateAddGate = new Promise((resolve) => { releaseLateAdd = resolve; });
  const tracker = new QueuedReactionTracker({
    limiter: new TokenBucket(10, 10, 0),
    now: () => now,
    setTimer: (fn, ms) => {
      const id = nextTimerId++;
      timers.set(id, { at: now + ms, fn });
      return id;
    },
    clearTimer: (id) => { timers.delete(id); },
  });
  const send = async (instr) => {
    if (instr.activityId === 'c2' && instr.op === 'add' && instr.reactionType === 'holdon') {
      await lateAddGate;
    }
    calls.push(instr);
    return {};
  };
  const cfg = () => ({ mode: 'always', emoji: 'like' });

  // c1: holdon already applied before cancel -> cancel must remove holdon and skip normal add.
  await tracker.markQueued({
    eventId: 'c1',
    workerConversationId: 'conv-a',
    target: inboundReactionTargetFromActivity(chatMessage({ id: 'c1' })),
    send,
    getConfig: cfg,
  });
  // c2: holdon add still in-flight when cancelConversation fires -> late add must still be cleaned up.
  const c2Add = tracker.markQueued({
    eventId: 'c2',
    workerConversationId: 'conv-a',
    target: inboundReactionTargetFromActivity(chatMessage({ id: 'c2' })),
    send,
    getConfig: cfg,
  });
  // c3: pending in another conversation when clear() runs on shutdown.
  await tracker.markQueued({
    eventId: 'c3',
    workerConversationId: 'conv-b',
    target: inboundReactionTargetFromActivity(chatMessage({ id: 'c3' })),
    send,
    getConfig: cfg,
  });
  assert.equal(tracker.size(), 3);

  await tracker.cancel(['c1']);
  assert.equal(tracker.size(), 2);
  await tracker.onAdmitted('c1');

  const convCancel = tracker.cancelConversation('conv-a');
  assert.equal(tracker.size(), 1);
  releaseLateAdd();
  await Promise.all([c2Add, convCancel]);
  await tracker.onAdmitted('c2');

  // Shutdown clear drops c3 without firing extra reactions and cancels any pending timers.
  tracker.clear();
  assert.equal(tracker.size(), 0);
  assert.equal(tracker.activeCount(), 0);
  assert.equal(timers.size, 0);
  await tracker.onAdmitted('c3');

  assert.deepEqual(
    calls.map((c) => [c.activityId, c.op, c.reactionType]),
    [
      ['c1', 'add', 'holdon'],
      ['c3', 'add', 'holdon'],
      ['c1', 'remove', 'holdon'],
      ['c2', 'add', 'holdon'],
      ['c2', 'remove', 'holdon'],
    ],
  );
});

test('QueuedReactionTracker: cancel during rate-limited onAdmitted still removes holdon and skips normal ack; clear aborts scheduled waits', async () => {
  const calls = [];
  let now = 0;
  let nextTimerId = 1;
  const timers = new Map();
  const tracker = new QueuedReactionTracker({
    limiter: new TokenBucket(2, 2, 0),
    now: () => now,
    setTimer: (fn, ms) => {
      const id = nextTimerId++;
      timers.set(id, { at: now + ms, fn });
      return id;
    },
    clearTimer: (id) => { timers.delete(id); },
  });
  const send = async (instr) => { calls.push(instr); return {}; };
  const cfg = () => ({ mode: 'always', emoji: 'like' });

  // Drain bucket with opener + queued holdon so onAdmitted must wait for token.
  await tracker.ackImmediate({ target: inboundReactionTargetFromActivity(chatMessage({ id: 'o1' })), send, getConfig: cfg });
  await tracker.markQueued({
    eventId: 'q-cancel-mid',
    workerConversationId: 'conv-1',
    target: inboundReactionTargetFromActivity(chatMessage({ id: 'q-cancel-mid' })),
    send,
    getConfig: cfg,
  });
  const admitted = tracker.onAdmitted('q-cancel-mid');
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(timers.size, 1);

  // Cancel while remove('holdon') is waiting for rate-limit refill.
  await tracker.cancel(['q-cancel-mid']);
  const [tid, tentry] = [...timers.entries()][0];
  timers.delete(tid);
  now = tentry.at;
  tentry.fn();
  await admitted;

  assert.deepEqual(
    calls.map((c) => [c.activityId, c.op, c.reactionType]),
    [
      ['o1', 'add', 'like'],
      ['q-cancel-mid', 'add', 'holdon'],
      ['q-cancel-mid', 'remove', 'holdon'],
    ],
  );
  assert.equal(tracker.activeCount(), 0);

  // Now verify clear() aborts a waiting timer and resolves onAdmitted immediately without sending.
  now = 2_000;
  await tracker.ackImmediate({ target: inboundReactionTargetFromActivity(chatMessage({ id: 'o2' })), send, getConfig: cfg });
  await tracker.markQueued({
    eventId: 'q-shutdown',
    workerConversationId: 'conv-1',
    target: inboundReactionTargetFromActivity(chatMessage({ id: 'q-shutdown' })),
    send,
    getConfig: cfg,
  });
  const admitted2 = tracker.onAdmitted('q-shutdown');
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(timers.size, 1);
  const beforeClear = calls.length;
  tracker.clear();
  await admitted2;
  assert.equal(timers.size, 0);
  assert.equal(calls.length, beforeClear);
});

test('QueuedReactionTracker: bulk cancelConversation of 9 queued messages removes all 9 holdons fairly without normal acks or leftover timers', async () => {
  const calls = [];
  let now = 0;
  let nextTimerId = 1;
  const timers = new Map();
  const tracker = new QueuedReactionTracker({
    limiter: new TokenBucket(2, 2, 0),
    now: () => now,
    setTimer: (fn, ms) => {
      const id = nextTimerId++;
      timers.set(id, { at: now + ms, fn });
      return id;
    },
    clearTimer: (id) => { timers.delete(id); },
  });
  const send = async (instr) => { calls.push({ t: now, id: instr.activityId, op: instr.op, type: instr.reactionType }); return {}; };
  const cfg = () => ({ mode: 'always', emoji: 'like' });

  // 9 queued messages added at 0..8s (1/s), each gets holdon immediately.
  for (let i = 0; i < 9; i += 1) {
    now = i * 1_000;
    const id = `bulk-${i + 1}`;
    await tracker.markQueued({
      eventId: id,
      workerConversationId: 'conv-bulk',
      target: inboundReactionTargetFromActivity(chatMessage({ id })),
      send,
      getConfig: cfg,
    });
  }
  assert.equal(tracker.size(), 9);

  // Cancel all 9 at 9s with a full default bucket and no other traffic.
  now = 9_000;
  const canceled = tracker.cancelConversation('conv-bulk');
  assert.equal(tracker.size(), 0);

  // Pump scheduled timers chronologically until all 9 removals settle.
  for (let step = 0; step < 30; step += 1) {
    await new Promise((resolve) => setImmediate(resolve));
    if (timers.size === 0) break;
    // Serialized acquisition means at most 1 refill timer is active at a time.
    assert.equal(timers.size, 1);
    const [tid, next] = [...timers.entries()].sort((a, b) => a[1].at - b[1].at)[0];
    timers.delete(tid);
    now = Math.max(now, next.at);
    next.fn();
  }
  await canceled;

  const removals = calls.filter((c) => c.op === 'remove' && c.type === 'holdon');
  const normalAdds = calls.filter((c) => c.op === 'add' && c.type !== 'holdon');
  assert.equal(removals.length, 9);
  assert.deepEqual(
    removals.map((c) => c.id),
    ['bulk-1', 'bulk-2', 'bulk-3', 'bulk-4', 'bulk-5', 'bulk-6', 'bulk-7', 'bulk-8', 'bulk-9'],
  );
  assert.equal(normalAdds.length, 0);
  assert.equal(tracker.size(), 0);
  assert.equal(tracker.activeCount(), 0);
  assert.equal(timers.size, 0);
});

test('QueuedReactionTracker: swallows send errors and skips remove when holdon add failed or was rate-limited', async () => {
  const calls = [];
  let now = 0;
  let failNext = true;
  const tracker = new QueuedReactionTracker({
    limiter: new TokenBucket(2, 2, 0),
    now: () => now,
  });

  // 1. holdon add throws -> swallowed, onAdmitted skips remove and still sends normal add.
  await assert.doesNotReject(() => tracker.markQueued({
    eventId: 'err-add',
    workerConversationId: 'conv-1',
    target: inboundReactionTargetFromActivity(chatMessage({ id: 'err-add' })),
    send: async (instr) => {
      calls.push(instr);
      if (failNext) {
        failNext = false;
        throw new Error('connector boom');
      }
      return {};
    },
    getConfig: () => ({ mode: 'always', emoji: 'like' }),
  }));
  now = 1_000;
  await assert.doesNotReject(() => tracker.onAdmitted('err-add'));
  assert.deepEqual(
    calls.map((c) => [c.activityId, c.op, c.reactionType]),
    [
      ['err-add', 'add', 'holdon'],
      ['err-add', 'add', 'like'],
    ],
  );

  // 2. remove throws -> swallowed, still attempts normal add.
  calls.length = 0;
  now = 5_000;
  await tracker.markQueued({
    eventId: 'err-rm',
    workerConversationId: 'conv-1',
    target: inboundReactionTargetFromActivity(chatMessage({ id: 'err-rm' })),
    send: async (instr) => {
      calls.push(instr);
      if (instr.op === 'remove') return { error: { code: 'SEND_FAILED', message: 'gone' } };
      return {};
    },
    getConfig: () => ({ mode: 'always', emoji: 'ok' }),
  });
  now = 6_000;
  await assert.doesNotReject(() => tracker.onAdmitted('err-rm'));
  assert.deepEqual(
    calls.map((c) => [c.activityId, c.op, c.reactionType]),
    [
      ['err-rm', 'add', 'holdon'],
      ['err-rm', 'remove', 'holdon'],
      ['err-rm', 'add', 'ok'],
    ],
  );
});

test('Orchestrator + handleActivity: guarded-participant queued mention gets holdon then swaps to normal ack; steer/immediate never flashes holdon', async (t) => {
  const db = openDb(':memory:');
  migrate(db);
  const conversations = new ConversationsRepo(db);
  const events = new EventsRepo(db);
  const botMessages = new BotMessagesRepo(db);
  const members = new ConversationMembersRepo(db);
  const pendingEvents = new PendingEventsRepo(db);
  const sessions = new SessionsRepo(db);
  const schedules = new SchedulesRepo(db);
  const ownerOid = '11111111-1111-4111-8111-111111111111';
  const otherOid = '22222222-2222-4222-8222-222222222222';
  const botId = '28:bot-test';
  const convId = '19:group-queued-ack@thread.v2';
  const serviceUrl = 'https://smba.trafficmanager.net/amer/';

  conversations.upsertOnActivity({ id: convId, kind: 'groupChat', serviceUrl, tenantId: 'tenant-1' });
  conversations.setEnabled(convId, true);
  conversations.setGuardrailReviewState(convId, 'applied');

  let sdkHandler = () => {};
  let currentMode = 'interactive';
  const fakeSession = {
    sessionId: 'sdk-queued-ack',
    sends: [],
    rpc: {
      permissions: { getMode: async () => ({ mode: 'default' }) },
      mode: {
        set: async ({ mode }) => { currentMode = mode; return { modeApplied: true, mode }; },
        get: async () => currentMode,
      },
    },
    on(cb) { sdkHandler = cb; return () => { sdkHandler = () => {}; }; },
    send(input) {
      const msg = typeof input === 'string' ? { prompt: input } : { ...input };
      this.sends.push(msg);
      return Promise.resolve(`sdk-${this.sends.length}`);
    },
    getEvents: async () => [],
    abort: async () => { sdkHandler({ type: 'session.idle', data: { aborted: true } }); },
    disconnect: async () => {},
  };

  const reactions = [];
  const relay = {
    async sendActivity() { return { messageId: 'bot-reply' }; },
    async updateActivity() { return { messageId: 'bot-reply' }; },
    async deleteActivity() { return {}; },
    async sendTyping() {},
    async reactActivity(req) { reactions.push(req); return { messageId: req.activityId }; },
  };
  const limiter = new TokenBucket(50, 50, 0);
  const orchestrator = new Orchestrator({
    conversations,
    events,
    botMessages,
    pendingEvents,
    sessions,
    schedules,
    ownerAadId: ownerOid,
    ownerUpn: 'owner@example.test',
    tenantId: 'tenant-1',
    relay,
    reactionAckMode: 'always',
    reactionAckEmoji: 'like',
    reactionLimiter: limiter,
    createWorker: (opts) => new ConversationWorker({
      ...opts,
      sessionFactory: async () => fakeSession,
    }),
    log() {},
  });
  t.after(async () => { await orchestrator.shutdown(); db.close(); });

  const sendMention = async (id, aadObjectId, name, text) => {
    await handleActivity({
      type: 'activity',
      id,
      receivedAt: new Date().toISOString(),
      activity: {
        type: 'message',
        id,
        serviceUrl,
        conversation: { id: convId, conversationType: 'groupChat', tenantId: 'tenant-1' },
        from: { id: `29:${aadObjectId}`, name, aadObjectId },
        recipient: { id: botId, name: 'Twin' },
        text: `<at>Twin</at> ${text}`,
        entities: [{ type: 'mention', text: '<at>Twin</at>', mentioned: { id: botId, name: 'Twin' } }],
      },
    }, { orchestrator, conversations, events, botMessages, members, users: { recordSeen() {} } }, ownerOid, { relay });
  };

  const settle = async () => {
    for (let i = 0; i < 10; i++) await new Promise((resolve) => setTimeout(resolve, 0));
  };

  // 1. Owner opens turn -> immediate normal ack, no holdon.
  await sendMention('m1-owner', ownerOid, 'Owner', 'start monitor');
  await settle();
  assert.deepEqual(
    reactions.map((r) => [r.activityId, r.op, r.reactionType]),
    [['m1-owner', 'add', 'like']],
  );

  // 2. Owner follow-up steers immediately -> normal ack, no holdon.
  await sendMention('m2-owner-steer', ownerOid, 'Owner', 'also check CPU');
  await settle();
  assert.deepEqual(
    reactions.map((r) => [r.activityId, r.op, r.reactionType]),
    [
      ['m1-owner', 'add', 'like'],
      ['m2-owner-steer', 'add', 'like'],
    ],
  );

  // 3. Another participant mentions Twin while Owner's turn is active -> guarded-participant queues with holdon.
  await sendMention('m3-alice-queued', otherOid, 'Alice', 'can you help me?');
  await settle();
  assert.deepEqual(
    reactions.map((r) => [r.activityId, r.op, r.reactionType]),
    [
      ['m1-owner', 'add', 'like'],
      ['m2-owner-steer', 'add', 'like'],
      ['m3-alice-queued', 'add', 'holdon'],
    ],
  );

  // 4. Turn 1 finishes -> Alice's message dequeues -> holdon removed, then normal ack added.
  sdkHandler({ type: 'session.task_complete', data: { summary: '<reply>done</reply>' } });
  sdkHandler({ type: 'session.idle', data: {} });
  await settle();
  assert.deepEqual(
    reactions.map((r) => [r.activityId, r.op, r.reactionType]),
    [
      ['m1-owner', 'add', 'like'],
      ['m2-owner-steer', 'add', 'like'],
      ['m3-alice-queued', 'add', 'holdon'],
      ['m3-alice-queued', 'remove', 'holdon'],
      ['m3-alice-queued', 'add', 'like'],
    ],
  );

  // 5. While Alice's turn is active, queue another message in sequential mode, then cancel queue -> removes holdon without adding normal ack.
  orchestrator.setGlobalMessageProcessingMode('sequential');
  await sendMention('m4-owner-seq', ownerOid, 'Owner', 'queued sequentially');
  await settle();
  assert.deepEqual(reactions.at(-1), {
    conversationId: convId,
    serviceUrl,
    tenantId: 'tenant-1',
    conversationName: undefined,
    activityId: 'm4-owner-seq',
    reactionType: 'holdon',
    op: 'add',
  });
  const countBeforeAbort = reactions.length;
  await orchestrator.abortWorkerTurn(convId);
  await settle();
  assert.deepEqual(
    reactions.slice(countBeforeAbort).map((r) => [r.activityId, r.op, r.reactionType]),
    [['m4-owner-seq', 'remove', 'holdon']],
  );
  const countAfterAbort = reactions.length;

  // 6. Native externalBusy turn (CLI background continuation) -> non-owner queued with holdon, then swapped on idle.
  orchestrator.setGlobalMessageProcessingMode('steering-guarded');
  sdkHandler({ type: 'assistant.turn_start', data: {} });
  await settle();
  await sendMention('m4b-external-busy', otherOid, 'Alice', 'during native monitor');
  await settle();
  assert.deepEqual(
    reactions.slice(countAfterAbort).map((r) => [r.activityId, r.op, r.reactionType]),
    [['m4b-external-busy', 'add', 'holdon']],
  );
  sdkHandler({ type: 'session.idle', data: {} });
  await settle();
  assert.deepEqual(
    reactions.slice(countAfterAbort).map((r) => [r.activityId, r.op, r.reactionType]),
    [
      ['m4b-external-busy', 'add', 'holdon'],
      ['m4b-external-busy', 'remove', 'holdon'],
      ['m4b-external-busy', 'add', 'like'],
    ],
  );
  // Finish Alice's turn so the conversation returns idle cleanly.
  sdkHandler({ type: 'session.task_complete', data: { summary: '<reply>done</reply>' } });
  sdkHandler({ type: 'session.idle', data: {} });
  await settle();

  // 7. Mode off -> neither immediate nor queued messages send any reactions.
  const countBeforeOff = reactions.length;
  orchestrator.setReactionAckConfig({ mode: 'off' });
  await sendMention('m5-off-open', ownerOid, 'Owner', 'turn with ack off');
  await settle();
  await sendMention('m6-off-queued', otherOid, 'Alice', 'queued with ack off');
  await settle();
  assert.equal(reactions.length, countBeforeOff);
});
