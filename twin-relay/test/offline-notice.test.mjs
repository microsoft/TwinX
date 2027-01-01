// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Headless tests for the relay-side "bot offline" reply (offline-notice.ts).
//
// Dependency-free: Node's built-in test runner against the COMPILED output in
// dist/. No Azure / AAD / live connector — a fake adapter + repo stand in, and
// the shared in-memory `state` singleton is seeded directly. Run with
// `npm test` (which builds first) or, after a build, `node --test test/`.
//
// The notice fires from the INBOUND path (teams.ts) the moment an activity is
// buffered because the bot is offline; notifyOfflineIfMessage takes the raw
// inbound activity. Covers:
//   - durable default copy, auto-retry window, divider, link
//   - a user message while the bot is offline -> exactly one send, correct body
//   - a custom admin reply is used by that same shared send path
//   - a conversationUpdate (non-message) -> no send
//   - the bot being online -> no send
//   - two messages in one conversation -> a single send (per bot+conv dedup)
//   - same conversation, two different bots -> both send (dedup is bot-scoped)
//   - a failed send does not consume the cooldown (a later message retries)
//   - the laptop reconnecting mid-send -> no stale notice posted
//   - a message with only an attachment (no text) -> sends
//   - an empty message (blank text, no attachment) -> no send
//   - no cached ConversationReference -> no send (can't address the chat)

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { setImmediate as flush } from 'node:timers/promises';
import {
  DEFAULT_BOT_OFFLINE_AUTO_REPLY,
  RECONNECT_GRACE_MS,
  defaultBotOfflineAutoReply,
  formatOfflineNoticeDelivered,
  renderOfflineAutoReply,
  notifyOfflineIfMessage,
  reconcileOfflineNoticeOnDelivery,
  invalidateOfflineNoticeOnLoss,
  _resetOfflineNoticeCooldown,
} from '../dist/relay/offline-notice.js';
import { bufferActivity } from '../dist/relay/activity-delivery.js';
import { BUFFER_TTL_MS, MAX_BUFFERED_ACTIVITIES, getBotBuffer, getBotState, state } from '../dist/relay/state.js';
import { refCacheKey } from '../dist/relay/refs-store.js';

function fakeAdapter(record) {
  record.updated ??= [];
  return {
    continueConversation: async (botAppId, ref, cb) => {
      record.calls.push({ botAppId, ref });
      await cb({
        sendActivity: async (act) => {
          record.sent.push(act);
          return { id: `msg-${record.sent.length}` };
        },
        updateActivity: async (act) => {
          record.updated.push(act);
          return { id: act.id };
        },
      });
    },
  };
}

// Adapter whose sendActivity resolves WITHOUT an id — mimics the SDK swallowing a
// throw in onTurnError (teams-delivery landmine #4): a silent failure.
function silentFailAdapter(record) {
  return {
    continueConversation: async (botAppId, ref, cb) => {
      record.calls.push({ botAppId, ref });
      await cb({
        sendActivity: async (act) => {
          record.sent.push(act);
          return {};
        },
      });
    },
  };
}

// Adapter that flips the bot ONLINE just before invoking the callback — mimics
// the laptop reconnecting between gate 2 and the actual send.
function reconnectingAdapter(botAppId, record) {
  return {
    continueConversation: async (id, ref, cb) => {
      record.calls.push({ botAppId: id, ref });
      getBotState(botAppId).socket = { connected: true };
      await cb({
        sendActivity: async (act) => {
          record.sent.push(act);
          return { id: 'should-not-happen' };
        },
      });
    },
  };
}

function layerOf(botAppId, adapter) {
  return { adapters: new Map([[botAppId, adapter]]) };
}

function fakeLayer(botAppId, record) {
  return layerOf(botAppId, fakeAdapter(record));
}

function fakeRepo(displayName) {
  return { getByBotAppId: (id) => ({ botAppId: id, displayName }) };
}

// The raw inbound Bot Framework activity, as notifyOfflineIfMessage receives it.
function messageActivity(convId, text = 'hello', extra = {}) {
  return { type: 'message', text, conversation: { id: convId }, ...extra };
}

function seedRef(botAppId, convId) {
  state.conversationRefs.set(refCacheKey(botAppId, convId), {
    conversation: { id: convId, name: 'Chat', conversationType: 'personal' },
    serviceUrl: 'https://smba.example',
    agent: { id: 'bot-x' },
  });
}

function setOffline(botAppId) {
  getBotState(botAppId).socket = null;
}

function setOnline(botAppId) {
  getBotState(botAppId).socket = { connected: true };
}

test('offline default preserves clean copy without Powered by or shortlink footer', () => {
  assert.match(DEFAULT_BOT_OFFLINE_AUTO_REPLY, /\{\{twinName\}\}/);
  assert.match(DEFAULT_BOT_OFFLINE_AUTO_REPLY, /offline/i, 'says offline');
  assert.match(DEFAULT_BOT_OFFLINE_AUTO_REPLY, /wasn't delivered/i, 'says not delivered');
  assert.match(DEFAULT_BOT_OFFLINE_AUTO_REPLY, /auto-retry/i, 'mentions auto-retry');
  assert.match(DEFAULT_BOT_OFFLINE_AUTO_REPLY, /10 minutes/, 'advertises the 10-minute window (default BUFFER_TTL_MS)');
  assert.doesNotMatch(DEFAULT_BOT_OFFLINE_AUTO_REPLY, /aka\.ms\/twinbot|Powered by/, 'no internal shortlink or branding footer');
  assert.match(renderOfflineAutoReply(DEFAULT_BOT_OFFLINE_AUTO_REPLY, "Alice's Twin"), /\*\*Alice's Twin\*\*/);

  const withShortlinkEnv = defaultBotOfflineAutoReply({ TWIN_PORTAL_SHORTLINK: 'https://twin.contoso.example/' });
  assert.equal(withShortlinkEnv, DEFAULT_BOT_OFFLINE_AUTO_REPLY, 'never appends Powered by footer');
});

test('offline variable replaces one occurrence safely and leaves unknown or repeated placeholders literal', () => {
  assert.equal(renderOfflineAutoReply('Hi {{twinName}} / {{twinName}} / {{other}}', '$& <b>'), 'Hi $& <b> / {{twinName}} / {{other}}');
});

test('notifyOfflineIfMessage: user message + offline bot -> one send with correct body', async () => {
  _resetOfflineNoticeCooldown();
  const botAppId = 'bot-off-1';
  const convId = '19:conv-a@thread.v2';
  setOffline(botAppId);
  seedRef(botAppId, convId);
  const record = { calls: [], sent: [] };
  await notifyOfflineIfMessage(() => fakeLayer(botAppId, record), fakeRepo("Alice's Twin"), botAppId, messageActivity(convId));
  assert.equal(record.sent.length, 1, 'exactly one reply sent');
  assert.equal(record.calls[0].botAppId, botAppId, 'continueConversation signed with the bot');
  assert.equal(record.sent[0].type, 'message');
  assert.match(record.sent[0].text, /Alice's Twin/);
  assert.match(record.sent[0].text, /auto-retry/i);
});

test('notifyOfflineIfMessage: uses the admin-managed reply in the shared send path', async () => {
  _resetOfflineNoticeCooldown();
  const botAppId = 'bot-off-custom';
  const convId = '19:conv-custom@thread.v2';
  const custom = '{{twinName}} is away.\nPlease try again later.';
  setOffline(botAppId);
  seedRef(botAppId, convId);
  const record = { calls: [], sent: [] };

  await notifyOfflineIfMessage(
    () => fakeLayer(botAppId, record),
    fakeRepo('Named Twin'),
    botAppId,
    messageActivity(convId),
    async () => custom,
  );

  assert.equal(record.sent.length, 1);
  assert.equal(record.sent[0].text, 'Named Twin is away.\nPlease try again later.');
});

test('notifyOfflineIfMessage: conversationUpdate is ignored', async () => {
  _resetOfflineNoticeCooldown();
  const botAppId = 'bot-off-2';
  const convId = '19:conv-b@thread.v2';
  setOffline(botAppId);
  seedRef(botAppId, convId);
  const record = { calls: [], sent: [] };
  const activity = { type: 'conversationUpdate', conversation: { id: convId }, membersAdded: [{ id: botAppId }] };
  await notifyOfflineIfMessage(() => fakeLayer(botAppId, record), fakeRepo('T'), botAppId, activity);
  assert.equal(record.sent.length, 0);
});

test('notifyOfflineIfMessage: online bot -> no send', async () => {
  _resetOfflineNoticeCooldown();
  const botAppId = 'bot-on-1';
  const convId = '19:conv-c@thread.v2';
  setOnline(botAppId);
  seedRef(botAppId, convId);
  const record = { calls: [], sent: [] };
  await notifyOfflineIfMessage(() => fakeLayer(botAppId, record), fakeRepo('T'), botAppId, messageActivity(convId));
  assert.equal(record.sent.length, 0);
});

test('notifyOfflineIfMessage: two messages in one conversation -> single send (dedup)', async () => {
  _resetOfflineNoticeCooldown();
  const botAppId = 'bot-off-3';
  const convId = '19:conv-d@thread.v2';
  setOffline(botAppId);
  seedRef(botAppId, convId);
  const record = { calls: [], sent: [] };
  const getLayer = () => fakeLayer(botAppId, record);
  await notifyOfflineIfMessage(getLayer, fakeRepo('T'), botAppId, messageActivity(convId, 'first'));
  await notifyOfflineIfMessage(getLayer, fakeRepo('T'), botAppId, messageActivity(convId, 'second'));
  assert.equal(record.sent.length, 1, 'burst collapses to one reply');
});

test('notifyOfflineIfMessage: same conversation, two different bots -> both send', async () => {
  _resetOfflineNoticeCooldown();
  const convId = '19:shared-conv@thread.v2';
  const botA = 'bot-A';
  const botB = 'bot-B';
  setOffline(botA);
  setOffline(botB);
  seedRef(botA, convId);
  seedRef(botB, convId);
  const recA = { calls: [], sent: [] };
  const recB = { calls: [], sent: [] };
  await notifyOfflineIfMessage(() => fakeLayer(botA, recA), fakeRepo('Twin A'), botA, messageActivity(convId));
  await notifyOfflineIfMessage(() => fakeLayer(botB, recB), fakeRepo('Twin B'), botB, messageActivity(convId));
  assert.equal(recA.sent.length, 1, 'bot A warns');
  assert.equal(recB.sent.length, 1, 'bot B is NOT suppressed by A (cooldown is per bot+conv)');
});

test('notifyOfflineIfMessage: a failed send does not consume the cooldown (retry works)', async () => {
  _resetOfflineNoticeCooldown();
  const botAppId = 'bot-off-fail';
  const convId = '19:conv-fail@thread.v2';
  setOffline(botAppId);
  seedRef(botAppId, convId);
  const failRec = { calls: [], sent: [] };
  await notifyOfflineIfMessage(() => layerOf(botAppId, silentFailAdapter(failRec)), fakeRepo('T'), botAppId, messageActivity(convId));
  assert.equal(failRec.sent.length, 1, 'first attempt tried to send');
  const okRec = { calls: [], sent: [] };
  await notifyOfflineIfMessage(() => layerOf(botAppId, fakeAdapter(okRec)), fakeRepo('T'), botAppId, messageActivity(convId));
  assert.equal(okRec.sent.length, 1, 'retry not blocked by a failed attempt');
});

test('notifyOfflineIfMessage: laptop reconnects mid-send -> no notice posted', async () => {
  _resetOfflineNoticeCooldown();
  const botAppId = 'bot-reconnect';
  const convId = '19:conv-reconn@thread.v2';
  setOffline(botAppId);
  seedRef(botAppId, convId);
  const record = { calls: [], sent: [] };
  await notifyOfflineIfMessage(() => layerOf(botAppId, reconnectingAdapter(botAppId, record)), fakeRepo('T'), botAppId, messageActivity(convId));
  assert.equal(record.calls.length, 1, 'continueConversation was entered');
  assert.equal(record.sent.length, 0, 'but no message posted once the bot came back');
});

test('notifyOfflineIfMessage: attachment-only message -> sends', async () => {
  _resetOfflineNoticeCooldown();
  const botAppId = 'bot-off-4';
  const convId = '19:conv-e@thread.v2';
  setOffline(botAppId);
  seedRef(botAppId, convId);
  const record = { calls: [], sent: [] };
  const activity = messageActivity(convId, '', { attachments: [{ contentType: 'image/png' }] });
  await notifyOfflineIfMessage(() => fakeLayer(botAppId, record), fakeRepo('T'), botAppId, activity);
  assert.equal(record.sent.length, 1);
});

test('notifyOfflineIfMessage: empty message (blank text, no attachment) -> no send', async () => {
  _resetOfflineNoticeCooldown();
  const botAppId = 'bot-off-5';
  const convId = '19:conv-f@thread.v2';
  setOffline(botAppId);
  seedRef(botAppId, convId);
  const record = { calls: [], sent: [] };
  await notifyOfflineIfMessage(() => fakeLayer(botAppId, record), fakeRepo('T'), botAppId, messageActivity(convId, '   '));
  assert.equal(record.sent.length, 0);
});

test('notifyOfflineIfMessage: no cached ref -> no send', async () => {
  _resetOfflineNoticeCooldown();
  const botAppId = 'bot-off-6';
  const convId = '19:conv-g@thread.v2';
  setOffline(botAppId);
  const record = { calls: [], sent: [] };
  await notifyOfflineIfMessage(() => fakeLayer(botAppId, record), fakeRepo('T'), botAppId, messageActivity(convId));
  assert.equal(record.sent.length, 0);
});

test('grace window: defers recent disconnect, cancels on delivery before expiry, and fires once if still offline', async (t) => {
  _resetOfflineNoticeCooldown();
  state.buffer.clear();
  const t0 = Date.parse('2026-12-31T14:00:00.000Z');
  t.mock.timers.enable({ apis: ['setTimeout', 'Date'], now: t0 });

  const botAppId = 'bot-grace-1';
  const convA = '19:conv-grace-a@thread.v2';
  const convB = '19:conv-grace-b@thread.v2';
  const botState = getBotState(botAppId);
  botState.socket = null;
  botState.disconnectedAt = t0 - 3_000; // 3s ago -> 12s remaining of 15s grace
  seedRef(botAppId, convA);
  seedRef(botAppId, convB);

  const buf = getBotBuffer(botAppId);
  const msgA = messageActivity(convA, 'brief drop', { id: 'm-a' });
  const msgB1 = messageActivity(convB, 'burst 1', { id: 'm-b1' });
  const msgB2 = messageActivity(convB, 'burst 2', { id: 'm-b2' });
  buf.set('d-a', { id: 'm-a', activity: msgA, receivedAt: t0, expiresAt: t0 + BUFFER_TTL_MS, offlineBuffered: true });
  buf.set('d-b1', { id: 'm-b1', activity: msgB1, receivedAt: t0, expiresAt: t0 + BUFFER_TTL_MS, offlineBuffered: true });
  buf.set('d-b2', { id: 'm-b2', activity: msgB2, receivedAt: t0, expiresAt: t0 + BUFFER_TTL_MS, offlineBuffered: true });

  const record = { calls: [], sent: [], updated: [] };
  const getLayer = () => fakeLayer(botAppId, record);

  await notifyOfflineIfMessage(getLayer, fakeRepo('Grace Twin'), botAppId, msgA);
  await notifyOfflineIfMessage(getLayer, fakeRepo('Grace Twin'), botAppId, msgB1);
  await notifyOfflineIfMessage(getLayer, fakeRepo('Grace Twin'), botAppId, msgB2);
  assert.equal(record.sent.length, 0, 'no immediate notice during grace window');

  // convA delivers before grace expires -> its deferred timer is cancelled.
  t.mock.timers.tick(5_000);
  buf.delete('d-a');
  await reconcileOfflineNoticeOnDelivery(botAppId, msgA);

  // Just before remaining grace elapses (total 11_999ms since notify).
  t.mock.timers.tick(RECONNECT_GRACE_MS - 3_000 - 5_000 - 1);
  await flush();
  assert.equal(record.sent.length, 0);

  // Remaining grace elapses -> convB sends exactly ONE notice; convA stays silent.
  t.mock.timers.tick(1);
  await flush();
  assert.equal(record.sent.length, 1);
  assert.equal(record.calls[0].ref.conversation.id, convB);
  assert.equal(record.updated.length, 0);
  _resetOfflineNoticeCooldown();
  state.buffer.clear();
});

test('grace window: bot offline longer than RECONNECT_GRACE_MS notifies immediately', async (t) => {
  _resetOfflineNoticeCooldown();
  const t0 = Date.parse('2026-12-31T14:05:00.000Z');
  t.mock.timers.enable({ apis: ['setTimeout', 'Date'], now: t0 });

  const botAppId = 'bot-grace-old';
  const convId = '19:conv-grace-old@thread.v2';
  const botState = getBotState(botAppId);
  botState.socket = null;
  botState.disconnectedAt = t0 - RECONNECT_GRACE_MS;
  seedRef(botAppId, convId);
  const record = { calls: [], sent: [], updated: [] };

  await notifyOfflineIfMessage(() => fakeLayer(botAppId, record), fakeRepo('Old Offline'), botAppId, messageActivity(convId));
  assert.equal(record.sent.length, 1);
  _resetOfflineNoticeCooldown();
});

test('post-delivery reconciliation: single and burst delivery update notice in-place and clear cooldown', async () => {
  _resetOfflineNoticeCooldown();
  state.buffer.clear();
  const botAppId = 'bot-reconcile-1';
  const convId = '19:conv-reconcile-1@thread.v2';
  const botState = getBotState(botAppId);
  botState.socket = null;
  botState.disconnectedAt = null;
  seedRef(botAppId, convId);

  const buf = getBotBuffer(botAppId);
  const now = Date.now();
  const m1 = messageActivity(convId, 'first', { id: 'm1' });
  const m2 = messageActivity(convId, 'second', { id: 'm2' });
  buf.set('d1', { id: 'm1', activity: m1, receivedAt: now, expiresAt: now + BUFFER_TTL_MS, offlineBuffered: true });
  buf.set('d2', { id: 'm2', activity: m2, receivedAt: now, expiresAt: now + BUFFER_TTL_MS, offlineBuffered: true });

  const record = { calls: [], sent: [], updated: [] };
  const getLayer = () => fakeLayer(botAppId, record);
  const repo = fakeRepo('Twin (owner)');

  await notifyOfflineIfMessage(getLayer, repo, botAppId, m1);
  await notifyOfflineIfMessage(getLayer, repo, botAppId, m2);
  assert.equal(record.sent.length, 1);

  // First message confirmed delivered, second still buffered -> do NOT update yet.
  buf.delete('d1');
  await reconcileOfflineNoticeOnDelivery(botAppId, m1);
  assert.equal(record.updated.length, 0);

  // Second message confirmed delivered -> update in-place once and clear cooldown,
  // even if an unrelated live online message is concurrently awaiting ACK in the same conv.
  const liveOnline = messageActivity(convId, 'live online', { id: 'm-live' });
  buf.set('d-live', { id: 'm-live', activity: liveOnline, receivedAt: now, expiresAt: now + BUFFER_TTL_MS });
  buf.delete('d2');
  await reconcileOfflineNoticeOnDelivery(botAppId, m2);
  assert.equal(record.updated.length, 1);
  assert.equal(record.updated[0].id, 'msg-1');
  assert.equal(record.updated[0].text, formatOfflineNoticeDelivered('Twin (owner)'));
  buf.delete('d-live');

  // Cooldown was cleared: a new offline outage in the same conv notifies immediately.
  const m3 = messageActivity(convId, 'third', { id: 'm3' });
  buf.set('d3', { id: 'm3', activity: m3, receivedAt: now, expiresAt: now + BUFFER_TTL_MS, offlineBuffered: true });
  await notifyOfflineIfMessage(getLayer, repo, botAppId, m3);
  assert.equal(record.sent.length, 2, 'cooldown cleared after delivery reconciliation');

  _resetOfflineNoticeCooldown();
  state.buffer.clear();
});

test('in-flight send/delivery race: delivery completing mid-send reconciles immediately once send resolves', async () => {
  _resetOfflineNoticeCooldown();
  state.buffer.clear();
  const botAppId = 'bot-inflight-race';
  const convId = '19:conv-inflight-race@thread.v2';
  const botState = getBotState(botAppId);
  botState.socket = null;
  botState.disconnectedAt = null;
  seedRef(botAppId, convId);

  const buf = getBotBuffer(botAppId);
  const now = Date.now();
  const m1 = messageActivity(convId, 'hello', { id: 'm-race' });
  buf.set('d-race', { id: 'm-race', activity: m1, receivedAt: now, expiresAt: now + BUFFER_TTL_MS, offlineBuffered: true });

  const sendStarted = Promise.withResolvers();
  const releaseSend = Promise.withResolvers();
  const updated = [];
  const sent = [];
  const adapter = {
    continueConversation: async (_id, _ref, cb) => {
      await cb({
        sendActivity: async (act) => {
          sent.push(act);
          sendStarted.resolve();
          await releaseSend.promise;
          return { id: 'msg-inflight-1' };
        },
        updateActivity: async (act) => {
          updated.push(act);
          return { id: act.id };
        },
      });
    },
  };
  const getLayer = () => layerOf(botAppId, adapter);
  const repo = fakeRepo('Race Twin');

  const notifyPromise = notifyOfflineIfMessage(getLayer, repo, botAppId, m1);
  await sendStarted.promise;

  // Bot reconnects and delivers m1 WHILE ctx.sendActivity is still awaiting Teams response.
  botState.socket = { connected: true };
  buf.delete('d-race');
  await reconcileOfflineNoticeOnDelivery(botAppId, m1);
  assert.equal(updated.length, 0, 'cannot update before sendActivity returns messageId');

  // Now Teams responds with messageId -> immediate in-place reconciliation runs!
  releaseSend.resolve();
  await notifyPromise;
  assert.equal(sent.length, 1);
  assert.equal(updated.length, 1);
  assert.equal(updated[0].id, 'msg-inflight-1');
  assert.equal(updated[0].text, formatOfflineNoticeDelivered('Race Twin'));

  // Cooldown must NOT have been left behind.
  botState.socket = null;
  const m2 = messageActivity(convId, 'next', { id: 'm-race-2' });
  buf.set('d-race-2', { id: 'm-race-2', activity: m2, receivedAt: now, expiresAt: now + BUFFER_TTL_MS, offlineBuffered: true });
  const record2 = { calls: [], sent: [], updated: [] };
  await notifyOfflineIfMessage(() => fakeLayer(botAppId, record2), repo, botAppId, m2);
  assert.equal(record2.sent.length, 1, 'no stale cooldown after in-flight reconciliation');

  _resetOfflineNoticeCooldown();
  state.buffer.clear();
});

test('post-delivery reconciliation: expired notice is never updated and updateActivity errors are swallowed', async (t) => {
  _resetOfflineNoticeCooldown();
  state.buffer.clear();
  const t0 = Date.parse('2026-12-31T14:10:00.000Z');
  t.mock.timers.enable({ apis: ['setTimeout', 'Date'], now: t0 });

  const botAppId = 'bot-expire-err';
  const convExp = '19:conv-exp@thread.v2';
  const convErr = '19:conv-err@thread.v2';
  const botState = getBotState(botAppId);
  botState.socket = null;
  botState.disconnectedAt = null;
  seedRef(botAppId, convExp);
  seedRef(botAppId, convErr);

  const record = { calls: [], sent: [], updated: [] };
  const mExp = messageActivity(convExp, 'old', { id: 'm-exp' });
  getBotBuffer(botAppId).set('d-exp', { id: 'm-exp', activity: mExp, receivedAt: t0, expiresAt: t0 + BUFFER_TTL_MS, offlineBuffered: true });
  await notifyOfflineIfMessage(() => fakeLayer(botAppId, record), fakeRepo('Exp Twin'), botAppId, mExp);
  assert.equal(record.sent.length, 1);

  // Advance past BUFFER_TTL_MS -> expired notice must NOT be updated even if reconcile is called.
  t.mock.timers.setTime(t0 + BUFFER_TTL_MS + 1);
  getBotBuffer(botAppId).delete('d-exp');
  await reconcileOfflineNoticeOnDelivery(botAppId, mExp);
  assert.equal(record.updated.length, 0, 'expired offline notice must not be marked delivered');

  // updateActivity throwing must be caught and must still clear cooldown.
  const failingAdapter = {
    continueConversation: async (_id, _ref, cb) => {
      await cb({
        sendActivity: async () => ({ id: 'msg-err-1' }),
        updateActivity: async () => { throw new Error('404 activity deleted'); },
      });
    },
  };
  const mErr = messageActivity(convErr, 'fail update', { id: 'm-err' });
  await notifyOfflineIfMessage(() => layerOf(botAppId, failingAdapter), fakeRepo('Err Twin'), botAppId, mErr);
  await assert.doesNotReject(() => reconcileOfflineNoticeOnDelivery(botAppId, mErr));

  const recAfter = { calls: [], sent: [], updated: [] };
  await notifyOfflineIfMessage(() => fakeLayer(botAppId, recAfter), fakeRepo('Err Twin'), botAppId, mErr);
  assert.equal(recAfter.sent.length, 1, 'cooldown still cleared even when updateActivity failed');

  _resetOfflineNoticeCooldown();
  state.buffer.clear();
});

test('buffer eviction (256-cap) invalidates affected notice and in-flight sends without blocking later batches', async () => {
  _resetOfflineNoticeCooldown();
  state.buffer.clear();
  const botAppId = 'bot-evict-1';
  const conv1 = '19:conv-evict-1@thread.v2';
  const conv2 = '19:conv-evict-2@thread.v2';
  const botState = getBotState(botAppId);
  botState.socket = null;
  botState.disconnectedAt = null;
  seedRef(botAppId, conv1);

  const now = Date.now();
  const msgA = messageActivity(conv1, 'message A', { id: 'm-a' });
  const msgB = messageActivity(conv1, 'message B', { id: 'm-b' });
  bufferActivity(botAppId, 'del-a', { id: 'm-a', activity: msgA, receivedAt: now, expiresAt: now + BUFFER_TTL_MS, offlineBuffered: true });
  bufferActivity(botAppId, 'del-b', { id: 'm-b', activity: msgB, receivedAt: now, expiresAt: now + BUFFER_TTL_MS, offlineBuffered: true });

  const record = { calls: [], sent: [], updated: [] };
  const getLayer = () => fakeLayer(botAppId, record);
  const repo = fakeRepo('Evict Twin');
  await notifyOfflineIfMessage(getLayer, repo, botAppId, msgA);
  assert.equal(record.sent.length, 1);

  // Fill remaining 255 slots in another conversation -> evicts del-a (256-item cap).
  for (let i = 0; i < MAX_BUFFERED_ACTIVITIES - 1; i++) {
    bufferActivity(botAppId, `other-${i}`, {
      id: `other-${i}`,
      activity: messageActivity(conv2, `noise ${i}`, { id: `other-${i}` }),
      receivedAt: now,
      expiresAt: now + BUFFER_TTL_MS,
      offlineBuffered: true,
    });
  }
  const buf = getBotBuffer(botAppId);
  assert.equal(buf.has('del-a'), false, 'A was evicted');
  assert.equal(buf.has('del-b'), true, 'B remains buffered');

  // Delivering only B must NOT mark A's notice as delivered.
  buf.delete('del-b');
  await reconcileOfflineNoticeOnDelivery(botAppId, msgB, 'del-b');
  assert.equal(record.updated.length, 0, 'evicted A must never be falsely marked delivered');

  // Later independent outage in the same conversation still posts and reconciles normally.
  buf.clear();
  const msgC = messageActivity(conv1, 'message C', { id: 'm-c' });
  bufferActivity(botAppId, 'del-c', { id: 'm-c', activity: msgC, receivedAt: now, expiresAt: now + BUFFER_TTL_MS, offlineBuffered: true });
  await notifyOfflineIfMessage(getLayer, repo, botAppId, msgC);
  assert.equal(record.sent.length, 2);
  buf.delete('del-c');
  await reconcileOfflineNoticeOnDelivery(botAppId, msgC, 'del-c');
  assert.equal(record.updated.length, 1);
  assert.equal(record.updated[0].id, 'msg-2', 'only the later independent batch notice is updated');

  // In-flight send + eviction race: A evicted and B delivered while sendActivity is on the wire.
  buf.clear();
  const msgD = messageActivity(conv1, 'message D', { id: 'm-d' });
  const msgE = messageActivity(conv1, 'message E', { id: 'm-e' });
  bufferActivity(botAppId, 'del-d', { id: 'm-d', activity: msgD, receivedAt: now, expiresAt: now + BUFFER_TTL_MS, offlineBuffered: true });
  bufferActivity(botAppId, 'del-e', { id: 'm-e', activity: msgE, receivedAt: now, expiresAt: now + BUFFER_TTL_MS, offlineBuffered: true });

  const sendStarted = Promise.withResolvers();
  const releaseSend = Promise.withResolvers();
  const inflightUpdated = [];
  const inflightAdapter = {
    continueConversation: async (_id, _ref, cb) => {
      await cb({
        sendActivity: async () => {
          sendStarted.resolve();
          await releaseSend.promise;
          return { id: 'msg-inflight-evict' };
        },
        updateActivity: async (act) => {
          inflightUpdated.push(act);
          return { id: act.id };
        },
      });
    },
  };
  const inflightPromise = notifyOfflineIfMessage(() => layerOf(botAppId, inflightAdapter), repo, botAppId, msgD);
  await sendStarted.promise;

  // Evict D and deliver E while sendActivity is awaiting Teams' response.
  for (let i = 0; i < MAX_BUFFERED_ACTIVITIES - 1; i++) {
    bufferActivity(botAppId, `other2-${i}`, {
      id: `other2-${i}`,
      activity: messageActivity(conv2, `noise2 ${i}`, { id: `other2-${i}` }),
      receivedAt: now,
      expiresAt: now + BUFFER_TTL_MS,
      offlineBuffered: true,
    });
  }
  assert.equal(buf.has('del-d'), false);
  buf.delete('del-e');
  await reconcileOfflineNoticeOnDelivery(botAppId, msgE, 'del-e');
  releaseSend.resolve();
  await inflightPromise;
  assert.equal(inflightUpdated.length, 0, 'in-flight notice must not reconcile after a covered message was evicted');

  // Partial expiry: A expires while B is delivered -> notice stays unchanged.
  buf.clear();
  const msgF = messageActivity(conv1, 'message F', { id: 'm-f' });
  const msgG = messageActivity(conv1, 'message G', { id: 'm-g' });
  bufferActivity(botAppId, 'del-f', { id: 'm-f', activity: msgF, receivedAt: now, expiresAt: now + 1000, offlineBuffered: true });
  bufferActivity(botAppId, 'del-g', { id: 'm-g', activity: msgG, receivedAt: now, expiresAt: now + BUFFER_TTL_MS, offlineBuffered: true });
  const recPartial = { calls: [], sent: [], updated: [] };
  await notifyOfflineIfMessage(() => fakeLayer(botAppId, recPartial), repo, botAppId, msgG);
  assert.equal(recPartial.sent.length, 1);
  buf.delete('del-f');
  invalidateOfflineNoticeOnLoss(botAppId, msgF, 'del-f');
  buf.delete('del-g');
  await reconcileOfflineNoticeOnDelivery(botAppId, msgG, 'del-g');
  assert.equal(recPartial.updated.length, 0, 'partial expiry must not falsely confirm lost message F');

  _resetOfflineNoticeCooldown();
  state.buffer.clear();
});
