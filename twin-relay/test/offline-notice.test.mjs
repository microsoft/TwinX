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
import {
  DEFAULT_BOT_OFFLINE_AUTO_REPLY,
  defaultBotOfflineAutoReply,
  renderOfflineAutoReply,
  notifyOfflineIfMessage,
  _resetOfflineNoticeCooldown,
} from '../dist/relay/offline-notice.js';
import { getBotState, state } from '../dist/relay/state.js';
import { refCacheKey } from '../dist/relay/refs-store.js';

function fakeAdapter(record) {
  return {
    continueConversation: async (botAppId, ref, cb) => {
      record.calls.push({ botAppId, ref });
      await cb({
        sendActivity: async (act) => {
          record.sent.push(act);
          return { id: `msg-${record.sent.length}` };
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

test('offline default preserves durable copy without internal shortlink unless configured', () => {
  assert.match(DEFAULT_BOT_OFFLINE_AUTO_REPLY, /\{\{twinName\}\}/);
  assert.match(DEFAULT_BOT_OFFLINE_AUTO_REPLY, /offline/i, 'says offline');
  assert.match(DEFAULT_BOT_OFFLINE_AUTO_REPLY, /wasn't delivered/i, 'says not delivered');
  assert.match(DEFAULT_BOT_OFFLINE_AUTO_REPLY, /auto-retry/i, 'mentions auto-retry');
  assert.match(DEFAULT_BOT_OFFLINE_AUTO_REPLY, /10 minutes/, 'advertises the 10-minute window (default BUFFER_TTL_MS)');
  assert.doesNotMatch(DEFAULT_BOT_OFFLINE_AUTO_REPLY, /aka\.ms\/twinbot/, 'no Microsoft-internal shortlink when unset');
  assert.match(renderOfflineAutoReply(DEFAULT_BOT_OFFLINE_AUTO_REPLY, 'Twin (xiaopluo)'), /\*\*Twin \(xiaopluo\)\*\*/);

  const branded = defaultBotOfflineAutoReply({ TWIN_PORTAL_SHORTLINK: 'https://twin.contoso.example/' });
  assert.match(branded, /^---$/m, 'has a boundary divider line when shortlink is configured');
  assert.match(branded, /\[twin\.contoso\.example\]\(https:\/\/twin\.contoso\.example\)/, 'configured shortlink footer present');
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
  await notifyOfflineIfMessage(() => fakeLayer(botAppId, record), fakeRepo('Twin (xiaopluo)'), botAppId, messageActivity(convId));
  assert.equal(record.sent.length, 1, 'exactly one reply sent');
  assert.equal(record.calls[0].botAppId, botAppId, 'continueConversation signed with the bot');
  assert.equal(record.sent[0].type, 'message');
  assert.match(record.sent[0].text, /Twin \(xiaopluo\)/);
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
