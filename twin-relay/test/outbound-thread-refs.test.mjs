// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { mkdtemp, mkdir, readFile, rm, rmdir, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import test from 'node:test';
import { Activity } from '@microsoft/agents-activity';

const dir = await mkdtemp(join(process.cwd(), '.test-outbound-thread-refs-'));
const path = join(dir, 'refs.json');
process.env.TWIN_RELAY_REFS_PATH = path;
process.env.TWIN_REGISTRY_BACKEND = 'json';
process.env.TWIN_INSTANCE_ID = '0';
test.after(() => rm(dir, { recursive: true, force: true }));

const { handleOutbound } = await import('../dist/relay/outbound.js');
const { state, initializeRefs, retryPendingRefs } = await import('../dist/relay/state.js');
const { refCacheKey, JsonConversationRefsStore } = await import('../dist/relay/refs-store.js');
const { captureMemberContext } = await import('../dist/relay/members.js');
const { sendOwnerTargetedCard } = await import('../dist/relay/targeted.js');
const { log } = await import('../dist/shared/log.js');

const BOT = 'aaaaaaaa-1111-4111-8111-111111111111';
const OTHER = 'bbbbbbbb-2222-4222-8222-222222222222';
const OWNER = 'cccccccc-3333-4333-8333-333333333333';
const TENANT = 'dddddddd-4444-4444-8444-444444444444';
const CHANNEL = '19:channel@thread.tacv2';
const PARENT = `${CHANNEL};messageid=100`;
const CHILD = `${CHANNEL};messageid=123`;
const URL = 'https://example.test/teams/';

function inbound(bot = BOT, conversationId = PARENT) {
  const activity = Activity.fromObject({
    type: 'message', channelId: 'msteams', serviceUrl: URL,
    from: { id: '29:observed-user' }, recipient: { id: `28:${bot}`, name: 'Observed bot' },
    conversation: { id: conversationId, tenantId: TENANT, conversationType: 'channel', name: 'Observed channel' },
    channelData: { tenant: { id: TENANT }, team: { id: '19:team@thread.tacv2' }, channel: { id: CHANNEL } },
  });
  return captureMemberContext(activity, bot, TENANT, activity.getConversationReference());
}

async function fixture(bot = BOT) {
  await writeFile(path, '{}');
  await initializeRefs();
  const parent = inbound(bot);
  state.conversationRefs.set(refCacheKey(bot, PARENT), parent);
  const publicPosts = [], privatePosts = [], reminders = [], frames = [];
  const client = {
    defaults: { headers: { common: { Authorization: 'offline-fixture' } } },
    async post(url, body) {
      (url.includes('isTargetedActivity=true') ? privatePosts : reminders).push({ url, body });
      return { status: 201, data: { id: 'private-receipt' } };
    },
  };
  let result = { id: '123' }, beforeReceipt = () => {};
  const adapter = {
    ConnectorClientKey: 'connector',
    async continueConversation(botId, ref, callback) {
      assert.equal(botId, bot);
      await callback({
        turnState: new Map([['connector', { axiosInstance: { create: () => client } }]]),
        async sendActivity(activity) {
          publicPosts.push({ ref, activity });
          beforeReceipt();
          if (result instanceof Error) throw result;
          return result;
        },
      });
    },
  };
  const layer = { adapters: new Map([[bot, adapter]]), authConfig: { tenantId: TENANT } };
  return {
    bot, parent, publicPosts, privatePosts, reminders, frames,
    setResult: value => { result = value; },
    beforeReceipt: callback => { beforeReceipt = callback; },
    async send(overrides = {}) {
      await handleOutbound({ emit: (event, value) => frames.push({ event, value }) }, layer,
        { getByBotAppId: () => ({ botAppId: bot, ownerOid: OWNER }) }, bot, {
          requestId: `send-${publicPosts.length}`, conversationId: CHANNEL, tenantId: TENANT,
          activity: { type: 'message', text: 'Synthetic post' }, ...overrides,
        });
      return frames.at(-1).value;
    },
    privateCard(conversationId = CHILD) {
      return sendOwnerTargetedCard(layer, bot, TENANT, OWNER, 'Test Owner', {
        conversationId, card: { type: 'AdaptiveCard', body: [] },
      }, () => true, new AbortController().signal);
    },
  };
}

test('confirmed new root supports private owner delivery immediately and after ref-store reload', async () => {
  const f = await fixture();
  assert.deepEqual(await f.privateCard(), { error: { code: 'NO_THREAD_REF' } });
  const sent = await f.send({ conversationName: 'Client label', recipient: { id: '29:client-override' } });
  assert.equal(sent.messageId, '123');
  const ref = state.conversationRefs.get(refCacheKey(BOT, CHILD));
  assert.equal(ref.conversation.id, CHILD);
  assert.equal(ref.memberContext.conversationId, CHILD);
  assert.equal(ref.conversation.name, 'Observed channel');
  assert.equal(ref.user.id, '29:observed-user');
  assert.equal(ref.activityId, undefined);
  assert.equal(f.parent.conversation.id, PARENT);
  assert.deepEqual(await f.privateCard(), { messageId: 'private-receipt' });

  state.conversationRefs = (await new JsonConversationRefsStore(path).load()).refs;
  assert.deepEqual(await f.privateCard(), { messageId: 'private-receipt' });
  assert.ok(f.privatePosts.every(p => p.body.conversation.id === CHILD
    && p.body.recipient.id === `8:orgid:${OWNER}` && p.body.recipient.isTargeted === true));
  assert.equal(f.privatePosts.length, 2);
  assert.equal(f.reminders.length, 2);
  assert.ok(f.reminders.every(p => p.body.conversation.id === CHILD
    && p.body.entities[0].mentioned.id === OWNER && p.body.entities[0].mentioned.name === 'Test Owner'));
  assert.deepEqual(await f.privateCard(`${CHANNEL};messageid=999`), { error: { code: 'NO_THREAD_REF' } });
});

test('receiving peer records its own route after a reply without replacing the root or another bot', async () => {
  const f = await fixture(OTHER);
  const senderRef = inbound(BOT, CHILD);
  state.conversationRefs.set(refCacheKey(BOT, CHILD), senderRef);
  f.setResult({ id: '456' });
  await f.send({ conversationId: CHILD });
  const ref = state.conversationRefs.get(refCacheKey(OTHER, CHILD));
  assert.equal(ref.agent.id, `28:${OTHER}`);
  assert.equal(ref.memberContext.botAppId, OTHER);
  assert.equal(ref.conversation.id, CHILD);
  assert.equal(state.conversationRefs.has(refCacheKey(OTHER, `${CHANNEL};messageid=456`)), false);
  assert.equal(state.conversationRefs.get(refCacheKey(BOT, CHILD)), senderRef);
  assert.deepEqual(await f.privateCard(), { messageId: 'private-receipt' });
});

test('failed, unconfirmed, malformed and ephemeral sends do not capture a thread', async () => {
  for (const [result, activity] of [
    [new Error('Synthetic Connector failure'), { type: 'message' }],
    [undefined, { type: 'message' }],
    [{ id: 'not-a-root' }, { type: 'message' }],
    [{ id: '123' }, { type: 'typing' }],
  ]) {
    const f = await fixture();
    f.setResult(result);
    await f.send({ activity });
    assert.equal(state.conversationRefs.has(refCacheKey(BOT, CHILD)), false);
    assert.deepEqual(JSON.parse(await readFile(path, 'utf8')), {});
    assert.equal(f.publicPosts.length, 1);
    assert.equal(f.frames.length, 1);
  }
});

test('missing, legacy-only, foreign bot/tenant/channel routes cannot establish a private route', async () => {
  for (const mutate of [
    () => state.conversationRefs.clear(),
    f => { state.conversationRefs.clear(); state.conversationRefs.set(refCacheKey(undefined, CHANNEL), f.parent); },
    f => { f.parent.memberContext.tenantId = 'foreign'; },
    f => { f.parent.agent.id = `28:${OTHER}`; },
    f => { f.parent.memberContext.channelId = '19:foreign@thread.tacv2'; },
  ]) {
    const f = await fixture();
    mutate(f);
    await f.send({ serviceUrl: URL });
    assert.equal(state.conversationRefs.has(refCacheKey(BOT, CHILD)), false);
    assert.deepEqual(await f.privateCard(), { error: { code: 'NO_THREAD_REF' } });
  }
});

test('activity route overrides and a mismatched legacy send route never become trusted refs', async () => {
  for (const key of ['conversation', 'serviceUrl', 'recipient', 'from', 'replyToId']) {
    const f = await fixture();
    await f.send({ activity: { type: 'message', [key]: 'client-controlled' } });
    assert.equal(state.conversationRefs.has(refCacheKey(BOT, CHILD)), false);
  }
  const f = await fixture();
  state.conversationRefs.set(refCacheKey(undefined, CHANNEL), {
    ...f.parent, conversation: { ...f.parent.conversation, id: CHANNEL }, serviceUrl: 'https://foreign.test/',
  });
  await f.send();
  assert.equal(state.conversationRefs.has(refCacheKey(BOT, CHILD)), false);
});

test('an inbound ref captured during the send and existing invalid exact refs are never overwritten', async () => {
  const f = await fixture();
  const fresh = inbound(BOT, CHILD);
  fresh.activityId = 'latest-inbound';
  f.beforeReceipt(() => state.conversationRefs.set(refCacheKey(BOT, CHILD), fresh));
  await f.send();
  assert.equal(state.conversationRefs.get(refCacheKey(BOT, CHILD)), fresh);
  fresh.conversation.tenantId = 'foreign';
  await f.send();
  assert.equal(state.conversationRefs.get(refCacheKey(BOT, CHILD)), fresh);
  assert.deepEqual(await f.privateCard(), { error: { code: 'NO_THREAD_REF' } });
});

test('storage failure preserves one successful send and retries the existing pending ref write', async t => {
  const f = await fixture();
  const warnings = [];
  t.mock.method(log, 'warn', (message, fields) => warnings.push({ message, fields }));
  await mkdir(`${path}.tmp`);
  try {
    const sent = await f.send();
    assert.equal(sent.messageId, '123');
    assert.equal(sent.error, undefined);
    assert.equal(f.publicPosts.length, 1);
    assert.equal(f.frames.length, 1);
    assert.ok(warnings.some(w => w.message === '[refs] outbound upsert failed'
      && w.fields.conversationId === CHILD && w.fields.botAppId === BOT));
    assert.deepEqual(await f.privateCard(), { messageId: 'private-receipt' });
  } finally {
    await rmdir(`${path}.tmp`);
  }
  assert.deepEqual(await retryPendingRefs(), { attempted: 1, failed: 0 });
  state.conversationRefs = (await new JsonConversationRefsStore(path).load()).refs;
  assert.deepEqual(await f.privateCard(), { messageId: 'private-receipt' });
  assert.equal(f.publicPosts.length, 1);
});
