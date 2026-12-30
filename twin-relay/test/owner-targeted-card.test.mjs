// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { sendOwnerTargetedCard, deleteOwnerTargetedCard } from '../dist/relay/targeted.js';
import { refCacheKey } from '../dist/relay/refs-store.js';
import { state } from '../dist/relay/state.js';
import { log } from '../dist/shared/log.js';

const bot = 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee';
const owner = '11111111-2222-3333-4444-555555555555';
const tenant = 'tenant';
const thread = '19:example@thread.tacv2;messageid=123';
const card = { type: 'AdaptiveCard', body: [{ type: 'TextBlock', text: 'private draft' }] };
function fixture(ownerDisplayName = 'Kai Xun') {
  state.conversationRefs.clear();
  const ref = { channelId: 'msteams', agent: { id: `28:${bot}` }, serviceUrl: 'https://example.test/teams/',
    conversation: { id: thread, tenantId: tenant, conversationType: 'channel' } };
  state.conversationRefs.set(refCacheKey(bot, thread), ref);
  const posts = [], puts = [], deletes = [];
  const client = { defaults: { headers: { common: { Authorization: 'test-auth' } } },
    async put(...args) { puts.push(args); return { status: 200, data: {} }; },
    async post(...args) { posts.push(args); return { status: 201, data: { id: 'targeted-id' } }; },
    async delete(...args) { deletes.push(args); return { status: 204, data: '' }; } };
  const connector = {
    getConversationMember: async (_owner, _conversation) => ({ id: `29:${owner}`, aadObjectId: owner, tenantId: tenant }),
    axiosInstance: { create(opts) { assert.equal(opts.adapter, 'http'); return client; } },
  };
  const adapter = { ConnectorClientKey: 'key', async continueConversation(id, route, fn) {
    assert.equal(id, bot);
    assert.equal(route, ref);
    await fn({ turnState: new Map([['key', connector]]) });
  } };
  const run = (input = { conversationId: thread, card }, authorized = true, signal = new AbortController().signal, update = false) =>
    sendOwnerTargetedCard({ adapters: new Map([[bot, adapter]]) }, bot, tenant, owner, ownerDisplayName, input,
      typeof authorized === 'function' ? authorized : () => authorized, signal, update);
  const del = (input = { conversationId: thread, messageId: 'targeted-id' }, authorized = true, signal = new AbortController().signal) =>
    deleteOwnerTargetedCard({ adapters: new Map([[bot, adapter]]) }, bot, tenant, owner, input,
      typeof authorized === 'function' ? authorized : () => authorized, signal);
  return { ref, client, connector, posts, puts, deletes, run, del };
}

test('quiet owner cards post and edit privately without public reminders or extra mentions', async () => {
  const { run, posts, puts } = fixture();
  const input = { conversationId: thread, card, notifyOwner: false };
  assert.deepEqual(await run(input), { messageId: 'targeted-id' });
  assert.equal(posts.length, 1);
  assert.deepEqual(posts[0][1].recipient, { id: `29:${owner}`, isTargeted: true });
  assert.deepEqual(posts[0][1].attachments[0].content, card);
  assert.deepEqual(await run({ ...input, messageId: 'targeted-id' }, true, new AbortController().signal, true), { messageId: 'targeted-id' });
  assert.equal(posts.length, 1, 'No public announcement or replacement card');
  assert.equal(puts[0][1].recipient, undefined);
  assert.match(puts[0][0], /isTargetedActivity=true$/);
});

for (const kind of ['channel', 'groupChat', 'personal'])
test(`owner card updates reuse verified membership in ${kind}, while cold updates and sends verify freshly`, async () => {
  const { run, ref, connector, posts, puts } = fixture();
  const conversationId = kind === 'channel' ? thread : kind === 'personal' ? 'a:owner-private-chat' : '19:private-group@thread.v2';
  ref.conversation.id = conversationId;
  ref.conversation.conversationType = kind;
  state.conversationRefs.set(refCacheKey(bot, conversationId), ref);
  let memberLookups = 0;
  connector.getConversationMember = async () => {
    memberLookups++;
    return { id: `29:${owner}`, aadObjectId: owner, tenantId: tenant };
  };
  const input = { conversationId, card, notifyOwner: false };
  assert.deepEqual(await run(input), { messageId: 'targeted-id' });
  assert.equal(memberLookups, 1, 'initial send verifies owner membership');
  assert.deepEqual(await run({ ...input, messageId: 'targeted-id' }, true, new AbortController().signal, true), { messageId: 'targeted-id' });
  assert.deepEqual(await run({ ...input, messageId: 'targeted-id' }, true, new AbortController().signal, true), { messageId: 'targeted-id' });
  assert.equal(memberLookups, 1, 'warm updates skip redundant getConversationMember calls');
  assert.equal(puts.length, 2);
  assert.deepEqual(await run({ ...input, messageId: 'targeted-id' }, false, new AbortController().signal, true), { error: { code: 'FORBIDDEN' } });
  assert.equal(puts.length, 2, 'revoked authorization still blocks cached updates immediately');

  // Fresh sends always re-verify and clear cached membership if verification fails.
  connector.getConversationMember = async () => {
    memberLookups++;
    return { id: '29:other', aadObjectId: 'other-owner', tenantId: tenant };
  };
  assert.deepEqual(await run(input), { error: { code: 'FORBIDDEN' } });
  assert.equal(memberLookups, 2);
  assert.equal(posts.length, 1);
  assert.deepEqual(await run({ ...input, messageId: 'targeted-id' }, true, new AbortController().signal, true), { error: { code: 'FORBIDDEN' } });
  assert.equal(memberLookups, 3, 'failed send clears cached membership for subsequent updates');
  assert.equal(puts.length, 2);
});

test('cold owner card updates without a prior send still verify membership', async () => {
  const { run, connector, puts } = fixture();
  let memberLookups = 0;
  connector.getConversationMember = async () => {
    memberLookups++;
    return { id: '29:other', aadObjectId: 'other-owner', tenantId: tenant };
  };
  const input = { conversationId: thread, card, notifyOwner: false, messageId: 'targeted-id' };
  assert.deepEqual(await run(input, true, new AbortController().signal, true), { error: { code: 'FORBIDDEN' } });
  assert.equal(memberLookups, 1);
  assert.equal(puts.length, 0);
});

test('failed warm PUT clears cached owner membership and 429 responses propagate RATE_LIMITED with Retry-After', async () => {
  const { run, client, connector } = fixture();
  let memberLookups = 0;
  connector.getConversationMember = async () => {
    memberLookups++;
    return { id: `29:${owner}`, aadObjectId: owner, tenantId: tenant };
  };
  const input = { conversationId: thread, card, notifyOwner: false };
  // Initial send populates cache.
  assert.deepEqual(await run(input), { messageId: 'targeted-id' });
  assert.equal(memberLookups, 1);

  // Warm PUT returns 403 -> clears cache so the next update re-verifies membership.
  const origPut = client.put;
  client.put = async () => ({ status: 403, data: {} });
  assert.deepEqual(await run({ ...input, messageId: 'targeted-id' }, true, new AbortController().signal, true),
    { error: { code: 'DELIVERY_UNCERTAIN' } });
  assert.equal(memberLookups, 1);
  client.put = origPut;
  assert.deepEqual(await run({ ...input, messageId: 'targeted-id' }, true, new AbortController().signal, true),
    { messageId: 'targeted-id' });
  assert.equal(memberLookups, 2, 'subsequent update re-verified membership after failed PUT');

  // 429 on PUT surfaces RATE_LIMITED with parsed Retry-After ms (and clears cache).
  client.put = async () => ({ status: 429, headers: { 'Retry-After': '7' }, data: {} });
  assert.deepEqual(await run({ ...input, messageId: 'targeted-id' }, true, new AbortController().signal, true),
    { error: { code: 'RATE_LIMITED', retryAfterMs: 7_000 } });

  // 429 on targeted POST surfaces RATE_LIMITED with clamped Retry-After.
  client.post = async () => ({ status: 429, headers: { 'retry-after': '999' }, data: {} });
  assert.deepEqual(await run(input), { error: { code: 'RATE_LIMITED', retryAfterMs: 120_000 } });

  // 429 on getConversationMember surfaces RATE_LIMITED with default backoff when Retry-After is absent.
  connector.getConversationMember = async () => {
    const err = new Error('Request failed with status code 429');
    err.response = { status: 429, headers: {} };
    throw err;
  };
  assert.deepEqual(await run(input), { error: { code: 'RATE_LIMITED', retryAfterMs: 15_000 } });
  assert.equal(state.outboundInFlight, 0);
});

test('private delivery diagnostics distinguish member lookup and Connector refusal without logging card or credential data', async () => {
  const original = log.warn, entries = [];
  log.warn = (message, fields) => entries.push({ message, fields });
  try {
    const f = fixture();
    const input = { conversationId: thread, card, notifyOwner: false };
    f.connector.getConversationMember = async () => {
      throw new Error('Request failed with status code 403{"error":{"message":"private draft secret token"}}');
    };
    assert.deepEqual(await f.run(input), { error: { code: 'DELIVERY_UNCERTAIN' } });
    assert.equal(entries[0].fields.stage, 'owner-member-lookup');
    assert.equal(entries[0].fields.httpStatus, 403);
    f.connector.getConversationMember = async () => ({ id: `29:${owner}`, aadObjectId: owner, tenantId: tenant });
    f.client.post = async () => ({ status: 400,
      data: { error: { code: 'BadArgument', message: 'Unsupported target. Bearer TEST_CREDENTIAL_123456789' } } });
    assert.deepEqual(await f.run(input), { error: { code: 'DELIVERY_UNCERTAIN' } });
    assert.equal(entries[1].fields.httpStatus, 400);
    assert.equal(entries[1].fields.serviceErrorCode, 'BadArgument');
    assert.equal(entries[2].fields.stage, 'connector-send');
    assert.doesNotMatch(JSON.stringify(entries), /private draft|secret token|TEST_CREDENTIAL_123456789|test-auth/);
    assert.equal(f.posts.length, 0, 'Diagnostics do not introduce a fallback');
  } finally { log.warn = original; }
});

for (const kind of ['groupChat', 'personal'])
test(`quiet cards in ${kind} use only the registered owner member and authenticated chat address`, async () => {
  const { run, ref, connector, posts } = fixture();
  const conversationId = kind === 'personal' ? 'a:owner-private-chat' : '19:private-group@thread.v2';
  ref.conversation.id = conversationId;
  ref.conversation.conversationType = kind;
  state.conversationRefs.set(refCacheKey(bot, conversationId), ref);
  const input = { conversationId, card, notifyOwner: false };
  assert.deepEqual(await run(input), { messageId: 'targeted-id' });
  assert.equal(posts.length, 1);
  if (kind === 'personal') {
    assert.equal(posts[0][1].recipient, undefined);
    assert.equal(posts[0][0], `v3/conversations/${encodeURIComponent(conversationId)}/activities`);
  } else {
    assert.equal(posts[0][1].recipient.id, `29:${owner}`);
    assert.equal(posts[0][1].conversation.id, conversationId);
  }
  connector.getConversationMember = async () => ({ id: '29:someone-else', aadObjectId: 'other-owner' });
  assert.deepEqual(await run(input), { error: { code: 'FORBIDDEN' } });
  assert.equal(posts.length, 1, 'No public or other-recipient fallback when owner membership is missing');
});

test('Owner personal chat-thread cards use the supported private-chat route, not unsupported targeted messaging', async () => {
  const { run, ref, client, posts, puts } = fixture();
  ref.conversation.id = 'a:parent-chat';
  ref.conversation.conversationType = 'personal';
  ref.memberContext = { botAppId: bot, conversationId: ref.conversation.id, tenantId: tenant, scope: 'chat', chatId: '19:physical-chat' };
  state.conversationRefs.set(refCacheKey(bot, ref.conversation.id), ref);
  const input = { conversationId: ref.conversation.id, card, notifyOwner: false,
    chatThread: { chatId: '19:physical-chat', rootMessageId: '12345' } };
  const post = client.post;
  client.post = (...args) => args[0].includes('isTargetedActivity') ? Promise.resolve({
    status: 400, data: { error: { code: 'BadArgument', message: 'Targeted messages are not supported for 1:1 bot thread.' } },
  }) : post(...args);
  assert.deepEqual(await run(input), { messageId: 'targeted-id' });
  assert.equal(posts[0][0], 'v3/conversations/19%3Aphysical-chat/replyChains/12345');
  assert.equal(posts[0][1].recipient, undefined, 'The authenticated personal chat itself is Owner-only');
  assert.deepEqual(posts[0][1].attachments[0].content, card);
  assert.deepEqual(await run({ ...input, messageId: 'targeted-id' }, true, new AbortController().signal, true), { messageId: 'targeted-id' });
  assert.equal(puts[0][0], 'v3/conversations/19%3Aphysical-chat/activities/targeted-id');
  assert.deepEqual(await run({ ...input, chatThread: { ...input.chatThread, chatId: '19:sibling-chat' } }), { error: { code: 'NO_THREAD_REF' } });
  assert.equal(posts.length, 1);
});

test('Owner personal-card delivery rechecks membership and authorization and never retries on another audience', async () => {
  const f = fixture();
  f.ref.conversation.id = 'a:owner-private-chat';
  f.ref.conversation.conversationType = 'personal';
  state.conversationRefs.set(refCacheKey(bot, f.ref.conversation.id), f.ref);
  const input = { conversationId: f.ref.conversation.id, card, notifyOwner: false };
  const attempts = [];
  f.client.post = async (...args) => { attempts.push(args); return { status: 403, data: {} }; };
  assert.deepEqual(await f.run(input), { error: { code: 'DELIVERY_UNCERTAIN' } });
  assert.equal(attempts.length, 1);
  assert.equal(attempts[0][0], 'v3/conversations/a%3Aowner-private-chat/activities');
  let allowed = true;
  f.connector.getConversationMember = async () => {
    allowed = false;
    return { id: `29:${owner}`, aadObjectId: owner, tenantId: tenant };
  };
  assert.deepEqual(await f.run(input, () => allowed), { error: { code: 'FORBIDDEN' } });
  assert.equal(attempts.length, 1, 'No send after authorization changes during member lookup');
});
test('private card uses only the authenticated exact thread and verified owner member, returns Teams message ID without separate public reminder', async () => {
  const { run, posts } = fixture();
  assert.deepEqual(await run(), { messageId: 'targeted-id' });
  assert.equal(posts.length, 1);
  const [[url, body, options]] = posts;
  assert.equal(url, `v3/conversations/${encodeURIComponent(thread)}/activities?isTargetedActivity=true`);
  assert.deepEqual(body.recipient, { id: `29:${owner}`, isTargeted: true });
  assert.deepEqual(body.conversation, { id: thread });
  assert.equal(body.channelData, undefined);
  const sentCard = body.attachments[0].content;
  const [mention] = sentCard.msteams.entities;
  assert.equal(mention.type, 'mention');
  assert.equal(mention.mentioned.id, owner);
  assert.equal(mention.mentioned.name, 'Kai Xun');
  assert.equal(mention.text, '<at>Kai Xun</at>');
  assert.equal(sentCard.body[0].text, mention.text);
  assert.deepEqual(sentCard.body.slice(1), card.body);
  assert.deepEqual(card.body, [{ type: 'TextBlock', text: 'private draft' }], 'Do not mutate the source card.');
  assert.equal(options.maxRedirects, 0);

  // Explicit reminderKind: 'proposal' also sends only the private card with embedded mention.
  assert.deepEqual(await run({ conversationId: thread, card, notifyOwner: true, reminderKind: 'proposal' }), { messageId: 'targeted-id' });
  assert.equal(posts.length, 2);
  assert.ok(posts.every(([u]) => u.includes('isTargetedActivity=true')));
});

test('private card refresh updates only the acknowledged message and never creates a replacement or changes audience', async () => {
  const { run, client, posts, puts } = fixture();
  const input = { conversationId: thread, card, messageId: 'targeted-id' };
  const update = value => run(value, true, new AbortController().signal, true);
  assert.deepEqual(await update(input), { messageId: 'targeted-id' });
  assert.equal(puts.length, 1);
  assert.equal(puts[0][0], `v3/conversations/${encodeURIComponent(thread)}/activities/targeted-id?isTargetedActivity=true`);
  assert.equal(puts[0][1].id, input.messageId);
  assert.equal(puts[0][1].recipient, undefined);
  assert.equal(puts[0][1].channelData, undefined, 'Updates must not request another alert.');
  assert.deepEqual(puts[0][1].attachments[0].content, card, 'Updates must not add another mention.');
  assert.equal(puts[0][2].maxRedirects, 0);
  assert.deepEqual(await update({ conversationId: thread, card }), { error: { code: 'INVALID_REQUEST' } });
  assert.deepEqual(await update({ ...input, conversationId: thread + '4' }), { error: { code: 'NO_THREAD_REF' } });
  for (const put of [async () => ({ status: 404 }), async () => { throw new Error('private error'); }]) {
    client.put = put;
    assert.deepEqual(await update(input), { error: { code: 'DELIVERY_UNCERTAIN' } });
  }
  assert.deepEqual(posts, [], 'Updates and failures must never send another message.');
});

test('owner mention preserves card metadata and enforces the final private card size', async () => {
  const { run, posts } = fixture();
  const existingEntity = { type: 'mention', text: '<at>Existing</at>', mentioned: { id: owner, name: 'Existing' } };
  const custom = { ...card, msteams: { width: 'Full', entities: [existingEntity] },
    actions: [{ type: 'Action.Submit', title: 'Approve' }] };
  assert.deepEqual(await run({ conversationId: thread, card: custom }), { messageId: 'targeted-id' });
  assert.equal(posts[0][1].attachments[0].content.msteams.width, 'Full');
  assert.deepEqual(posts[0][1].attachments[0].content.actions, custom.actions);
  assert.deepEqual(posts[0][1].attachments[0].content.msteams.entities.slice(1), [existingEntity]);
  assert.deepEqual(custom.msteams, { width: 'Full', entities: [existingEntity] });
  const large = { ...card, padding: '' };
  large.padding = 'x'.repeat(24_000 - Buffer.byteLength(JSON.stringify(large)));
  assert.deepEqual(await run({ conversationId: thread, card: large }), { error: { code: 'INVALID_REQUEST' } });
  assert.equal(posts.length, 1, 'An oversized final card must not be sent.');
});

test('guardrail-setup reminder failure or revoked authorization retains the private receipt without resending', async () => {
  const original = log.error, errors = [];
  log.error = (message, fields) => errors.push({ message, fields });
  try {
    for (const denied of [false, true]) {
      const { run, client, posts } = fixture();
      let checks = 0, reminderAttempts = 0;
      const post = client.post;
      client.post = async (...args) => {
        if (!args[0].includes('isTargetedActivity')) {
          reminderAttempts++;
          throw new Error('private body secret token');
        }
        return post(...args);
      };
      assert.deepEqual(
        await run({ conversationId: thread, card, notifyOwner: true, reminderKind: 'guardrail-setup' }, () => ++checks === 1 || !denied),
        { messageId: 'targeted-id' },
      );
      assert.equal(posts.length, 1);
      assert.equal(checks, 2);
      assert.equal(reminderAttempts, denied ? 0 : 1);
    }
    assert.equal(errors.length, 2);
    assert.doesNotMatch(JSON.stringify(errors), /private body|secret token/);
  } finally { log.error = original; }
});

test('Chinese proposal card embeds owner mention without sending a separate public reminder', async () => {
  const { run, posts } = fixture();
  assert.deepEqual(await run({ conversationId: thread, card: { ...card, lang: 'zh-CN' } }), { messageId: 'targeted-id' });
  assert.equal(posts.length, 1);
  assert.equal(posts[0][1].attachments[0].content.body[0].text, '<at>Kai Xun</at>');
});

test('Memory card uses escaped owner names with a legacy missing-name fallback and no separate public reminder', async () => {
  for (const [name, expectedName, text] of [
    ['李 & <Chen>', '李 & <Chen>', '<at>李 &amp; &lt;Chen&gt;</at>'],
    ['  Jane Doe  ', 'Jane Doe', '<at>Jane Doe</at>'],
    ['', 'Owner', '<at>Owner</at>'],
    ['   ', 'Owner', '<at>Owner</at>'],
    [null, 'Owner', '<at>Owner</at>'],
  ]) {
    const { run, posts } = fixture(name);
    assert.deepEqual(await run(), { messageId: 'targeted-id' });
    assert.equal(posts.length, 1);
    const sent = posts[0][1].attachments[0].content;
    const mention = { type: 'mention', text, mentioned: { id: owner, name: expectedName } };
    assert.equal(sent.body[0].text, text);
    assert.deepEqual(sent.msteams.entities, [mention]);
  }
});

test('guardrail-setup private receipt returns before a slow reminder so Main can enable the card actions', async () => {
  const { run, client } = fixture();
  let release;
  const pending = new Promise(resolve => { release = resolve; });
  const post = client.post;
  client.post = (...args) => args[0].includes('isTargetedActivity') ? post(...args) : pending;
  try {
    assert.deepEqual(await run({ conversationId: thread, card, notifyOwner: true, reminderKind: 'guardrail-setup' }), { messageId: 'targeted-id' });
  } finally {
    release({ status: 201, data: { id: 'reminder' } });
  }
});
test('private failures never use another ref, recipient or ordinary delivery', async () => {
  const { run, ref, client, posts } = fixture();
  const input = { conversationId: thread, card };
  for (const bad of [{ ...input, recipient: owner }, { ...input, conversationId: thread.split(';')[0] },
    { ...input, card: { ...card, padding: 'x'.repeat(24_000) } }])
    assert.deepEqual(await run(bad), { error: { code: 'INVALID_REQUEST' } });
  assert.deepEqual(await run({ ...input, conversationId: thread + '4' }), { error: { code: 'NO_THREAD_REF' } });
  ref.conversation.tenantId = 'another-tenant';
  assert.deepEqual(await run(), { error: { code: 'NO_THREAD_REF' } });
  ref.conversation.tenantId = tenant;
  assert.deepEqual(await run(input, false), { error: { code: 'FORBIDDEN' } });
  assert.deepEqual(await run(input, true, AbortSignal.abort()), { error: { code: 'DELIVERY_UNCERTAIN' } });
  delete client.defaults.headers.common.Authorization;
  assert.deepEqual(await run(), { error: { code: 'AUTH_UNAVAILABLE' } });
  assert.deepEqual(posts, []);
  client.defaults.headers.common.Authorization = 'test-auth';
  for (const post of [async () => ({ status: 201, data: {} }), async () => ({ status: 403, data: { id: 'bad' } }),
    async () => { throw new Error('private data'); }]) {
    client.post = post;
    assert.deepEqual(await run(), { error: { code: 'DELIVERY_UNCERTAIN' } });
  }
});

test('deleteOwnerTargetedCard deletes targeted channel/group cards and untargeted personal cards with strict scope checks', async () => {
  const { del, ref, client, deletes } = fixture();
  // Channel thread -> DELETE with ?isTargetedActivity=true.
  assert.deepEqual(await del(), { messageId: 'targeted-id' });
  assert.equal(deletes.length, 1);
  assert.equal(deletes[0][0], `v3/conversations/${encodeURIComponent(thread)}/activities/targeted-id?isTargetedActivity=true`);
  assert.equal(deletes[0][1].maxRedirects, 0);

  // Group chat -> DELETE with ?isTargetedActivity=true.
  const groupId = '19:group@thread.v2';
  ref.conversation.id = groupId;
  ref.conversation.conversationType = 'groupChat';
  state.conversationRefs.set(refCacheKey(bot, groupId), ref);
  assert.deepEqual(await del({ conversationId: groupId, messageId: 'grp-msg' }), { messageId: 'grp-msg' });
  assert.equal(deletes[1][0], `v3/conversations/${encodeURIComponent(groupId)}/activities/grp-msg?isTargetedActivity=true`);

  // Personal 1:1 chat thread -> DELETE on physical chat without ?isTargetedActivity=true.
  ref.conversation.id = 'a:personal-chat';
  ref.conversation.conversationType = 'personal';
  ref.memberContext = { botAppId: bot, conversationId: 'a:personal-chat', tenantId: tenant, scope: 'chat', chatId: '19:phys-chat' };
  state.conversationRefs.set(refCacheKey(bot, 'a:personal-chat'), ref);
  assert.deepEqual(await del({
    conversationId: 'a:personal-chat', messageId: 'p-msg',
    chatThread: { chatId: '19:phys-chat', rootMessageId: '12345' },
  }), { messageId: 'p-msg' });
  assert.equal(deletes[2][0], 'v3/conversations/19%3Aphys-chat/activities/p-msg');

  // Reject sibling chatThread, invalid payload, unauthorized caller, missing auth, and non-2xx.
  assert.deepEqual(await del({
    conversationId: 'a:personal-chat', messageId: 'p-msg',
    chatThread: { chatId: '19:other-chat', rootMessageId: '12345' },
  }), { error: { code: 'NO_THREAD_REF' } });
  assert.deepEqual(await del({ conversationId: 'a:personal-chat' }), { error: { code: 'INVALID_REQUEST' } });
  assert.deepEqual(await del({ conversationId: 'a:personal-chat', messageId: 'p-msg', extra: 1 }), { error: { code: 'INVALID_REQUEST' } });
  assert.deepEqual(await del({ conversationId: 'a:personal-chat', messageId: 'p-msg' }, false), { error: { code: 'FORBIDDEN' } });
  delete client.defaults.headers.common.Authorization;
  assert.deepEqual(await del({ conversationId: 'a:personal-chat', messageId: 'p-msg' }), { error: { code: 'AUTH_UNAVAILABLE' } });
  client.defaults.headers.common.Authorization = 'test-auth';
  client.delete = async () => ({ status: 404, data: {} });
  assert.deepEqual(await del({ conversationId: 'a:personal-chat', messageId: 'p-msg' }), { error: { code: 'DELIVERY_UNCERTAIN' } });
  assert.equal(state.outboundInFlight, 0);
});

test('guardrail-setup reminderKind uses dedicated privacy-safe public wording and rejects invalid kinds', async () => {
  const { run, posts } = fixture();
  assert.deepEqual(await run({ conversationId: thread, card, notifyOwner: true, reminderKind: 'guardrail-setup' }),
    { messageId: 'targeted-id' });
  assert.equal(posts.length, 2);
  const reminder = posts[1][1];
  assert.equal(reminder.text,
    '<at>Kai Xun</at>, please review the private safety & guardrails setup card before I respond to other members here.');
  assert.doesNotMatch(reminder.text, /proposal/i);
  assert.doesNotMatch(JSON.stringify(reminder), /private draft/);
  assert.deepEqual(reminder.entities, [{ type: 'mention', text: '<at>Kai Xun</at>', mentioned: { id: owner, name: 'Kai Xun' } }]);

  // Chinese card language uses dedicated Chinese guardrail-setup reminder copy.
  assert.deepEqual(await run({ conversationId: thread, card: { ...card, lang: 'zh-CN' }, notifyOwner: true, reminderKind: 'guardrail-setup' }),
    { messageId: 'targeted-id' });
  assert.equal(posts[3][1].text, '<at>Kai Xun</at>，请先查看仅你可见的安全与护栏设置卡，完成后我将在此响应其他成员。');

  // Unknown reminderKind or reminderKind on update is rejected with INVALID_REQUEST.
  assert.deepEqual(await run({ conversationId: thread, card, notifyOwner: true, reminderKind: 'arbitrary-text' }),
    { error: { code: 'INVALID_REQUEST' } });
  assert.deepEqual(
    await run({ conversationId: thread, card, messageId: 'targeted-id', reminderKind: 'guardrail-setup' }, true, new AbortController().signal, true),
    { error: { code: 'INVALID_REQUEST' } },
  );
  assert.equal(posts.length, 4);
});

test('channel guardrail-setup succeeds during member-lookup outage while proposal fails closed without audience fallback', async () => {
  const { run, connector, posts, puts } = fixture();
  let lookupCalls = 0;
  connector.getConversationMember = async () => {
    lookupCalls++;
    throw Object.assign(new Error('Request failed with status code 503'), { response: { status: 503 } });
  };

  // Notified channel guardrail-setup preserves the existing route (private card + 1 public reminder) without calling member lookup.
  assert.deepEqual(
    await run({ conversationId: thread, card, notifyOwner: true, reminderKind: 'guardrail-setup' }),
    { messageId: 'targeted-id' },
  );
  assert.equal(lookupCalls, 0);
  assert.equal(posts.length, 2);
  assert.deepEqual(posts[0][1].recipient, { id: `8:orgid:${owner}`, isTargeted: true });
  assert.equal(posts[1][0], `v3/conversations/${encodeURIComponent(thread)}/activities`);
  assert.match(posts[1][1].text, /safety & guardrails setup card/);

  // Cold channel update with default notifyOwner also preserves base behavior without member lookup.
  assert.deepEqual(
    await run({ conversationId: thread, card, messageId: 'targeted-id' }, true, new AbortController().signal, true),
    { messageId: 'targeted-id' },
  );
  assert.equal(lookupCalls, 0);
  assert.equal(puts.length, 1);

  // Proposal send requires verified member lookup and fails closed without retrying on another audience.
  posts.length = 0;
  assert.deepEqual(
    await run({ conversationId: thread, card, notifyOwner: true, reminderKind: 'proposal' }),
    { error: { code: 'DELIVERY_UNCERTAIN' } },
  );
  assert.equal(lookupCalls, 1);
  assert.equal(posts.length, 0);
});

