// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { EventEmitter, once } from 'node:events';
import { mkdtemp, rm } from 'node:fs/promises';
import { join } from 'node:path';
import test from 'node:test';
import { CloudAdapter, ConnectorClient } from '@microsoft/agents-hosting';
import { captureMemberContext, handleReadMembers } from '../dist/relay/members.js';
import { mountTwinNamespace } from '../dist/relay/ws.js';
import { JsonConversationRefsStore, refCacheKey } from '../dist/relay/refs-store.js';
import { state, getBotState } from '../dist/relay/state.js';
import { log } from '../dist/shared/log.js';

const BOT = '11111111-1111-1111-1111-111111111111';
const TENANT = '22222222-2222-2222-2222-222222222222';
const OID = '33333333-3333-3333-3333-333333333333';
const CONV = '19:chat@thread.v2';
const TEAM = '19:actual-team@thread.tacv2';
const CHANNEL = '19:different-channel@thread.tacv2';
const POST = `${CHANNEL};messageid=1788700000000`;
const member = { id: '29:user', name: 'Test User', aadObjectId: OID };

class Socket extends EventEmitter {
  id = 'socket';
  connected = true;
  data = {};
  frames = [];
  conn = Object.assign(new EventEmitter(), { close: () => { this.connected = false; } });
  handshake = { auth: { token: 'test-token', botAppId: BOT }, headers: {}, address: '127.0.0.1' };
  emit(event, data) {
    this.frames.push({ event, data });
    return super.emit(event, data);
  }
  disconnect() { this.connected = false; }
}

function capture({ scope = 'chat', botAppId = BOT, conversationId = CONV, sparse = false, tenantId = TENANT, type } = {}) {
  const activity = {
    type: type ?? (sparse ? 'messageReaction' : 'message'),
    channelId: 'msteams',
    conversation: { id: conversationId, ...(sparse ? {} : { tenantId, conversationType: scope === 'team' ? 'channel' : 'groupChat' }) },
    channelData: sparse ? {} : {
      tenant: { id: tenantId },
      ...(scope === 'team' ? { team: { id: TEAM }, channel: { id: CHANNEL } } : {}),
    },
  };
  const ref = {
    channelId: 'msteams', agent: { id: `28:${botAppId}`, name: 'Twin' },
    conversation: { ...activity.conversation, name: 'Test' },
    serviceUrl: 'https://smba.trafficmanager.net/amer/',
  };
  const captured = captureMemberContext(activity, botAppId, TENANT, ref);
  state.conversationRefs.set(refCacheKey(botAppId, conversationId), captured);
  return captured;
}

function fixture({ scope = 'chat', data = scope === 'team' ? { members: [member] } : [member], status = 200, headers = {}, skipCallback = false } = {}) {
  const socket = new Socket();
  getBotState(BOT).socket = socket;
  const ref = capture({ scope });
  const gets = [];
  const continues = [];
  const sends = [];
  const connector = ConnectorClient.createClientWithToken(ref.serviceUrl, 'test-token-not-exported');
  connector.axiosInstance.defaults.adapter = async (config) => {
    gets.push(config);
    return { data, status, headers, statusText: '', config };
  };
  const adapter = {
    ConnectorClientKey: Symbol('connector'),
    async continueConversation(bot, reference, callback) {
      continues.push({ bot, reference });
      if (skipCallback) return;
      await callback({
        turnState: { get: () => connector },
        sendActivity: async (activity) => { sends.push(activity); return { id: 'sent-1' }; },
      });
    },
  };
  const layer = { adapters: new Map([[BOT, adapter]]), authConfig: { tenantId: TENANT } };
  const read = async (overrides = {}) => {
    await handleReadMembers(socket, layer, BOT, TENANT, { type: 'readMembers', requestId: 'read-1', conversationId: CONV, ...overrides });
    return socket.frames.filter((frame) => frame.event === 'membersResult').at(-1).data;
  };
  return { socket, ref, gets, continues, sends, connector, adapter, layer, read, setData(value) { data = value; } };
}

test.beforeEach(() => {
  state.bots.clear();
  state.conversationRefs.clear();
  state.buffer.clear();
});

test('physical personal chat ID comes only from authenticated same-bot/tenant/parent context and survives reload', async t => {
  const conversationId = 'a:personal-parent';
  const activity = {
    channelId: 'msteams',
    conversation: { id: conversationId, tenantId: TENANT, conversationType: 'personal' },
    channelData: { tenant: { id: TENANT }, chat: { id: CONV } },
  };
  const ref = { channelId: 'msteams', agent: { id: `28:${BOT}` },
    serviceUrl: 'https://smba.trafficmanager.net/amer/', conversation: { ...activity.conversation } };
  const first = captureMemberContext(activity, BOT, TENANT, ref);
  assert.equal(first.memberContext.chatId, CONV);
  state.conversationRefs.set(refCacheKey(BOT, conversationId), first);
  const sparse = { channelId: 'msteams', conversation: { id: conversationId }, channelData: {} };
  assert.equal(captureMemberContext(sparse, BOT, TENANT, ref).memberContext.chatId, CONV);
  assert.equal(captureMemberContext(sparse, '44444444-4444-4444-4444-444444444444', TENANT, ref).memberContext, undefined);
  assert.equal(captureMemberContext({ ...sparse, conversation: { id: 'foreign-parent' } }, BOT, TENANT, ref).memberContext, undefined);
  assert.equal(captureMemberContext({ ...activity, channelData: { tenant: { id: 'foreign' }, chat: { id: CONV } } },
    BOT, TENANT, ref).memberContext, undefined);
  assert.equal(captureMemberContext({ ...activity, channelData: { chat: { id: '' } } }, BOT, TENANT, ref).memberContext.chatId, undefined);
  assert.equal(captureMemberContext(sparse, BOT, TENANT, { ...ref, serviceUrl: 'https://other.invalid/' }).memberContext, undefined);
  const dir = await mkdtemp(join(process.cwd(), '.test-personal-chat-refs-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const path = join(dir, 'refs.json');
  const store = new JsonConversationRefsStore(path);
  await store.load();
  await store.upsert(BOT, conversationId, first);
  assert.equal((await new JsonConversationRefsStore(path).load()).refs.get(refCacheKey(BOT, conversationId)).memberContext.chatId, CONV);
});

test('roster includes valid bot accounts without treating a bot objectId as a human', async () => {
  const f = fixture({ data: [{
    id: `28:${BOT}`, name: 'Peer Bot', objectId: OID, userPrincipalName: 'not-an-owner@example.test',
  }] });
  const result = await f.read();
  assert.deepEqual(result.members, [{ mri: `28:${BOT}`, displayName: 'Peer Bot' }]);
  assert.deepEqual(result.memberPage, { received: 1, considered: 1, skipped: 0, bots: 0 });
});

test('chat read issues one authenticated GET, maps legacy objectId, never sends activity or returns token/UPN', async () => {
  const f = fixture({ data: [{ id: '29:legacy', name: 'Legacy', objectId: OID, userPrincipalName: 'private@example.test' }, { id: '28:bot', name: 'Bot' }] });
  const result = await f.read();
  assert.deepEqual(result, {
    type: 'membersResult', requestId: 'read-1', scope: 'chat',
    members: [{ mri: '29:legacy', displayName: 'Legacy', aadOid: OID }],
    memberPage: { received: 2, considered: 2, skipped: 0, bots: 1 },
  });
  assert.equal(f.gets.length, 1);
  assert.equal(f.gets[0].method, 'get');
  assert.equal(f.gets[0].url, `v3/conversations/${encodeURIComponent(CONV)}/members`);
  assert.equal(f.gets[0].params, undefined);
  assert.equal(f.gets[0].timeout, 15000);
  assert.equal(f.gets[0].maxRedirects, 0);
  assert.equal(f.continues[0].bot, BOT);
  assert.equal(f.sends.length, 0);
  assert.ok(!JSON.stringify(result).includes('private'));
  assert.ok(!JSON.stringify(result).includes('test-token'));
});

test('team page uses actual team id, default 200, and context-bound opaque continuation', async (t) => {
  let now = Date.now();
  t.mock.method(Date, 'now', () => now);
  const f = fixture({ scope: 'team', data: { members: [member], continuationToken: 'upstream-secret-cursor' } });
  const first = await f.read();
  assert.equal(first.scope, 'team');
  assert.equal(f.gets[0].url, `v3/conversations/${encodeURIComponent(TEAM)}/pagedmembers`);
  assert.deepEqual(f.gets[0].params, { pageSize: 200 });
  assert.notEqual(first.continuationToken, 'upstream-secret-cursor');
  now += 1001;
  const next = await f.read({ continuationToken: first.continuationToken });
  assert.equal(next.members.length, 1);
  assert.equal(f.gets.length, 2);
  assert.deepEqual(f.gets[1].params, { pageSize: 200, continuationToken: 'upstream-secret-cursor' });
  now += 1001;
  assert.equal((await f.read({ pageSize: 50, continuationToken: first.continuationToken })).error.code, 'INVALID_CURSOR');
  capture({ scope: 'team', conversationId: 'other-thread' });
  assert.equal((await f.read({ conversationId: 'other-thread', continuationToken: first.continuationToken })).error.code, 'INVALID_CURSOR');
  now += 5 * 60_000;
  assert.equal((await f.read({ continuationToken: first.continuationToken })).error.code, 'INVALID_CURSOR');
  assert.equal(f.gets.length, 2);
});

test('team page accepts 50 and 500, rejects raw cursor and overrides before GET', async () => {
  for (const size of [50, 500]) {
    state.bots.clear();
    const f = fixture({ scope: 'team' });
    assert.equal((await f.read({ pageSize: size })).members.length, 1);
    assert.equal(f.gets[0].params.pageSize, size);
  }
  state.bots.clear();
  const f = fixture({ scope: 'team' });
  for (const overrides of [
    { pageSize: 49 }, { pageSize: 501 }, { pageSize: 50.5 }, { pageSize: '200' },
    { rawURL: 'https://evil.test' }, { serviceUrl: 'https://evil.test' },
    { botAppId: 'other' }, { tenantId: 'other' }, { teamId: 'other' }, { query: 'User' },
    { channelId: CHANNEL }, { contextHint: {} }, { archive: {} },
    { type: 'sendActivity' }, { conversationId: 'bad\0id' },
  ]) assert.equal((await f.read(overrides)).error.code, 'BAD_REQUEST');
  assert.equal((await f.read({ continuationToken: 'raw-connector-cursor' })).error.code, 'INVALID_CURSOR');
  assert.equal(f.gets.length, 0);
});

test('525-member scope is two caller-driven pages, not a relay-side automatic scan', async (t) => {
  let now = Date.now();
  t.mock.method(Date, 'now', () => now);
  const rows = Array.from({ length: 525 }, (_, i) => ({ id: `29:user-${i}`, name: `User ${i}` }));
  const f = fixture({ scope: 'team', data: { members: rows.slice(0, 500), continuationToken: 'second-page' } });
  const first = await f.read({ pageSize: 500 });
  assert.equal(first.members.length, 500);
  assert.equal(f.gets.length, 1);
  f.setData({ members: rows.slice(500) });
  now += 1001;
  const second = await f.read({ pageSize: 500, continuationToken: first.continuationToken });
  assert.equal(second.members.length, 25);
  assert.equal(second.continuationToken, undefined);
  assert.equal(f.gets.length, 2);
});

test('raw cap precedes filtering for chat, team and channel, without filling from later rows', async () => {
  for (const scope of ['chat', 'team', 'channel']) {
    for (const pageSize of [undefined, 50, 500]) {
      state.bots.clear();
      const cap = pageSize ?? 200;
      const members = Array.from({ length: cap + 2 }, (_, i) => ({ id: `29:user-${i}`, name: `User ${i}` }));
      members[0] = { id: '29:bad' };
      members[1] = { id: '28:bot' };
      const data = scope === 'chat' ? members : { members };
      const f = scope === 'channel' ? channelFixture({ data }) : fixture({ scope, data });
      const result = await f.read(pageSize === undefined ? {} : { pageSize });
      assert.equal(result.error, undefined);
      assert.equal(result.members.length, cap - 2);
      assert.equal(result.members.at(-1).mri, `29:user-${cap - 1}`);
      assert.deepEqual(result.memberPage, { received: cap + 2, considered: cap, skipped: 1, bots: 1 });
      assert.equal(result.continuationToken, undefined);
      assert.equal(f.gets.length, 1);
    }
  }
});

test('synthetic known-size pages recover 91 of 99 rows, reporting eight skipped rows without roster logs', async (t) => {
  const entries = [];
  t.mock.method(log, 'info', (message, fields) => entries.push({ message, fields }));
  let received = 0;
  let valid = 0;
  let skipped = 0;
  for (const [count, bad, scope] of [[26, 2, 'chat'], [19, 2, 'team'], [41, 3, 'channel'], [13, 1, 'chat']]) {
    state.bots.clear();
    const rows = Array.from({ length: count }, (_, i) => ({
      id: `29:synthetic-${i}`, ...(i < bad ? {} : { name: `Synthetic member ${i}` }),
    }));
    const data = scope === 'chat' ? rows : { members: rows };
    const f = scope === 'channel' ? channelFixture({ data }) : fixture({ scope, data });
    const result = await f.read();
    assert.equal(result.error, undefined);
    assert.equal(result.members.length, count - bad);
    assert.deepEqual(result.memberPage, { received: count, considered: count, skipped: bad, bots: 0 });
    assert.equal(f.gets.length, 1);
    const aggregate = entries.filter(entry => entry.message === '[members] result').at(-1).fields;
    for (const key of ['received', 'considered', 'skipped', 'bots']) assert.equal(aggregate[key], result.memberPage[key]);
    received += result.memberPage.received;
    valid += result.members.length;
    skipped += result.memberPage.skipped;
  }
  assert.deepEqual({ received, valid, skipped }, { received: 99, valid: 91, skipped: 8 });
  assert.doesNotMatch(JSON.stringify(entries), /Synthetic member|29:synthetic/);
});

test('mixed malformed rows are skipped; names trim, IDs and duplicates survive, optional AAD stays optional', async () => {
  const invalid = [
    null, false, 42, 'row', [], [member], {},
    ...[undefined, null, '', '   ', 123, OID, '8:user', '29:', ' 29:user', '29:bad\nid', `29:${'a'.repeat(2048)}`]
      .map(id => ({ id, name: 'Invalid identity' })),
    ...[undefined, null, '', ' \u00a0 ', 123, {}, [], 'a'.repeat(1025), 'bad\nname', '\tName', 'bad\u007fname']
      .map(name => ({ id: '29:invalid-name', name })),
  ];
  const good = [
    { ...member, name: '  Test User \u00a0' }, member,
    { id: '29:no-aad', name: 'No AAD' },
    { id: '29:wrong-aad', name: 'Wrong AAD', aadObjectId: 123 },
    { id: '29:invalid-aad', name: 'Invalid AAD', aadObjectId: 'invalid' },
  ];
  for (const scope of ['chat', 'team']) {
    state.bots.clear();
    const rows = [...invalid, ...good, { id: '28:bot' }, { id: '28:another-bot', name: null }];
    const f = fixture({ scope, data: scope === 'chat' ? rows : { members: rows } });
    const result = await f.read();
    assert.equal(result.error, undefined);
    assert.deepEqual(result.members, good.map(row => ({
      mri: row.id, displayName: row.name.trim(), ...(row.aadObjectId === OID ? { aadOid: OID } : {}),
    })));
    assert.deepEqual(result.memberPage, { received: rows.length, considered: rows.length, skipped: invalid.length, bots: 2 });
    assert.equal(result.members.length, result.memberPage.considered - result.memberPage.skipped - result.memberPage.bots);
    assert.equal(f.gets.length, 1);
  }
});

test('partial and all-skipped pages retain opaque continuations for explicit next-page reads only', async (t) => {
  let now = Date.now();
  t.mock.method(Date, 'now', () => now);
  for (const scope of ['team', 'channel']) {
    for (const usable of [true, false]) {
      state.bots.clear();
      const rows = [{ id: '29:missing-name' }, ...(usable ? [member] : []), { id: '28:bot' }];
      const data = { members: rows, continuationToken: 'original-upstream-cursor' };
      const f = scope === 'channel' ? channelFixture({ data }) : fixture({ scope, data });
      const first = await f.read();
      assert.equal(first.error?.code, usable ? undefined : 'NO_USABLE_MEMBERS');
      assert.deepEqual(first.members, usable ? [{ mri: member.id, displayName: member.name, aadOid: OID }] : []);
      assert.deepEqual(first.memberPage, { received: rows.length, considered: rows.length, skipped: 1, bots: 1 });
      assert.ok(first.continuationToken);
      assert.notEqual(first.continuationToken, 'original-upstream-cursor');
      assert.equal(f.gets.length, 1, 'no automatic read even if every user row was skipped');
      f.setData({ members: [member] });
      now += 1001;
      const next = await f.read({ continuationToken: first.continuationToken });
      assert.equal(next.error, undefined);
      assert.equal(next.members.length, 1);
      assert.deepEqual(next.memberPage, { received: 1, considered: 1, skipped: 0, bots: 0 });
      assert.equal(next.continuationToken, undefined);
      assert.equal(f.gets.length, 2);
      assert.deepEqual(f.gets[1].params, { pageSize: 200, continuationToken: 'original-upstream-cursor' });
    }
  }
});

test('only exact authenticated channel-root association resolves a team roster', async () => {
  const f = fixture({ scope: 'team' });
  assert.equal((await f.read({ conversationId: CHANNEL })).scope, 'team');
  assert.equal(f.gets.length, 1);
  assert.equal((await f.read({ conversationId: TEAM })).error.code, 'CONTEXT_UNAVAILABLE');
  assert.equal((await f.read({ conversationId: '19:invented@thread.tacv2' })).error.code, 'CONTEXT_UNAVAILABLE');
  assert.equal(f.gets.length, 1);
});

test('read rejects unbound refs, other bot refs, foreign tenant/agent, missing team, or adapter without fallback', async () => {
  for (const mutate of [
    (f) => { state.conversationRefs.clear(); f.ref.agent.id = '28:other'; state.conversationRefs.set(refCacheKey(undefined, CONV), f.ref); },
    (f) => { state.conversationRefs.clear(); state.conversationRefs.set(refCacheKey('other', CONV), f.ref); },
    (f) => { delete f.ref.memberContext; delete f.ref.conversation.conversationType; },
    (f) => { f.ref.memberContext.botAppId = 'other'; },
    (f) => { f.ref.memberContext.conversationId = 'other'; f.ref.conversation.id = 'other'; },
    (f) => { f.ref.memberContext.tenantId = 'other'; },
    (f) => { f.ref.conversation.tenantId = 'other'; },
    (f) => { f.ref.agent.id = '28:other'; },
    (f) => { f.ref.memberContext.scope = 'team'; },
    (f) => { f.ref.serviceUrl = 'http://localhost/'; },
    (f) => { f.layer.adapters.delete(BOT); },
  ]) {
    state.bots.clear();
    const f = fixture();
    mutate(f);
    assert.equal((await f.read()).error.code, 'CONTEXT_UNAVAILABLE');
    assert.equal(f.gets.length, 0);
    assert.equal(f.continues.length, 0);
  }
});

function channelFixture({ conversationId = POST, legacy = false, teamId, ...options } = {}) {
  const f = fixture({ scope: 'team', ...options });
  state.conversationRefs.clear();
  f.ref.conversation.id = conversationId;
  if (teamId) {
    f.ref.memberContext = { botAppId: BOT, tenantId: TENANT, conversationId, scope: 'team', channelId: CHANNEL, teamId };
  } else {
    delete f.ref.memberContext;
  }
  state.conversationRefs.set(refCacheKey(legacy ? undefined : BOT, conversationId), f.ref);
  return { ...f, read: (overrides = {}) => f.read({ conversationId, ...overrides }) };
}

function sibling({ conversationId = `${CHANNEL};messageid=1788700000001`, teamId = TEAM, botAppId = BOT, tenantId = TENANT } = {}) {
  const ref = capture({ scope: 'team', conversationId, botAppId });
  ref.conversation.tenantId = tenantId;
  ref.memberContext.tenantId = tenantId;
  ref.memberContext.teamId = teamId;
  return ref;
}

test('old exact and legacy channel root/post refs use their full original pagedmembers target', async () => {
  for (const legacy of [false, true]) {
    for (const conversationId of [CHANNEL, POST]) {
      state.bots.clear();
      const f = channelFixture({ conversationId, legacy });
      const before = structuredClone(f.ref);
      const result = await f.read({ pageSize: 100 });
      assert.equal(result.scope, 'channel');
      assert.deepEqual(result.members, [{ mri: member.id, displayName: member.name, aadOid: OID }]);
      assert.equal(f.gets.length, 1);
      assert.equal(f.gets[0].url, `v3/conversations/${encodeURIComponent(conversationId)}/pagedmembers`);
      assert.deepEqual(f.gets[0].params, { pageSize: 100 });
      assert.equal(f.continues[0].reference.conversation.id, conversationId);
      assert.equal(f.continues[0].reference.memberContext.teamId, undefined);
      assert.deepEqual(f.ref, before);
      assert.equal(f.sends.length, 0);
    }
  }
});

test('old exact channel refs do not mask consistent explicit sibling/root team metadata', async () => {
  for (const [requested, peerId] of [[POST, CHANNEL], [CHANNEL, POST], [POST, `${CHANNEL};messageid=1788700000001`]]) {
    state.bots.clear();
    const f = channelFixture({ conversationId: requested });
    const before = structuredClone(f.ref);
    sibling({ conversationId: peerId });
    const result = await f.read();
    assert.equal(result.scope, 'team');
    assert.equal(f.gets[0].url, `v3/conversations/${encodeURIComponent(TEAM)}/pagedmembers`);
    const { memberContext, ...continued } = f.continues[0].reference;
    assert.deepEqual(continued, before, 'do not replace the requested ref with its sibling');
    assert.equal(memberContext.teamId, TEAM);
    assert.deepEqual(f.ref, before);
  }
});

test('existing own team metadata wins over channel fallback; conflicting valid mappings fail closed', async () => {
  const explicit = channelFixture({ teamId: TEAM });
  assert.equal((await explicit.read()).scope, 'team');
  assert.equal(explicit.gets[0].url, `v3/conversations/${encodeURIComponent(TEAM)}/pagedmembers`);
  for (const ownTeam of [undefined, TEAM]) {
    state.bots.clear();
    const f = channelFixture({ teamId: ownTeam });
    sibling();
    sibling({ conversationId: CHANNEL, teamId: '19:conflicting-team@thread.tacv2' });
    assert.equal((await f.read()).error.code, 'CONTEXT_UNAVAILABLE');
    assert.equal(f.gets.length, 0);
    assert.equal(f.continues.length, 0);
  }
  state.bots.clear();
  const root = channelFixture();
  sibling();
  sibling({ conversationId: `${CHANNEL};messageid=1788700000002`, teamId: '19:conflicting-team@thread.tacv2' });
  assert.equal((await root.read({ conversationId: CHANNEL })).error.code, 'CONTEXT_UNAVAILABLE');
  assert.equal(root.gets.length, 0);
});

test('wrong bot/tenant peers and inconsistent channel metadata cannot supply or poison a team mapping', async () => {
  for (const poison of [
    () => sibling({ botAppId: 'other-bot' }),
    () => sibling({ tenantId: 'other-tenant' }),
    () => { sibling().agent.id = '28:other-bot'; },
    () => { sibling().memberContext.tenantId = 'other-tenant'; },
    () => { sibling().memberContext.conversationId = 'wrong'; },
    () => { sibling().memberContext.channelId = '19:another@thread.tacv2'; },
  ]) {
    state.bots.clear();
    const f = channelFixture();
    poison();
    assert.equal((await f.read()).scope, 'channel');
    assert.equal(f.gets.length, 1);
    assert.equal(f.gets[0].url, `v3/conversations/${encodeURIComponent(POST)}/pagedmembers`);
  }
  state.bots.clear();
  const f = channelFixture();
  sibling({ botAppId: 'other-bot', teamId: '19:conflict@thread.tacv2' });
  sibling();
  assert.equal((await f.read()).scope, 'team');
  assert.equal(f.gets.length, 1);
});

test('root UI can use a stored full post ref but nonexistent posts and noncanonical associations are unavailable', async () => {
  const f = channelFixture({ legacy: true });
  assert.equal((await f.read({ conversationId: CHANNEL })).scope, 'channel');
  assert.equal(f.gets[0].url, `v3/conversations/${encodeURIComponent(POST)}/pagedmembers`);
  assert.equal((await f.read({ conversationId: `${CHANNEL};messageid=999` })).error.code, 'CONTEXT_UNAVAILABLE');
  for (const conversationId of [
    '19:chat@thread.v2', `${CHANNEL};messageid=`, `${CHANNEL};messageid=123;messageid=456`,
    `${CHANNEL};messageid=abc`, '19:a/b@thread.tacv2', `${CHANNEL}?query=yes`,
  ]) {
    state.bots.clear();
    const invalid = channelFixture({ conversationId });
    assert.equal((await invalid.read()).error.code, 'CONTEXT_UNAVAILABLE');
    assert.equal((await invalid.read({ conversationId: CHANNEL })).error.code, 'CONTEXT_UNAVAILABLE');
    assert.equal(invalid.gets.length, 0);
  }
  state.conversationRefs.clear();
  assert.equal((await f.read({ conversationId: CHANNEL })).error.code, 'CONTEXT_UNAVAILABLE');
});

test('root recovery ignores chat-classified peers and sparse team metadata falls back without inventing a team', async () => {
  const f = channelFixture();
  f.ref.memberContext = { botAppId: BOT, tenantId: TENANT, conversationId: POST, scope: 'chat' };
  assert.equal((await f.read({ conversationId: CHANNEL })).error.code, 'CONTEXT_UNAVAILABLE');
  assert.equal(f.gets.length, 0);
  f.ref.memberContext.scope = 'team';
  f.ref.memberContext.channelId = CHANNEL;
  delete f.ref.conversation.tenantId;
  delete f.ref.conversation.conversationType;
  assert.equal((await f.read()).scope, 'channel');
  assert.equal(f.gets.length, 1);
  assert.equal(f.ref.memberContext.teamId, undefined);
});

test('channel fallback requires embedded bot/tenant, msteams, original conversation and valid URL', async () => {
  for (const mutate of [
    f => { f.ref.agent.id = '28:other'; },
    f => { f.ref.conversation.tenantId = 'other'; },
    f => { delete f.ref.conversation.tenantId; },
    f => { f.ref.conversation.id = `${CHANNEL};messageid=999`; },
    f => { f.ref.channelId = 'other'; },
    f => { f.ref.conversation.conversationType = 'groupChat'; },
    f => { f.ref.serviceUrl = 'http://localhost/'; },
  ]) {
    state.bots.clear();
    const f = channelFixture({ legacy: true });
    mutate(f);
    assert.equal((await f.read()).error.code, 'CONTEXT_UNAVAILABLE');
    assert.equal(f.gets.length, 0);
  }
});

test('channel 400/403/429 remain failures, never a completed or wider team roster', async () => {
  for (const [status, code] of [[400, 'UPSTREAM_FAILED'], [403, 'FORBIDDEN'], [429, 'RATE_LIMITED']]) {
    state.bots.clear();
    const f = channelFixture({ status, data: { error: 'upstream details' }, headers: { 'retry-after': '3' } });
    const result = await f.read();
    assert.equal(result.scope, 'channel');
    assert.equal(result.error.code, code);
    if (status === 400) assert.match(result.error.message, /HTTP 400/);
    if (status === 429) assert.equal(result.error.retryAfterMs, 3000);
    assert.equal(result.members, undefined);
    assert.equal(f.gets.length, 1);
  }
});

test('channel cursors bind requested conversation, actual source/target, scope and page size', async (t) => {
  let now = Date.now();
  t.mock.method(Date, 'now', () => now);
  const f = channelFixture({ data: { members: [member], continuationToken: 'raw-next' } });
  const first = await f.read({ conversationId: CHANNEL, pageSize: 100 });
  assert.equal(first.scope, 'channel');
  now += 1001;
  assert.equal((await f.read({ conversationId: CHANNEL, pageSize: 100, continuationToken: first.continuationToken })).scope, 'channel');
  assert.deepEqual(f.gets[1].params, { pageSize: 100, continuationToken: 'raw-next' });
  for (const overrides of [{ conversationId: POST, pageSize: 100 }, { conversationId: CHANNEL, pageSize: 200 }]) {
    assert.equal((await f.read({ ...overrides, continuationToken: first.continuationToken })).error.code, 'INVALID_CURSOR');
  }
  const replacement = structuredClone(f.ref);
  replacement.conversation.id = `${CHANNEL};messageid=100`;
  state.conversationRefs.set(refCacheKey(BOT, replacement.conversation.id), replacement);
  assert.equal((await f.read({ conversationId: CHANNEL, pageSize: 100, continuationToken: first.continuationToken })).error.code, 'INVALID_CURSOR');
  sibling();
  assert.equal((await f.read({ conversationId: CHANNEL, pageSize: 100, continuationToken: first.continuationToken })).error.code, 'INVALID_CURSOR');
  assert.equal(f.gets.length, 2);
});

test('channel recovery repeats after persisted refs reload without writing fabricated metadata', async (t) => {
  const dir = await mkdtemp(join(process.cwd(), '.test-members-reload-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  for (const withMapping of [false, true]) {
    state.bots.clear();
    const f = channelFixture();
    if (withMapping) sibling();
    const path = join(dir, `${withMapping}.json`);
    const store = new JsonConversationRefsStore(path);
    await store.load();
    for (const ref of state.conversationRefs.values()) await store.upsert(BOT, ref.conversation.id, ref);
    const before = structuredClone([...state.conversationRefs]);
    assert.equal((await f.read()).scope, withMapping ? 'team' : 'channel');
    assert.deepEqual([...state.conversationRefs], before);
    state.conversationRefs = (await new JsonConversationRefsStore(path).load()).refs;
    state.bots.clear();
    getBotState(BOT).socket = f.socket;
    assert.equal((await f.read()).scope, withMapping ? 'team' : 'channel');
    assert.equal(f.gets.length, 2);
    assert.deepEqual([...state.conversationRefs], before);
  }
});

test('old exact bot-scoped personal/groupChat refs can hydrate without new metadata', async () => {
  for (const conversationType of ['personal', 'groupChat']) {
    state.bots.clear();
    const f = fixture();
    delete f.ref.memberContext;
    f.ref.conversation.conversationType = conversationType;
    const result = await f.read();
    assert.equal(result.scope, 'chat');
    assert.equal(result.members.length, 1);
    assert.equal(f.gets.length, 1);
    assert.equal(f.gets[0].url, `v3/conversations/${encodeURIComponent(CONV)}/members`);
    assert.equal(f.ref.memberContext, undefined, 'compatibility context must not rewrite the persisted ref');
  }
});

test('historical legacy-key chats require matching embedded bot, tenant and conversation identity', async () => {
  const f = fixture();
  delete f.ref.memberContext;
  state.conversationRefs.clear();
  state.conversationRefs.set(refCacheKey(undefined, CONV), f.ref);
  assert.equal((await f.read()).members.length, 1);
  assert.equal(f.gets.length, 1);
  for (const mutate of [
    ref => { ref.agent.id = '28:other-bot'; },
    ref => { ref.conversation.tenantId = 'other-tenant'; },
    ref => { ref.conversation.id = 'other-conversation'; },
    ref => { ref.conversation.conversationType = 'channel'; },
  ]) {
    state.bots.clear();
    const denied = fixture();
    delete denied.ref.memberContext;
    mutate(denied.ref);
    state.conversationRefs.clear();
    state.conversationRefs.set(refCacheKey(undefined, CONV), denied.ref);
    assert.equal((await denied.read()).error.code, 'CONTEXT_UNAVAILABLE');
    assert.equal(denied.gets.length, 0);
  }
});

test('old chat compatibility rejects unbound legacy/crossbot refs and incomplete/foreign/channel context', async () => {
  for (const mutate of [
    (f) => { state.conversationRefs.clear(); f.ref.agent.id = '28:other'; state.conversationRefs.set(refCacheKey(undefined, CONV), f.ref); },
    (f) => { state.conversationRefs.clear(); state.conversationRefs.set(refCacheKey('other', CONV), f.ref); },
    (f) => { f.ref.agent.id = '28:other'; },
    (f) => { f.ref.conversation.id = 'other'; },
    (f) => { f.ref.conversation.tenantId = 'other'; },
    (f) => { delete f.ref.conversation.tenantId; },
    (f) => { f.ref.channelId = 'other'; },
    (f) => { f.ref.conversation.conversationType = 'channel'; },
    (f) => { delete f.ref.conversation.conversationType; },
    (f) => { f.ref.serviceUrl = 'http://localhost/'; },
    (f) => { f.ref.serviceUrl = 'https://user:password@smba.trafficmanager.net/amer/'; },
  ]) {
    state.bots.clear();
    const f = fixture();
    delete f.ref.memberContext;
    mutate(f);
    assert.equal((await f.read()).error.code, 'CONTEXT_UNAVAILABLE');
    assert.equal(f.gets.length, 0);
    assert.equal(f.continues.length, 0);
  }
  state.bots.clear();
  const f = fixture({ scope: 'team' });
  delete f.ref.memberContext;
  assert.equal((await f.read({ conversationId: CHANNEL })).error.code, 'CONTEXT_UNAVAILABLE');
  assert.equal(f.gets.length, 0);
});

function foreignLegacyFixture({ channel = false, ...options } = {}) {
  const f = fixture({ data: channel ? { members: [member] } : [member], ...options });
  const id = channel ? POST : '19:historical-meeting@thread.v2';
  const ref = {
    channelId: 'msteams', serviceUrl: f.ref.serviceUrl,
    agent: { id: '28:44444444-4444-4444-4444-444444444444', role: 'agenticUser', name: 'Other bot' },
    user: { id: '29:foreign-user', name: 'Other user' }, activityId: 'foreign-activity',
    conversation: { id, tenantId: TENANT, conversationType: channel ? 'channel' : 'groupChat' },
  };
  state.conversationRefs.set(refCacheKey(undefined, id), ref);
  return { ...f, legacy: ref, id, read: overrides => f.read({ conversationId: id, ...overrides }) };
}

test('legacy read uses current SDK identity and only routing, never foreign agent/user or a persisted rewrite', async (t) => {
  const f = foreignLegacyFixture();
  const before = structuredClone([...state.conversationRefs]);
  const adapter = new CloudAdapter({ clientId: BOT, tenantId: TENANT });
  const identities = [];
  t.mock.method(adapter, 'createConnectorClientWithIdentity', async (identity, activity) => {
    identities.push(identity.aud);
    assert.equal(activity.recipient.id, `28:${BOT}`);
    assert.equal(activity.recipient.role, 'bot');
    assert.notEqual(activity.from?.id, '29:foreign-user');
    assert.notEqual(activity.id, 'foreign-activity');
    return f.connector;
  });
  t.mock.method(adapter, 'createUserTokenClient', async () => ({}));
  adapter.onTurnError = async (_ctx, error) => { throw error; };
  f.layer.adapters.set(BOT, adapter);
  const result = await f.read();
  assert.equal(result.members.length, 1);
  assert.deepEqual(identities, [BOT]);
  assert.equal(f.gets.length, 1);
  assert.equal(f.gets[0].method, 'get');
  assert.equal(f.gets[0].url, `v3/conversations/${encodeURIComponent(f.id)}/members`);
  assert.deepEqual([...state.conversationRefs], before);
});

test('legacy channel compatibility supports exact posts and the existing root association without inventing a team', async () => {
  for (const requested of [POST, CHANNEL]) {
    state.bots.clear();
    state.conversationRefs.clear();
    const f = foreignLegacyFixture({ channel: true });
    assert.equal((await f.read({ conversationId: requested })).scope, 'channel');
    assert.equal(f.gets[0].url, `v3/conversations/${encodeURIComponent(POST)}/pagedmembers`);
    assert.equal(f.continues[0].reference.user, undefined);
    assert.equal(f.continues[0].reference.activityId, undefined);
    assert.equal(f.continues[0].reference.memberContext.teamId, undefined);
    assert.equal(f.sends.length, 0);
    assert.equal((await f.read({ conversationId: `${CHANNEL};messageid=999` })).error.code, 'CONTEXT_UNAVAILABLE');
    assert.equal(f.gets.length, 1);
  }
});

test('legacy routing cannot introduce URLs, tenants, personal contexts, foreign partitions or inconsistent metadata', async () => {
  for (const mutate of [
    f => { f.legacy.serviceUrl = 'https://evil.test/'; },
    f => { f.legacy.serviceUrl += 'another-route/'; },
    f => { f.legacy.serviceUrl = 'http://localhost/'; },
    f => { f.legacy.conversation.tenantId = 'other'; },
    f => { delete f.legacy.conversation.tenantId; },
    f => { f.legacy.conversation.id = 'other'; },
    f => { f.legacy.channelId = 'directline'; },
    f => { f.legacy.conversation.conversationType = 'personal'; },
    f => { delete f.legacy.conversation.conversationType; },
    f => { f.legacy.memberContext = { ...f.ref.memberContext, conversationId: f.id }; },
    f => { state.conversationRefs.delete(refCacheKey(undefined, f.id)); state.conversationRefs.set(refCacheKey('other', f.id), f.legacy); },
    f => { state.conversationRefs.set(refCacheKey(BOT, f.id), f.legacy); },
    f => { state.conversationRefs.delete(refCacheKey(BOT, CONV)); },
    f => { f.ref.agent.id = '28:other'; },
    f => { f.ref.memberContext.tenantId = 'other'; },
    f => { state.conversationRefs.delete(refCacheKey(BOT, CONV)); state.conversationRefs.set(refCacheKey(undefined, CONV), f.ref); },
  ]) {
    state.bots.clear();
    state.conversationRefs.clear();
    const f = foreignLegacyFixture();
    mutate(f);
    assert.equal((await f.read()).error.code, 'CONTEXT_UNAVAILABLE');
    assert.equal(f.gets.length, 0);
    assert.equal(f.continues.length, 0);
  }
});

test('fresh current-bot ref keeps priority over a foreign legacy route for the same conversation', async () => {
  const f = foreignLegacyFixture();
  const current = capture({ conversationId: f.id });
  f.legacy.serviceUrl = 'https://evil.test/';
  assert.equal((await f.read()).members.length, 1);
  assert.equal(f.continues[0].reference.agent, current.agent);
  assert.equal(f.continues[0].reference.serviceUrl, current.serviceUrl);
});

test('root association also prefers the bot-partition post over its legacy copy', async () => {
  const f = foreignLegacyFixture({ channel: true });
  const current = capture({ scope: 'team', conversationId: POST });
  const result = await f.read({ conversationId: CHANNEL });
  assert.equal(result.scope, 'team');
  assert.equal(f.continues[0].reference.agent, current.agent);
  assert.equal(f.gets[0].url, `v3/conversations/${encodeURIComponent(TEAM)}/pagedmembers`);
});

test('legacy compatibility preserves upstream denial/throttling and does not fall back or rewrite refs', async () => {
  for (const [status, code] of [[403, 'FORBIDDEN'], [429, 'RATE_LIMITED'], [404, 'UPSTREAM_FAILED']]) {
    state.bots.clear();
    state.conversationRefs.clear();
    const f = foreignLegacyFixture({ status, headers: { 'retry-after': '2' } });
    const before = structuredClone([...state.conversationRefs]);
    assert.equal((await f.read()).error.code, code);
    assert.equal(f.gets.length, 1);
    assert.equal(f.sends.length, 0);
    assert.deepEqual([...state.conversationRefs], before);
  }
});

test('member MRI matches main safe opaque characters and rejects markup/punctuation', async () => {
  for (const [id, valid] of [
    ['29:AZaz09:_=+/.-', true], ['29:user<at>', false], ['29:user"quote', false],
    ['29:user?query', false], ['29:user#fragment', false], ['29:user%20', false],
    ['29:user\\path', false], ['29:用户', false],
  ]) {
    state.bots.clear();
    const f = fixture({ data: [{ ...member, id }] });
    const result = await f.read();
    if (valid) assert.equal(result.members[0].mri, id);
    else {
      assert.equal(result.error.code, 'NO_USABLE_MEMBERS');
      assert.deepEqual(result.members, []);
      assert.deepEqual(result.memberPage, { received: 1, considered: 1, skipped: 1, bots: 0 });
    }
    assert.equal(f.gets.length, 1);
  }
});

test('sparse reactions and conversation updates retain only same-bot same-conversation team metadata', async (t) => {
  const original = capture({ scope: 'team' });
  assert.equal(original.memberContext.teamId, TEAM);
  const sparse = capture({ sparse: true });
  assert.deepEqual(sparse.memberContext, original.memberContext);
  const update = capture({ sparse: true, type: 'conversationUpdate' });
  assert.deepEqual(update.memberContext, original.memberContext);
  const dir = await mkdtemp(join(process.cwd(), '.test-members-refs-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const path = join(dir, 'refs.json');
  const store = new JsonConversationRefsStore(path);
  await store.load();
  await store.upsert(BOT, CONV, update);
  assert.deepEqual((await new JsonConversationRefsStore(path).load()).refs.get(refCacheKey(BOT, CONV)).memberContext, original.memberContext);
  assert.equal(capture({ sparse: true, botAppId: 'another-bot' }).memberContext, undefined);
  assert.equal(capture({ sparse: true, conversationId: 'another-conversation' }).memberContext, undefined);
  assert.equal(capture({ tenantId: 'foreign' }).memberContext, undefined);
  assert.equal(capture({ sparse: true }).memberContext, undefined);
});

test('cursor cannot cross bot identities even when conversation, tenant and team match', async () => {
  const f = fixture({ scope: 'team', data: { members: [], continuationToken: 'next' } });
  const first = await f.read();
  const otherBot = '44444444-4444-4444-4444-444444444444';
  const otherSocket = new Socket();
  otherSocket.id = 'other-socket';
  getBotState(otherBot).socket = otherSocket;
  capture({ scope: 'team', botAppId: otherBot });
  f.layer.adapters.set(otherBot, f.adapter);
  await handleReadMembers(otherSocket, f.layer, otherBot, TENANT, {
    type: 'readMembers', requestId: 'cross-bot', conversationId: CONV, continuationToken: first.continuationToken,
  });
  assert.equal(otherSocket.frames.at(-1).data.error.code, 'INVALID_CURSOR');
  assert.equal(f.gets.length, 1);
});

test('whole malformed envelopes/cursors stay fatal; all-bad rows are explicit errors; empty and bot-only pages succeed', async () => {
  for (const [scope, data, expected] of [
    ['chat', [], undefined], ['team', { members: [] }, undefined],
    ['team', {}, 'UPSTREAM_MALFORMED'], ['team', { continuationToken: '' }, 'UPSTREAM_MALFORMED'],
    ['chat', { members: [] }, 'UPSTREAM_MALFORMED'], ['team', { members: null }, 'UPSTREAM_MALFORMED'],
    ['chat', [{ id: OID, name: 'Not an MRI' }], 'NO_USABLE_MEMBERS'],
    ['chat', [{ id: '29:user' }], 'NO_USABLE_MEMBERS'],
    ['chat', [{ id: '28:bot' }], undefined], ['team', { members: [{ id: '28:bot' }] }, undefined],
    ['chat', null, 'UPSTREAM_MALFORMED'], ['chat', 'not-json', 'UPSTREAM_MALFORMED'],
    ['team', [], 'UPSTREAM_MALFORMED'], ['team', { members: {} }, 'UPSTREAM_MALFORMED'],
    ['team', { members: [], continuationToken: 123 }, 'UPSTREAM_MALFORMED'],
    ['team', { members: [member, null], continuationToken: {} }, 'UPSTREAM_MALFORMED'],
    ['team', { members: [member], continuationToken: 'bad\ncursor' }, 'UPSTREAM_MALFORMED'],
    ['team', { members: [member], continuationToken: 'x'.repeat(8193) }, 'UPSTREAM_MALFORMED'],
  ]) {
    state.bots.clear();
    const f = fixture({ scope, data });
    const result = await f.read();
    assert.equal(result.error?.code, expected);
    assert.equal(f.gets.length, 1);
    if (!expected || expected === 'NO_USABLE_MEMBERS') {
      assert.deepEqual(result.members, []);
      const rows = scope === 'chat' ? data : data.members;
      assert.deepEqual(result.memberPage, {
        received: rows.length, considered: rows.length,
        skipped: expected ? rows.length : 0, bots: expected ? 0 : rows.length,
      });
    } else {
      assert.equal(result.members, undefined);
      assert.equal(result.memberPage, undefined);
      assert.equal(result.continuationToken, undefined);
    }
  }
});

test('GUID in id never becomes aadOid; undocumented paged objectId is not promoted', async () => {
  const f = fixture({ scope: 'team', data: { members: [{ id: '29:user', name: 'User', objectId: OID }] } });
  assert.deepEqual((await f.read()).members, [{ mri: '29:user', displayName: 'User' }]);
});

test('403 and 429 retain explicit codes and retry-after through real SDK axios interceptors', async () => {
  for (const [status, code] of [[403, 'FORBIDDEN'], [429, 'RATE_LIMITED'], [500, 'UPSTREAM_FAILED']]) {
    state.bots.clear();
    const f = fixture({ status, headers: { 'retry-after': '2' }, data: { secret: 'not-for-client' } });
    const result = await f.read();
    assert.equal(result.error.code, code);
    if (status === 429) assert.equal(result.error.retryAfterMs, 2000);
    assert.equal(result.members, undefined);
    assert.equal(result.memberPage, undefined);
    assert.equal(f.gets.length, 1);
    assert.ok(!JSON.stringify(result).includes('not-for-client'));
  }
});

test('429 Retry-After dates and invalid values retain their existing delay behavior', async (t) => {
  const now = Date.parse('2026-09-07T00:00:00Z');
  t.mock.method(Date, 'now', () => now);
  for (const [retry, delay] of [
    [new Date(now + 5000).toUTCString(), 5000], ['1.5', 1500], ['invalid', 1000],
  ]) {
    state.bots.clear();
    const f = fixture({ status: 429, headers: { 'retry-after': retry }, data: [member, null] });
    const result = await f.read();
    assert.equal(result.error.code, 'RATE_LIMITED');
    assert.equal(result.error.retryAfterMs, delay);
    assert.equal(result.memberPage, undefined);
    assert.equal(result.members, undefined);
    assert.equal(f.gets.length, 1);
  }
});

test('row and byte limits fail explicitly without returning a false complete scan', async () => {
  for (const scope of ['chat', 'team']) {
    for (const rows of [
      Array(10001).fill(member),
      [...Array(200).fill(member), { ...member, extra: 'x'.repeat(2 * 1024 * 1024) }],
    ]) {
      state.bots.clear();
      const f = fixture({ scope, data: scope === 'chat' ? rows : { members: rows } });
      const result = await f.read();
      assert.equal(result.error.code, 'RESPONSE_TOO_LARGE');
      assert.equal(result.members, undefined);
      assert.equal(result.memberPage, undefined);
      assert.equal(f.gets.length, 1);
    }
  }
});

test('SDK swallowed callback/auth failures return explicit failure, never success or sendActivity', async () => {
  const f = fixture({ skipCallback: true });
  assert.equal((await f.read()).error.code, 'UPSTREAM_FAILED');
  assert.equal(f.gets.length, 0);
  assert.equal(f.sends.length, 0);
});

test('chat cursors are rejected; rate/concurrency guards stop duplicate GETs per bot', async () => {
  const f = fixture();
  assert.equal((await f.read({ continuationToken: 'anything' })).error.code, 'BAD_REQUEST');
  let release;
  const gate = new Promise((resolve) => { release = resolve; });
  f.connector.axiosInstance.defaults.adapter = async (config) => {
    f.gets.push(config);
    await gate;
    return { data: [], status: 200, headers: {}, config };
  };
  const pending = f.read();
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal((await f.read({ requestId: 'second' })).error.code, 'RATE_LIMITED');
  assert.equal(f.gets.length, 1);
  release();
  await pending;
  assert.equal((await f.read()).error.code, 'RATE_LIMITED');
});

test('deadline aborts a stalled read with TIMEOUT and prevents a late authentication GET', async (t) => {
  t.mock.timers.enable({ apis: ['setTimeout'] });
  const f = fixture();
  let release;
  const gate = new Promise((resolve) => { release = resolve; });
  const proceed = f.adapter.continueConversation;
  f.adapter.continueConversation = async (...args) => { await gate; return proceed(...args); };
  const pending = f.read();
  t.mock.timers.tick(15001);
  assert.equal((await pending).error.code, 'TIMEOUT');
  release();
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(f.gets.length, 0);
  assert.equal(f.sends.length, 0);
});

test('upstream timeout rejects explicitly and a replaced socket cannot initiate a GET', async () => {
  const f = fixture();
  f.connector.axiosInstance.defaults.adapter = async (config) => {
    f.gets.push(config);
    throw Object.assign(new Error('timeout'), { code: 'ECONNABORTED', config });
  };
  assert.equal((await f.read()).error.code, 'TIMEOUT');
  assert.equal(f.gets.length, 1);
  getBotState(BOT).socket = { id: 'replacement' };
  assert.equal((await f.read()).error.code, 'FORBIDDEN');
  assert.equal(f.gets.length, 1);
});

async function mounted(f) {
  const ns = {
    name: '/twin',
    use(fn) { this.middleware = fn; },
    on(_event, fn) { this.connection = fn; },
  };
  const bot = { botAppId: BOT, ownerOid: OID, status: 'active' };
  const repo = { reload: async () => {}, getByBotAppId: (id) => id === BOT ? bot : null };
  mountTwinNamespace(ns, {
    tenantId: TENANT, audience: 'resource', requiredScope: 'twin.connect',
    repo, getLayer: () => f.layer,
    joseVerifier: async () => ({ tid: TENANT, oid: OID, scp: 'twin.connect' }),
  });
  assert.equal(await new Promise((resolve) => ns.middleware(f.socket, resolve)), undefined);
  ns.connection(f.socket);
  const request = async (msg = {}) => {
    const result = once(f.socket, 'membersResult');
    f.socket.emit('readMembers', { type: 'readMembers', requestId: 'ws-1', conversationId: CONV, ...msg });
    return (await result)[0];
  };
  return { bot, repo, request };
}

test('authenticated WS dispatches one read and keeps existing sendActivity behavior unchanged', async () => {
  const f = fixture();
  const ws = await mounted(f);
  assert.deepEqual(f.socket.frames.find(frame => frame.event === 'relayCapabilities').data, ['chat-threads-v1', 'owner-targeted-cards-v1', 'owner-targeted-card-delete-v1', 'native-permission-cards-v1', 'native-elicitation-cards-v1', 'guardrail-setup-cards-v1', 'owner-personal-setup-cards-v1', 'peer-delivery-receipts-v1', 'teams-command-cards-v1', 'teams-command-suggested-actions-v1', 'bot-state-v1']);
  assert.equal((await ws.request()).requestId, 'ws-1');
  assert.equal(f.gets.length, 1);
  const sent = once(f.socket, 'sendResult');
  f.socket.emit('sendActivity', { type: 'sendActivity', requestId: 'send-1', conversationId: CONV, activity: { type: 'message', text: 'existing path' } });
  assert.equal((await sent)[0].messageId, 'sent-1');
  assert.equal(f.sends.length, 1);
  assert.equal(f.gets.length, 1);
});

test('WS rejects inactive/disabled/owner-changed sockets and answers registry failures explicitly', async () => {
  const cases = [
    [(f) => { f.socket.connected = false; }, 'FORBIDDEN'],
    [() => { getBotState(BOT).socket = { id: 'replacement' }; }, 'FORBIDDEN'],
    [(_f, ws) => { ws.bot.status = 'disabled'; }, 'FORBIDDEN'],
    [(_f, ws) => { ws.bot.ownerOid = 'different-owner'; }, 'FORBIDDEN'],
    [(_f, ws) => { ws.repo.reload = async () => { throw new Error('offline'); }; }, 'AUTH_UNAVAILABLE'],
  ];
  for (const [mutate, code] of cases) {
    state.bots.clear();
    const f = fixture();
    const ws = await mounted(f);
    mutate(f, ws);
    assert.equal((await ws.request()).error.code, code);
    assert.equal(f.gets.length, 0);
  }
});
