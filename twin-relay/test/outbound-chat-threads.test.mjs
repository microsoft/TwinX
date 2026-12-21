// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { Activity } from '@microsoft/agents-activity';
import { CloudAdapter, ConnectorClient } from '@microsoft/agents-hosting';
import { handleOutbound, handleUpdate, handleDelete } from '../dist/relay/outbound.js';
import { captureMemberContext } from '../dist/relay/members.js';
import { refCacheKey } from '../dist/relay/refs-store.js';
import { state } from '../dist/relay/state.js';
import { messageStats } from '../dist/shared/message-stats.js';

const BOT = 'aaaaaaaa-1111-4111-8111-111111111111';
const OTHER = 'bbbbbbbb-2222-4222-8222-222222222222';
const TENANT = 'dddddddd-4444-4444-8444-444444444444';
const CHAT = '19:chat@thread.v2';
const SERVICE = 'https://smba.trafficmanager.net/amer/';
const TOKEN = 'synthetic-private-connector-token';

function fixture(t, { personal = false, response = { status: 201, data: { id: '12345' } }, skipCallback = false } = {}) {
  state.conversationRefs.clear();
  const parent = personal ? 'a:personal-bot-conversation' : CHAT;
  const inbound = Activity.fromObject({
    type: 'message', id: 'inbound-activity', channelId: 'msteams', serviceUrl: SERVICE,
    from: { id: '29:observed-user', name: 'User' }, recipient: { id: `28:${BOT}`, name: 'Bot', role: 'bot' },
    conversation: { id: parent, tenantId: TENANT, conversationType: personal ? 'personal' : 'groupChat', name: 'Observed' },
    channelData: { tenant: { id: TENANT }, chat: { id: CHAT } },
  });
  const ref = captureMemberContext(inbound, BOT, TENANT, inbound.getConversationReference());
  state.conversationRefs.set(refCacheKey(BOT, parent), ref);
  const frames = [], requests = [], creates = [], continues = [], adapterErrors = [];
  const connector = ConnectorClient.createClientWithToken(SERVICE, TOKEN);
  const transport = async config => {
    requests.push(config);
    if (response instanceof Error) throw response;
    return { ...response, headers: {}, statusText: '', config };
  };
  connector.axiosInstance.defaults.adapter = transport;
  const create = connector.axiosInstance.create.bind(connector.axiosInstance);
  t.mock.method(connector.axiosInstance, 'create', options => {
    creates.push(options);
    return create({ ...options, adapter: transport });
  });
  const adapter = new CloudAdapter({ clientId: BOT, tenantId: TENANT });
  t.mock.method(adapter, 'createConnectorClientWithIdentity', async () => connector);
  t.mock.method(adapter, 'createUserTokenClient', async () => ({}));
  const proceed = adapter.continueConversation.bind(adapter);
  t.mock.method(adapter, 'continueConversation', async (bot, reference, callback) => {
    continues.push({ bot, reference });
    if (!skipCallback) await proceed(bot, reference, callback);
  });
  adapter.onTurnError = async (_ctx, error) => { adapterErrors.push(error); };
  const layer = { adapters: new Map([[BOT, adapter]]), authConfig: { tenantId: TENANT } };
  const repo = { getByBotAppId: () => ({ botAppId: BOT }) };
  const socket = { emit: (event, payload) => frames.push({ event, payload }) };
  const send = async (overrides = {}) => {
    await handleOutbound(socket, layer, repo, BOT, {
      type: 'sendActivity', requestId: 'send-1', conversationId: parent,
      serviceUrl: 'https://untrusted.invalid/', tenantId: 'untrusted-tenant',
      recipient: { id: '29:untrusted' }, conversationName: 'Untrusted name',
      chatThread: { chatId: CHAT, rootMessageId: 'root/123' },
      activity: { type: 'message', text: 'Reply', textFormat: 'plain' }, ...overrides,
    });
    assert.equal(state.outboundInFlight, 0);
    assert.equal(adapterErrors.length, 0, 'raw errors cannot reach adapter hooks');
    return frames.at(-1).payload;
  };
  return { parent, inbound, ref, layer, repo, socket, connector, creates, continues, requests, frames, send };
}

test('group reply uses authenticated parent and exact encoded replyChains path, counts one send', async t => {
  const f = fixture(t);
  const stats = t.mock.method(messageStats, 'record', () => {});
  const attachments = [{ contentType: 'application/vnd.microsoft.card.adaptive', content: { type: 'AdaptiveCard', body: [] } }];
  const result = await f.send({ activity: { type: 'message', text: 'Card reply', attachments, importance: 'high' } });
  assert.deepEqual(result, { type: 'sendResult', requestId: 'send-1', messageId: '12345', upstreamStatus: 201 });
  assert.equal(f.requests.length, 1);
  assert.equal(f.requests[0].method, 'post');
  assert.equal(f.requests[0].url, `v3/conversations/${encodeURIComponent(CHAT)}/replyChains/root%2F123`);
  assert.equal(f.requests[0].baseURL, SERVICE);
  assert.equal(f.requests[0].maxRedirects, 0);
  assert.deepEqual(f.creates, [{ adapter: 'http' }]);
  const body = JSON.parse(f.requests[0].data);
  assert.equal(body.text, 'Card reply');
  assert.equal(body.importance, 'high');
  assert.deepEqual(body.attachments, attachments);
  assert.equal(f.continues[0].bot, BOT);
  assert.equal(f.continues[0].reference.conversation.id, CHAT);
  assert.equal(f.continues[0].reference.conversation.name, 'Observed');
  assert.deepEqual(stats.mock.calls.map(call => call.arguments), [[BOT, 'teams', 'sent']]);
});

test('no root explicitly posts a new root; activity cannot override route, identity or audience', async t => {
  const f = fixture(t);
  f.connector.axiosInstance.interceptors.request.use(() => { throw new Error('SDK interceptor must not run'); });
  const sent = await f.send({
    chatThread: { chatId: CHAT },
    activity: {
      type: 'message', text: 'New root', id: 'foreign-id', replyToId: 'foreign-root',
      from: { id: `28:${OTHER}` }, recipient: { id: 'foreign-user', isTargeted: true },
      conversation: { id: 'foreign-conversation' }, channelId: 'foreign-channel',
      serviceUrl: 'https://foreign.invalid/', relatesTo: { conversation: { id: 'foreign' } },
      channelData: { tenant: { id: 'foreign' }, chat: { id: 'foreign' }, team: { id: 'foreign' },
        channel: { id: 'foreign' }, onBehalfOf: [{ itemid: 0 }], isTargetedActivity: true,
        notification: { alert: false }, feedbackLoopEnabled: true },
    },
  });
  assert.equal(sent.messageId, '12345');
  assert.equal(f.requests[0].url, `v3/conversations/${encodeURIComponent(CHAT)}/activities`);
  const body = JSON.parse(f.requests[0].data);
  for (const key of ['from', 'recipient', 'channelId', 'conversation', 'replyToId', 'id', 'relatesTo', 'serviceUrl']) {
    assert.equal(body[key], undefined);
  }
  assert.deepEqual(body.channelData, { notification: { alert: false }, feedbackLoopEnabled: true });
  assert.ok(!JSON.stringify(body).includes('foreign'));
});

test('personal chat uses captured physical chat ID, not its Bot Framework parent ID', async t => {
  const f = fixture(t, { personal: true });
  assert.equal(f.ref.memberContext.chatId, CHAT);
  assert.equal((await f.send()).messageId, '12345');
  assert.equal(f.continues[0].reference.conversation.id, f.parent);
  assert.equal(f.requests[0].url, `v3/conversations/${encodeURIComponent(CHAT)}/replyChains/root%2F123`);
  assert.equal(JSON.parse(f.requests[0].data).conversation, undefined);
});

test('thread typing accepts a bodyless 202 without claiming a message was sent', async t => {
  const f = fixture(t, { response: { status: 202, data: '' } });
  const stats = t.mock.method(messageStats, 'record', () => {});
  const result = await f.send({ activity: { type: 'typing' } });
  assert.equal(result.upstreamStatus, 202);
  assert.equal(result.error, undefined);
  assert.equal(result.messageId, undefined);
  assert.match(f.requests[0].url, /\/replyChains\//);
  assert.equal(stats.mock.callCount(), 0);
});

test('missing, legacy, foreign, child and mismatched physical refs fail closed before Connector', async t => {
  const cases = [
    f => state.conversationRefs.clear(),
    f => { state.conversationRefs.clear(); state.conversationRefs.set(refCacheKey(undefined, f.parent), f.ref); },
    f => { f.ref.agent.id = `28:${OTHER}`; },
    f => { f.ref.conversation.id = 'foreign'; },
    f => { f.ref.conversation.tenantId = 'foreign'; },
    f => { f.ref.memberContext.botAppId = OTHER; },
    f => { f.ref.memberContext.tenantId = 'foreign'; },
    f => { f.ref.memberContext.conversationId = 'foreign'; },
    f => { f.ref.serviceUrl = 'http://untrusted.invalid/'; },
    f => { f.ref.conversation.conversationType = 'channel'; },
    f => { f.ref.conversation.conversationType = 'personal'; delete f.ref.memberContext; },
    f => { f.ref.conversation.conversationType = 'personal'; f.ref.memberContext.chatId = 'foreign'; },
  ];
  for (const mutate of cases) {
    const f = fixture(t);
    mutate(f);
    assert.equal((await f.send()).error.code, 'NO_CONVERSATION_REF');
    assert.equal(f.continues.length, 0);
    assert.equal(f.requests.length, 0);
  }
  const f = fixture(t);
  assert.equal((await f.send({ chatThread: { chatId: 'foreign' } })).error.code, 'NO_CONVERSATION_REF');
  assert.equal((await f.send({ conversationId: `${CHAT};messageid=synthetic-child` })).error.code, 'NO_CONVERSATION_REF');
  assert.equal(f.requests.length, 0);
});

test('Connector 400 preserves sanitized error/status, counts no success, never retries or falls back', async t => {
  const f = fixture(t, { response: { status: 400, data: { error: {
    code: 'ServiceError', message: `Unknown\nBearer ${TOKEN} https://private.invalid/?token=private`,
  } } } });
  const stats = t.mock.method(messageStats, 'record', () => {});
  const result = await f.send();
  assert.equal(result.upstreamStatus, 400);
  assert.equal(result.error.code, 'SEND_FAILED');
  assert.equal(result.error.httpStatus, 400);
  assert.equal(result.error.connectorCode, 'ServiceError');
  assert.match(result.error.message, /^Unknown /);
  assert.doesNotMatch(JSON.stringify(result), /synthetic-private|private.invalid|token=|\n/);
  assert.equal(f.requests.length, 1);
  assert.match(f.requests[0].url, /\/replyChains\//);
  assert.equal(stats.mock.callCount(), 0);
});

test('invalid input, unconfirmed success, missing callback, and transport errors never become success', async t => {
  const f = fixture(t);
  for (const chatThread of [null, [], {}, { chatId: CHAT, rootMessageId: '' },
    { chatId: CHAT, rootMessageId: 123 }, { chatId: CHAT, serviceUrl: SERVICE }]) {
    assert.equal((await f.send({ chatThread })).error.code, 'BAD_REQUEST');
  }
  assert.equal(f.requests.length, 0);
  for (const options of [
    { response: { status: 201, data: {} } },
    { response: new Error(`raw credentials ${TOKEN}`) },
    { skipCallback: true },
  ]) {
    const f = fixture(t, options);
    const result = await f.send();
    assert.equal(result.error.code, 'SEND_FAILED');
    assert.equal(result.messageId, undefined);
    assert.doesNotMatch(JSON.stringify(result), /synthetic-private/);
    assert.ok(f.requests.length <= 1);
  }
});

test('known group/personal thread message edits and deletes retain ordinary parent /activities shape', async t => {
  for (const personal of [false, true]) {
    const f = fixture(t, { personal, response: { status: 200, data: { id: '12345' } } });
    const base = { requestId: 'modify', conversationId: f.parent, messageId: '12345', serviceUrl: SERVICE };
    await handleUpdate(f.socket, f.layer, f.repo, BOT, { ...base, activity: { type: 'message', text: 'Edited' } });
    assert.equal(f.frames.at(-1).payload.messageId, '12345');
    await handleDelete(f.socket, f.layer, f.repo, BOT, base);
    assert.equal(f.frames.at(-1).payload.messageId, '12345');
    assert.equal(f.requests.length, 2);
    assert.deepEqual(f.requests.map(r => r.method), ['put', 'delete']);
    for (const request of f.requests) {
      assert.equal(decodeURIComponent(request.url), `v3/conversations/${f.parent}/activities/12345`);
    }
    assert.equal(JSON.parse(f.requests[0].data).text, 'Edited');
  }
});

test('explicit group/personal edits and deletes use physical chat activities path, trusted parent and no send stats', async t => {
  const stats = t.mock.method(messageStats, 'record', () => {});
  for (const personal of [false, true]) {
    const f = fixture(t, { personal, response: { status: 204, data: '' } });
    const base = { requestId: 'modify', conversationId: f.parent, messageId: 'known/message',
      serviceUrl: 'https://untrusted.invalid/', tenantId: 'untrusted',
      chatThread: { chatId: CHAT, rootMessageId: 'unused-root' } };
    const attachments = [{ contentType: 'application/vnd.microsoft.card.adaptive', content: { type: 'AdaptiveCard' } }];
    await handleUpdate(f.socket, f.layer, f.repo, BOT, { ...base,
      activity: { type: 'message', id: 'untrusted-message', replyToId: 'untrusted-root',
        conversation: { id: 'untrusted-chat' }, from: { id: `28:${OTHER}` }, text: 'Edited', attachments } });
    assert.equal(f.frames.at(-1).payload.messageId, base.messageId);
    await handleDelete(f.socket, f.layer, f.repo, BOT, base);
    assert.equal(f.frames.at(-1).payload.messageId, base.messageId);
    assert.equal(f.requests.length, 2);
    assert.deepEqual(f.requests.map(r => r.method), ['put', 'delete']);
    for (const request of f.requests) {
      assert.equal(request.url, `v3/conversations/${encodeURIComponent(CHAT)}/activities/known%2Fmessage`);
    }
    assert.ok(f.continues.every(call => call.reference.conversation.id === f.parent));
    const edited = JSON.parse(f.requests[0].data);
    assert.equal(edited.id, base.messageId);
    assert.equal(edited.text, 'Edited');
    assert.deepEqual(edited.attachments, attachments);
    assert.equal(edited.replyToId, undefined);
    assert.equal(edited.conversation, undefined);
    assert.equal(edited.from, undefined);
    assert.equal(f.requests[1].data, undefined);
    assert.equal(state.outboundInFlight, 0);
  }
  assert.equal(stats.mock.callCount(), 0);
});

test('explicit update/delete reject foreign refs and surface Connector 400 without alternate routes', async t => {
  for (const handler of [handleUpdate, handleDelete]) {
    const f = fixture(t, { personal: true, response: { status: 400, data: {
      error: { code: 'ServiceError', message: 'Unknown' },
    } } });
    const request = { requestId: 'modify', conversationId: f.parent, messageId: '12345', serviceUrl: SERVICE,
      chatThread: { chatId: CHAT, rootMessageId: '123' }, activity: { type: 'message', text: 'Edited' } };
    await handler(f.socket, f.layer, f.repo, BOT, request);
    assert.deepEqual(f.frames.at(-1).payload.error, {
      code: 'SEND_FAILED', connectorCode: 'ServiceError', message: 'Unknown', httpStatus: 400,
    });
    assert.equal(f.requests.length, 1);
    assert.equal(f.requests[0].url, `v3/conversations/${encodeURIComponent(CHAT)}/activities/12345`);
    f.ref.memberContext.chatId = 'foreign-chat';
    await handler(f.socket, f.layer, f.repo, BOT, request);
    assert.equal(f.frames.at(-1).payload.error.code, 'NO_CONVERSATION_REF');
    assert.equal(f.requests.length, 1);
  }
});
