// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { Activity } from '@microsoft/agents-activity';
import { CloudAdapter, ConnectorClient } from '@microsoft/agents-hosting';
import {
  handleOutbound,
  handleUpdate,
  handleDelete,
  handleReaction,
} from '../dist/relay/outbound.js';
import { captureMemberContext } from '../dist/relay/members.js';
import { refCacheKey } from '../dist/relay/refs-store.js';
import { state } from '../dist/relay/state.js';
import { log } from '../dist/shared/log.js';

const BOT = 'aaaaaaaa-1111-4111-8111-111111111111';
const TENANT = 'dddddddd-4444-4444-8444-444444444444';
const CHAT = '19:chat-diag@thread.v2';
const SERVICE = 'https://smba.trafficmanager.net/amer/';
const TOKEN = 'synthetic-connector-token';

function setupRelayFixture(t, { sendResponse = { id: 'msg-100' }, httpResponse = { status: 201, data: { id: 'ct-200' } }, failSend = false } = {}) {
  state.conversationRefs.clear();
  state.bots.clear();

  const inbound = Activity.fromObject({
    type: 'message', id: 'inbound-1', channelId: 'msteams', serviceUrl: SERVICE,
    from: { id: '29:observed-user', name: 'User' }, recipient: { id: `28:${BOT}`, name: 'Bot', role: 'bot' },
    conversation: { id: CHAT, tenantId: TENANT, conversationType: 'groupChat', name: 'Observed' },
    channelData: { tenant: { id: TENANT }, chat: { id: CHAT } },
  });
  const ref = captureMemberContext(inbound, BOT, TENANT, inbound.getConversationReference());
  state.conversationRefs.set(refCacheKey(BOT, CHAT), ref);

  const connector = ConnectorClient.createClientWithToken(SERVICE, TOKEN);
  const transport = async config => ({ ...httpResponse, headers: {}, statusText: '', config });
  connector.axiosInstance.defaults.adapter = transport;
  const origCreate = connector.axiosInstance.create.bind(connector.axiosInstance);
  t.mock.method(connector.axiosInstance, 'create', options => origCreate({ ...options, adapter: transport }));

  const adapter = new CloudAdapter({ clientId: BOT, tenantId: TENANT });
  t.mock.method(adapter, 'createConnectorClientWithIdentity', async () => connector);
  t.mock.method(adapter, 'createUserTokenClient', async () => ({}));
  t.mock.method(adapter, 'continueConversation', async (_bot, _ref, callback) => {
    const turnState = new Map([[adapter.ConnectorClientKey, connector]]);
    const ctx = {
      turnState,
      sendActivity: async () => {
        if (failSend) throw new Error('simulated send failure');
        return sendResponse;
      },
      updateActivity: async () => ({ id: 'msg-updated' }),
      deleteActivity: async () => {},
    };
    await callback(ctx);
  });

  const layer = { adapters: new Map([[BOT, adapter]]), authConfig: { tenantId: TENANT } };
  const repo = { getByBotAppId: () => ({ botAppId: BOT, displayName: 'FixtureBot' }) };
  return { layer, repo, ref };
}

test('outbound result logs record socketConnected at emitResult time across connected and disconnected sockets', async t => {
  const entries = [];
  t.mock.method(log, 'info', (message, fields) => entries.push({ level: 'info', message, fields }));
  t.mock.method(log, 'warn', (message, fields) => entries.push({ level: 'warn', message, fields }));

  const connectedFix = setupRelayFixture(t);
  const connectedSocket = { connected: true, emit: () => {} };
  await handleOutbound(connectedSocket, connectedFix.layer, connectedFix.repo, BOT, {
    type: 'sendActivity', requestId: 'sc-ok', conversationId: CHAT,
    activity: { type: 'message', text: 'hello' },
  });
  await handleOutbound(connectedSocket, connectedFix.layer, connectedFix.repo, BOT, {
    type: 'sendActivity', requestId: 'sc-chat', conversationId: CHAT,
    chatThread: { chatId: CHAT, rootMessageId: 'root-1' },
    activity: { type: 'message', text: 'thread reply' },
  });
  await handleUpdate(connectedSocket, connectedFix.layer, connectedFix.repo, BOT, {
    type: 'updateActivity', requestId: 'sc-upd', conversationId: CHAT, messageId: 'msg-100',
    activity: { type: 'message', text: 'edited' },
  });
  await handleDelete(connectedSocket, connectedFix.layer, connectedFix.repo, BOT, {
    type: 'deleteActivity', requestId: 'sc-del', conversationId: CHAT, messageId: 'msg-100',
  });
  await handleReaction(connectedSocket, connectedFix.layer, connectedFix.repo, BOT, {
    type: 'reactActivity', requestId: 'sc-react', conversationId: CHAT, activityId: 'msg-100',
    reactionType: 'like', op: 'add',
  });

  // Disconnect mid-send before emitResult fires (reproduces Relay ping-timeout / socket-drop window).
  const droppedFix = setupRelayFixture(t);
  const droppedSocket = { connected: true, emit: () => {} };
  const origContinue = droppedFix.layer.adapters.get(BOT).continueConversation;
  droppedFix.layer.adapters.get(BOT).continueConversation = async (botId, ref, cb) => {
    await origContinue(botId, ref, async ctx => {
      const origSend = ctx.sendActivity;
      ctx.sendActivity = async act => {
        const res = await origSend(act);
        droppedSocket.connected = false;
        return res;
      };
      await cb(ctx);
    });
  };
  await handleOutbound(droppedSocket, droppedFix.layer, droppedFix.repo, BOT, {
    type: 'sendActivity', requestId: 'sc-drop', conversationId: CHAT,
    activity: { type: 'message', text: 'dropped before sendResult' },
  });

  const failFix = setupRelayFixture(t, { failSend: true });
  const closedSocket = { connected: false, emit: () => {} };
  await handleOutbound(closedSocket, failFix.layer, failFix.repo, BOT, {
    type: 'sendActivity', requestId: 'sc-fail', conversationId: CHAT,
    activity: { type: 'message', text: 'failed on closed socket' },
  });
  await handleOutbound(closedSocket, failFix.layer, failFix.repo, BOT, {
    type: 'sendActivity', requestId: 'sc-noref', conversationId: '19:missing@thread.v2',
    activity: { type: 'message', text: 'no ref' },
  });

  const byReq = req => entries.find(e => e.fields?.req === req);
  assert.equal(byReq('sc-ok')?.fields.socketConnected, true);
  assert.equal(byReq('sc-chat')?.fields.socketConnected, true);
  assert.equal(byReq('sc-upd')?.fields.socketConnected, true);
  assert.equal(byReq('sc-del')?.fields.socketConnected, true);
  assert.equal(byReq('sc-react')?.fields.socketConnected, true);
  assert.equal(byReq('sc-drop')?.message, '[outbound] ok');
  assert.equal(byReq('sc-drop')?.fields.socketConnected, false);
  assert.equal(byReq('sc-fail')?.message, '[outbound] SEND_FAILED');
  assert.equal(byReq('sc-fail')?.fields.socketConnected, false);
  assert.equal(byReq('sc-noref')?.message, '[outbound] no ref');
  assert.equal(byReq('sc-noref')?.fields.socketConnected, false);
});
