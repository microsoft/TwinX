// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { Activity } from '@microsoft/agents-activity';
import { CloudAdapter, ConnectorClient } from '@microsoft/agents-hosting';

import {
  AI_GENERATED_CONTENT,
  SCHEMA_ORG_MESSAGE_TYPE,
  attachAiGeneratedLabel,
} from '../dist/relay/ai-label.js';
import { handleOutbound, handleUpdate } from '../dist/relay/outbound.js';
import { captureMemberContext } from '../dist/relay/members.js';
import { refCacheKey } from '../dist/relay/refs-store.js';
import { state } from '../dist/relay/state.js';

const BOT = 'aaaaaaaa-1111-4111-8111-111111111111';
const TENANT = 'dddddddd-4444-4444-8444-444444444444';
const CHAT = '19:ai-label-chat@thread.v2';
const SERVICE = 'https://smba.trafficmanager.net/amer/';

const EXPECTED_AI_ENTITY = {
  type: SCHEMA_ORG_MESSAGE_TYPE,
  '@type': 'Message',
  '@context': 'https://schema.org',
  '@id': '',
  additionalType: [AI_GENERATED_CONTENT],
};

test('attachAiGeneratedLabel adds schema.org/Message entity without mutating input', () => {
  const input = { type: 'message', text: 'Hello from Twin' };
  const snapshot = structuredClone(input);
  const out = attachAiGeneratedLabel(input);

  assert.deepEqual(input, snapshot);
  assert.deepEqual(out.entities, [EXPECTED_AI_ENTITY]);
  // Verify @microsoft/agents-activity preserves every required Teams field.
  const parsed = Activity.fromObject(out);
  assert.deepEqual(parsed.entities, [EXPECTED_AI_ENTITY]);
});

test('attachAiGeneratedLabel preserves human mentions and merges into an existing root Message entity', () => {
  const humanMention = { type: 'mention', text: '<at>Alice</at>', mentioned: { id: '29:alice', name: 'Alice' } };
  const existingRoot = {
    type: SCHEMA_ORG_MESSAGE_TYPE,
    '@type': 'Message',
    '@context': 'https://schema.org',
    usageInfo: { '@type': 'CreativeWork', name: 'General' },
    additionalType: ['CustomMarker'],
  };
  const input = { type: 'message', text: '<at>Alice</at> summary', entities: [humanMention, existingRoot] };
  const out = attachAiGeneratedLabel(input);

  const rootEntities = out.entities.filter(e => e.type === SCHEMA_ORG_MESSAGE_TYPE);
  assert.equal(rootEntities.length, 1, 'Teams requires at most one root Message entity');
  assert.deepEqual(out.entities[0], humanMention);
  assert.deepEqual(rootEntities[0], {
    ...existingRoot,
    '@id': '',
    additionalType: ['CustomMarker', AI_GENERATED_CONTENT],
  });

  // Idempotent: calling twice never duplicates AIGeneratedContent.
  const twice = attachAiGeneratedLabel(out);
  assert.deepEqual(twice.entities, out.entities);
});

test('attachAiGeneratedLabel skips non-message activities such as typing indicators', () => {
  const typing = { type: 'typing' };
  assert.equal(attachAiGeneratedLabel(typing), typing);
  assert.equal('entities' in typing, false);
});

test('handleOutbound attaches AI label on messages and Adaptive Cards, but skips typing', async () => {
  const sent = [];
  const adapter = {
    async continueConversation(_botId, _ref, handler) {
      await handler({
        async sendActivity(activity) {
          sent.push(structuredClone(activity));
          return activity.type === 'typing' ? {} : { id: `msg-${sent.length}` };
        },
      });
    },
  };
  const layer = { adapters: new Map([[BOT, adapter]]) };
  const repo = { getByBotAppId: () => ({ botAppId: BOT }) };
  const socket = { emit: () => {} };

  const baseReq = {
    conversationId: CHAT,
    serviceUrl: SERVICE,
  };

  // 1. Plain message with human mention
  const humanMention = { type: 'mention', text: '<at>Bob</at>', mentioned: { id: '29:bob', name: 'Bob' } };
  const originalActivity = { type: 'message', text: '<at>Bob</at> hi', entities: [humanMention] };
  await handleOutbound(socket, layer, repo, BOT, {
    ...baseReq,
    requestId: 'req-msg',
    activity: originalActivity,
  });
  assert.deepEqual(sent[0].entities, [humanMention, EXPECTED_AI_ENTITY]);
  assert.deepEqual(originalActivity.entities, [humanMention], 'caller activity stays unmutated');

  // 2. Adaptive Card message
  await handleOutbound(socket, layer, repo, BOT, {
    ...baseReq,
    requestId: 'req-card',
    activity: {
      type: 'message',
      attachments: [{ contentType: 'application/vnd.microsoft.card.adaptive', content: { type: 'AdaptiveCard', body: [] } }],
    },
  });
  assert.deepEqual(sent[1].entities, [EXPECTED_AI_ENTITY]);

  // 3. Typing indicator
  await handleOutbound(socket, layer, repo, BOT, {
    ...baseReq,
    requestId: 'req-typing',
    activity: { type: 'typing' },
  });
  assert.equal(sent[2].type, 'typing');
  assert.equal(sent[2].entities, undefined);
});

test('handleUpdate preserves AI label on edited messages', async () => {
  const updated = [];
  const adapter = {
    async continueConversation(_botId, _ref, handler) {
      await handler({
        async updateActivity(activity) {
          updated.push(structuredClone(activity));
          return { id: activity.id };
        },
      });
    },
  };
  const layer = { adapters: new Map([[BOT, adapter]]) };
  const repo = { getByBotAppId: () => ({ botAppId: BOT }) };
  const socket = { emit: () => {} };

  await handleUpdate(socket, layer, repo, BOT, {
    requestId: 'upd-1',
    conversationId: CHAT,
    serviceUrl: SERVICE,
    messageId: 'existing-msg-1',
    activity: { type: 'message', text: 'Updated answer' },
  });

  assert.equal(updated.length, 1);
  assert.equal(updated[0].id, 'existing-msg-1');
  assert.deepEqual(updated[0].entities, [EXPECTED_AI_ENTITY]);
});

test('chat-thread send and update attach AI label while chat-thread typing stays clean', async t => {
  state.conversationRefs.clear();
  const inbound = Activity.fromObject({
    type: 'message', id: 'in-1', channelId: 'msteams', serviceUrl: SERVICE,
    from: { id: '29:user', name: 'User' }, recipient: { id: `28:${BOT}`, name: 'Bot', role: 'bot' },
    conversation: { id: CHAT, tenantId: TENANT, conversationType: 'groupChat', name: 'Chat' },
    channelData: { tenant: { id: TENANT }, chat: { id: CHAT } },
  });
  state.conversationRefs.set(refCacheKey(BOT, CHAT), captureMemberContext(inbound, BOT, TENANT, inbound.getConversationReference()));

  const bodies = [];
  const connector = ConnectorClient.createClientWithToken(SERVICE, 'synthetic-token');
  const transport = async config => {
    bodies.push({ method: config.method, data: config.data ? JSON.parse(config.data) : undefined });
    return { status: 201, data: { id: 'thread-msg-1' }, headers: {}, statusText: '', config };
  };
  connector.axiosInstance.defaults.adapter = transport;
  const create = connector.axiosInstance.create.bind(connector.axiosInstance);
  t.mock.method(connector.axiosInstance, 'create', options => create({ ...options, adapter: transport }));
  const adapter = new CloudAdapter({ clientId: BOT, tenantId: TENANT });
  t.mock.method(adapter, 'createConnectorClientWithIdentity', async () => connector);
  t.mock.method(adapter, 'createUserTokenClient', async () => ({}));

  const layer = { adapters: new Map([[BOT, adapter]]), authConfig: { tenantId: TENANT } };
  const repo = { getByBotAppId: () => ({ botAppId: BOT }) };
  const socket = { emit: () => {} };

  await handleOutbound(socket, layer, repo, BOT, {
    type: 'sendActivity', requestId: 'ct-send', conversationId: CHAT,
    chatThread: { chatId: CHAT, rootMessageId: 'root-1' },
    activity: { type: 'message', text: 'Thread reply' },
  });
  await handleUpdate(socket, layer, repo, BOT, {
    type: 'updateActivity', requestId: 'ct-upd', conversationId: CHAT, messageId: 'thread-msg-1',
    chatThread: { chatId: CHAT, rootMessageId: 'root-1' },
    activity: { type: 'message', text: 'Edited thread reply' },
  });
  await handleOutbound(socket, layer, repo, BOT, {
    type: 'sendActivity', requestId: 'ct-typing', conversationId: CHAT,
    chatThread: { chatId: CHAT, rootMessageId: 'root-1' },
    activity: { type: 'typing' },
  });

  assert.deepEqual(bodies[0].data.entities, [EXPECTED_AI_ENTITY]);
  assert.deepEqual(bodies[1].data.entities, [EXPECTED_AI_ENTITY]);
  assert.equal(bodies[2].data.entities, undefined);
});
