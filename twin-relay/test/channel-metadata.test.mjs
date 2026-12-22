// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { randomUUID } from 'node:crypto';
import { captureMemberContext } from '../dist/relay/members.js';
import { readChannelMetadata } from '../dist/relay/channel-metadata.js';
import { state } from '../dist/relay/state.js';
import { refCacheKey } from '../dist/relay/refs-store.js';

function fixture({ defaultChannel = false, status = 200 } = {}) {
  const bot = randomUUID(), tenant = randomUUID(), group = randomUUID();
  const team = '19:team@thread.tacv2';
  const channel = defaultChannel ? team : '19:channel@thread.tacv2';
  const id = `${channel};messageid=123`;
  const activity = { channelId: 'msteams', conversation: { id, tenantId: tenant, conversationType: 'channel' },
    channelData: { tenant: { id: tenant }, team: { id: team }, channel: { id: channel } } };
  const ref = { channelId: 'msteams', conversation: activity.conversation,
    agent: { id: `28:${bot}` }, serviceUrl: 'https://smba.trafficmanager.net/amer/' };
  state.conversationRefs.set(refCacheKey(bot, id), captureMemberContext(activity, bot, tenant, ref));
  const calls = [];
  const adapter = { ConnectorClientKey: Symbol(),
    continueConversation: async (b, r, callback) => {
      assert.equal(b, bot); assert.equal(r.serviceUrl, ref.serviceUrl);
      await callback({ turnState: { get: () => ({ axiosInstance: { get: async (path, options) => {
        calls.push({ path, options });
        return { status, data: path.endsWith('/conversations')
          ? { conversations: [{ id: channel, ...(defaultChannel ? {} : { name: 'Engineering' }) }] }
          : { id: team, aadGroupId: group, name: 'Workspace' } };
      } } }) }, sendActivity: () => assert.fail('must never send') });
    },
  };
  return { bot, tenant, group, id, channel, calls, layer: { adapters: new Map([[bot, adapter]]) } };
}

test('connector reads only trusted team paths and reports default omission without inventing General', async () => {
  for (const defaultChannel of [false, true]) {
    const f = fixture({ defaultChannel });
    const result = await readChannelMetadata(f.layer, f.bot, f.tenant, { conversationId: f.id });
    assert.equal(result.metadata.teamId, f.group);
    assert.equal(result.metadata.channelName, defaultChannel ? null : 'Engineering');
    assert.equal(result.metadata.channelNameStatus, defaultChannel ? 'default' : 'available');
    assert.equal(f.calls.length, 2);
    assert.ok(f.calls.every(c => c.options.maxRedirects === 0 && c.options.timeout === 10000));
    assert.equal((await readChannelMetadata(f.layer, f.bot, f.tenant, { conversationId: f.id })).error.code, 'RATE_LIMITED');
  }
});

test('per-channel cooldown allows concurrent or back-to-back reads for different channels of the same bot', async () => {
  const f = fixture();
  const secondChannel = '19:second_channel@thread.tacv2';
  const secondId = `${secondChannel};messageid=456`;
  const activity = {
    channelId: 'msteams',
    conversation: { id: secondId, tenantId: f.tenant, conversationType: 'channel' },
    channelData: { tenant: { id: f.tenant }, team: { id: '19:team@thread.tacv2' }, channel: { id: secondChannel } },
  };
  const ref = {
    channelId: 'msteams', conversation: activity.conversation,
    agent: { id: `28:${f.bot}` }, serviceUrl: 'https://smba.trafficmanager.net/amer/',
  };
  state.conversationRefs.set(refCacheKey(f.bot, secondId), captureMemberContext(activity, f.bot, f.tenant, ref));
  const firstAdapter = f.layer.adapters.get(f.bot);
  f.layer.adapters.set(f.bot, {
    ConnectorClientKey: firstAdapter.ConnectorClientKey,
    continueConversation: async (_b, _r, callback) => {
      await callback({
        turnState: {
          get: () => ({
            axiosInstance: {
              get: async (path) => ({
                status: 200,
                data: path.endsWith('/conversations')
                  ? { conversations: [{ id: f.channel, name: 'Engineering' }, { id: secondChannel, name: 'Ops' }] }
                  : { id: '19:team@thread.tacv2', aadGroupId: f.group, name: 'Workspace' },
              }),
            },
          }),
        },
        sendActivity: () => assert.fail('must never send'),
      });
    },
  });
  const [r1, r2] = await Promise.all([
    readChannelMetadata(f.layer, f.bot, f.tenant, { conversationId: f.id }),
    readChannelMetadata(f.layer, f.bot, f.tenant, { conversationId: secondId }),
  ]);
  assert.equal(r1.metadata.channelName, 'Engineering');
  assert.equal(r2.metadata.channelName, 'Ops');
  assert.equal((await readChannelMetadata(f.layer, f.bot, f.tenant, { conversationId: f.id })).error.code, 'RATE_LIMITED');
});

test('rejects foreign context and URL injection, preserves upstream failure as error', async () => {
  const f = fixture({ status: 403 });
  assert.equal((await readChannelMetadata(f.layer, f.bot, f.tenant, { conversationId: f.id, serviceUrl: 'https://evil.invalid' })).error.code, 'INVALID_REQUEST');
  assert.equal((await readChannelMetadata(f.layer, randomUUID(), f.tenant, { conversationId: f.id })).error.code, 'CONTEXT_UNAVAILABLE');
  assert.equal(f.calls.length, 0);
  const result = await readChannelMetadata(f.layer, f.bot, f.tenant, { conversationId: f.id });
  assert.equal(result.error.code, 'UPSTREAM_FAILED');
  assert.equal(result.metadata, undefined);
});

test('returns CHANNEL_NOT_FOUND when channel is absent from connector team list', async () => {
  const f = fixture();
  const baseAdapter = f.layer.adapters.get(f.bot);
  f.layer.adapters.set(f.bot, {
    ConnectorClientKey: baseAdapter.ConnectorClientKey,
    continueConversation: async (_b, _r, callback) => {
      await callback({
        turnState: {
          get: () => ({
            axiosInstance: {
              get: async (path) => ({
                status: 200,
                data: path.endsWith('/conversations')
                  ? { conversations: [{ id: '19:other@thread.tacv2', name: 'Other' }] }
                  : { id: '19:team@thread.tacv2', aadGroupId: f.group, name: 'Workspace' },
              }),
            },
          }),
        },
        sendActivity: () => assert.fail('must never send'),
      });
    },
  });
  const result = await readChannelMetadata(f.layer, f.bot, f.tenant, { conversationId: f.id });
  assert.equal(result.error.code, 'CHANNEL_NOT_FOUND');
  assert.equal(result.metadata, undefined);
});
