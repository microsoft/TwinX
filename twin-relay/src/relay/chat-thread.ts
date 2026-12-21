// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { ConnectorClient } from '@microsoft/agents-hosting';
import { boundRef, type MemberRef } from './members.js';
import { refCacheKey } from './refs-store.js';
import { state } from './state.js';
import type { TeamsLayer } from './teams.js';
import type { SendActivityPayload, UpdateActivityPayload, DeleteActivityPayload, SendResultPayload } from './types.js';
import { attachAiGeneratedLabel } from './ai-label.js';
import { stripBotMentionsForTeams } from './bot-mentions.js';
import { messageStats } from '../shared/message-stats.js';
import { log } from '../shared/log.js';
import { sanitizeErrorMessage } from '../shared/safe-error.js';

type Result = Pick<SendResultPayload, 'messageId' | 'upstreamStatus' | 'error'>;
export type ChatThreadPayload = SendActivityPayload | UpdateActivityPayload | DeleteActivityPayload;
export type ChatThreadOperation = 'send' | 'update' | 'delete';
const fail = (code: NonNullable<Result['error']>['code'], message: string): Result => ({ error: { code, message } });
const validId = (id: unknown, max: number): id is string =>
  typeof id === 'string' && id.length > 0 && id.length <= max && !/[\s\x00-\x1f\x7f]/.test(id);
const routeFields = new Set(['id', 'serviceUrl', 'channelId', 'from', 'recipient', 'conversation', 'replyToId', 'relatesTo', 'callerId']);
const channelRouteFields = new Set([
  'tenant', 'team', 'channel', 'chat', 'teamsTeamId', 'teamsChannelId', 'onBehalfOf',
  'recipient', 'recipients', 'recipientId', 'isTargeted', 'isTargetedActivity',
]);

function contentOnly(activity: Record<string, unknown>): Record<string, unknown> {
  const content = Object.fromEntries(Object.entries(activity).filter(([key]) => !routeFields.has(key)));
  if (content.channelData && typeof content.channelData === 'object') {
    content.channelData = Object.fromEntries(Object.entries(content.channelData).filter(([key]) => !channelRouteFields.has(key)));
  } else {
    delete content.channelData;
  }
  return content;
}

function connectorError(status: number, data: unknown, authorization: unknown): Result {
  const body = data as { error?: { code?: unknown; message?: unknown } } | undefined;
  const error = body?.error;
  const sanitize = (value: string): string => {
    const token = typeof authorization === 'string' ? authorization.replace(/^\S+\s+/, '') : '';
    return (token ? value.replaceAll(token, '[redacted]') : value)
      .replace(/Bearer\s+\S+/gi, 'Bearer [redacted]')
      .replace(/\beyJ[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\.[A-Za-z0-9_-]+\b/g, '[redacted]')
      .replace(/https?:\/\/\S+/gi, '[url]')
      .replace(/[\x00-\x1f\x7f]/g, ' ').slice(0, 512);
  };
  const code = typeof error?.code === 'string' && /^[A-Za-z][A-Za-z0-9_.-]{0,80}$/.test(error.code)
    ? sanitize(error.code) : undefined;
  return {
    upstreamStatus: status,
    error: { code: 'SEND_FAILED', httpStatus: status,
      message: typeof error?.message === 'string' && error.message.trim()
        ? sanitize(error.message) : `Connector rejected chat delivery (HTTP ${status})`,
      ...(code ? { connectorCode: code } : {}),
    },
  };
}

/** No legacy/minimal reference, SDK send fallback, or caller-supplied route is permitted here. */
export async function deliverChatThread(
  layer: TeamsLayer, botAppId: string, msg: ChatThreadPayload, operation: ChatThreadOperation,
): Promise<Result> {
  const target = msg.chatThread;
  const content = 'activity' in msg ? msg.activity : undefined;
  const messageId = 'messageId' in msg ? msg.messageId : undefined;
  if (!target || typeof target !== 'object' || Array.isArray(target)
    || Object.keys(target).some(key => key !== 'chatId' && key !== 'rootMessageId')
    || !validId(target.chatId, 2048)
    || target.rootMessageId !== undefined && !validId(target.rootMessageId, 512)
    || operation !== 'delete' && (!content || typeof content !== 'object' || Array.isArray(content))
    || operation !== 'send' && !validId(messageId, 512)) return fail('BAD_REQUEST', 'Invalid chatThread, activity or messageId');
  const tenantId = layer.authConfig?.tenantId ?? '';
  const ref = state.conversationRefs.get(refCacheKey(botAppId, msg.conversationId)) as MemberRef | undefined;
  if (!ref || !boundRef(ref, botAppId, tenantId) || ref.conversation.id !== msg.conversationId
    || !(ref.conversation.conversationType === 'groupChat' && target.chatId === ref.conversation.id
      || ref.conversation.conversationType === 'personal' && ref.memberContext?.scope === 'chat'
        && ref.memberContext.chatId === target.chatId)) {
    return fail('NO_CONVERSATION_REF', 'No authenticated parent reference matching this bot, tenant and physical chat');
  }
  const adapter = layer.adapters.get(botAppId);
  if (!adapter) return fail('SEND_FAILED', 'Authenticated Connector unavailable');
  let result = fail('SEND_FAILED', 'Chat delivery unconfirmed; inspect Teams before retrying');
  try {
    await adapter.continueConversation(botAppId, ref, async ctx => {
      // Catch inside the callback: raw Axios errors must never reach adapter logging hooks.
      let authorization: unknown;
      try {
        const connector = ctx.turnState.get<ConnectorClient>(adapter.ConnectorClientKey);
        const client = connector?.axiosInstance.create({ adapter: 'http' });
        authorization = client?.defaults.headers.common.Authorization;
        if (!client || !authorization) return;
        const { activity } = stripBotMentionsForTeams(contentOnly(content ?? {}));
        const path = `v3/conversations/${encodeURIComponent(target.chatId)}/` + (operation !== 'send'
          ? `activities/${encodeURIComponent(messageId!)}`
          : target.rootMessageId === undefined ? 'activities' : `replyChains/${encodeURIComponent(target.rootMessageId)}`);
        const options = { timeout: 15_000, maxRedirects: 0, maxContentLength: 16_384, validateStatus: () => true };
        const response = operation === 'delete' ? await client.delete(path, options)
          : operation === 'update' ? await client.put(path, attachAiGeneratedLabel({ ...activity, type: 'message', id: messageId }), options)
          : await client.post(path, attachAiGeneratedLabel({ ...activity, type: activity.type ?? 'message' }), options);
        if (response.status < 200 || response.status >= 300) {
          result = connectorError(response.status, response.data, authorization);
        } else if (operation === 'send' && activity.type === 'typing') {
          result = { upstreamStatus: response.status };
        } else if (operation !== 'send' || validId(response.data?.id, 512)) {
          result = { messageId: operation === 'send' ? response.data.id : messageId, upstreamStatus: response.status };
          if (operation === 'send' && (activity.type ?? 'message') === 'message') messageStats.record(botAppId, 'teams', 'sent');
        } else {
          result = { ...result, upstreamStatus: response.status, error: { ...result.error!, httpStatus: response.status } };
        }
      } catch (error) {
        const response = (error as { response?: { status?: unknown; data?: unknown } } | undefined)?.response;
        if (typeof response?.status === 'number') result = connectorError(response.status, response.data, authorization);
        log.warn('[chat-thread] request failed', { botAppId, conversationId: msg.conversationId,
          chatId: target.chatId, rootMessageId: target.rootMessageId, operation, error: sanitizeErrorMessage(error) });
        // A transport exception cannot establish delivery; do not retry or fall back.
      }
    });
  } catch (error) {
    log.warn('[chat-thread] adapter failed', { botAppId, conversationId: msg.conversationId,
      operation, error: sanitizeErrorMessage(error) });
    // Authentication/adapter failures likewise have no confirmed Connector outcome.
  }
  return result;
}
