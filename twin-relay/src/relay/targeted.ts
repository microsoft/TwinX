// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { ConnectorClient } from '@microsoft/agents-hosting';
import type { TeamsLayer } from './teams.js';
import { boundRef, type MemberRef } from './members.js';
import { state } from './state.js';
import { refCacheKey } from './refs-store.js';
import { messageStats } from '../shared/message-stats.js';
import { log } from '../shared/log.js';
import { escapeMentionText } from './bot-mentions.js';
import { splitConversation, truncMsgId } from '../shared/ids.js';
import { trackUsage } from '../shared/telemetry.js';
import { safeErrorClass, sanitizeErrorMessage } from '../shared/safe-error.js';

export type OwnerTargetedReminderKind = 'proposal' | 'guardrail-setup';

function reminderCopy(mention: string, zh: boolean, kind: OwnerTargetedReminderKind): string {
  if (kind === 'guardrail-setup') {
    return zh
      ? `${mention}，请先查看仅你可见的安全与护栏设置卡，完成后我将在此响应其他成员。`
      : `${mention}, please review the private safety & guardrails setup card before I respond to other members here.`;
  }
  return `${mention}${zh ? '，有一份提案待审核。' : ', you have a proposal to review.'}`;
}

const RATE_LIMIT_DEFAULT_MS = 15_000;
const RATE_LIMIT_MIN_MS = 1_000;
const RATE_LIMIT_MAX_MS = 120_000;

function parseRetryAfterMs(headers: unknown): number {
  if (headers && typeof headers === 'object') {
    const entries = headers as Record<string, unknown>;
    const raw = entries['retry-after'] ?? entries['Retry-After']
      ?? Object.entries(entries).find(([k]) => k.toLowerCase() === 'retry-after')?.[1];
    const value = Array.isArray(raw) ? raw[0] : raw;
    if (typeof value === 'number' && Number.isFinite(value) && value > 0) {
      return Math.min(RATE_LIMIT_MAX_MS, Math.max(RATE_LIMIT_MIN_MS, Math.ceil(value * 1_000)));
    }
    if (typeof value === 'string') {
      const trimmed = value.trim();
      if (/^\d+(?:\.\d+)?$/.test(trimmed)) {
        const ms = Math.ceil(Number(trimmed) * 1_000);
        if (Number.isFinite(ms) && ms > 0) return Math.min(RATE_LIMIT_MAX_MS, Math.max(RATE_LIMIT_MIN_MS, ms));
      }
      const parsedDate = Date.parse(trimmed);
      if (Number.isFinite(parsedDate)) {
        const delta = parsedDate - Date.now();
        if (delta > 0) return Math.min(RATE_LIMIT_MAX_MS, Math.max(RATE_LIMIT_MIN_MS, Math.ceil(delta)));
      }
    }
  }
  return RATE_LIMIT_DEFAULT_MS;
}

class TargetedConnectorError extends Error {
  constructor(message: string, readonly httpStatus: number, readonly retryAfterMs?: number) {
    super(message);
  }
}

export async function remindProposalOwner(client: Pick<ConnectorClient['axiosInstance'], 'post'>,
  botAppId: string, conversationId: string, ownerOid: string, ownerDisplayName: string | undefined, privateMessageId: string,
  authorized: () => boolean | Promise<boolean>, zh = false, signal?: AbortSignal,
  reminderKind: OwnerTargetedReminderKind = 'proposal', replyToId?: string): Promise<void> {
  const fields = { botAppId, conversationId, privateMessageId, reminderKind };
  try {
    if (!await authorized() || signal?.aborted) throw new Error('Reminder no longer authorized');
    const name = ownerDisplayName?.trim() || 'Owner';
    const mention = `<at>${escapeMentionText(name)}</at>`;
    const response = await client.post(
      `v3/conversations/${encodeURIComponent(conversationId)}/activities`, {
        type: 'message', channelId: 'msteams', from: { id: `28:${botAppId}` },
        conversation: { id: conversationId },
        ...(replyToId ? { replyToId } : {}),
        text: reminderCopy(mention, zh, reminderKind),
        entities: [{ type: 'mention', text: mention, mentioned: { id: ownerOid, name } }],
      }, { timeout: 10_000, maxRedirects: 0, maxContentLength: 16_384, validateStatus: () => true, signal });
    if (response.status < 200 || response.status >= 300 || typeof response.data?.id !== 'string'
      || !/^[^\s\x00-\x1f\x7f]{1,512}$/.test(response.data.id)) throw new Error('Reminder delivery unconfirmed');
    messageStats.record(botAppId, 'teams', 'sent');
    log.info('[proposal-reminder] delivered', { ...fields, messageId: response.data.id });
  } catch {
    // Preserve the private receipt: retrying the proposal would duplicate the card.
    log.error('[proposal-reminder] delivery unconfirmed; private card retained', fields);
  }
}

export function mentionCardOwner(card: object, ownerOid: string, ownerDisplayName: string | undefined): Record<string, unknown> {
  if (!('body' in card) || !Array.isArray(card.body)) throw new Error('Invalid proposal card body');
  const msteams = 'msteams' in card && card.msteams && typeof card.msteams === 'object' ? card.msteams : {};
  const entities = 'entities' in msteams && Array.isArray(msteams.entities) ? msteams.entities : [];
  const name = ownerDisplayName?.trim() || 'Owner';
  const text = `<at>${escapeMentionText(name)}</at>`;
  return {
    ...card,
    body: [{ type: 'TextBlock', text, wrap: true }, ...card.body],
    msteams: { ...msteams, entities: [
      { type: 'mention', text, mentioned: { id: ownerOid, name } }, ...entities,
    ] },
  };
}

export async function postTargeted(client: Pick<ConnectorClient['axiosInstance'], 'post'>, botAppId: string, conversationId: string,
  recipient: string, content: Record<string, unknown>, signal?: AbortSignal): Promise<string> {
  const response = await client.post(
    `v3/conversations/${encodeURIComponent(conversationId)}/activities?isTargetedActivity=true`, {
      ...content, type: 'message', channelId: 'msteams', from: { id: `28:${botAppId}` },
      recipient: { id: recipient, isTargeted: true }, conversation: { id: conversationId },
    }, { timeout: 10_000, maxRedirects: 0, signal, maxContentLength: 16_384, validateStatus: () => true },
  );
  const id = response.data?.id;
  if (response.status < 200 || response.status >= 300 || typeof id !== 'string' || !/^[^\s\x00-\x1f\x7f]{1,512}$/.test(id)) {
    const error = response.data?.error;
    log.warn('[targeted] Connector POST unconfirmed', {
      botAppId, conversationId, httpStatus: response.status,
      ...(typeof error?.code === 'string' && /^[A-Za-z][A-Za-z0-9_.-]{0,63}$/.test(error.code)
        ? { serviceErrorCode: error.code } : {}),
      ...(typeof error?.message === 'string' ? { serviceErrorMessage: sanitizeErrorMessage(error.message) } : {}),
    });
    throw new TargetedConnectorError(
      'Targeted delivery unconfirmed',
      response.status,
      response.status === 429 ? parseRetryAfterMs(response.headers) : undefined,
    );
  }
  messageStats.record(botAppId, 'teams', 'sent');
  return id;
}

export const channelThread = /^19:[A-Za-z0-9_-]+@thread\.tacv2;messageid=[0-9]+$/;
const OWNER_MEMBER_CACHE_TTL_MS = 5 * 60_000;
const verifiedOwnerMembers = new WeakMap<object, { key: string; expiresAt: number }>();

export async function sendOwnerTargetedCard(layer: TeamsLayer, botAppId: string, tenantId: string,
  ownerOid: string, ownerDisplayName: string | undefined, input: unknown, stillAuthorized: () => boolean, signal: AbortSignal, update = false) {
  const fail = (code: string) => ({ error: { code } });
  if (!input || typeof input !== 'object'
    || Object.keys(input).some(k => !['conversationId', 'card', 'notifyOwner', 'chatThread'].includes(k)
      && !(update && k === 'messageId') && !(!update && k === 'reminderKind'))
    || !('conversationId' in input) || typeof input.conversationId !== 'string' || input.conversationId.length > 2048
    || !/^[^\s\x00-\x1f\x7f]+$/.test(input.conversationId) || !('card' in input) || !input.card || typeof input.card !== 'object'
    || !('type' in input.card) || input.card.type !== 'AdaptiveCard'
    || Buffer.byteLength(JSON.stringify(input.card)) > 24_000) return fail('INVALID_REQUEST');
  if (input.conversationId.includes('@thread.tacv2') && !channelThread.test(input.conversationId)) return fail('INVALID_REQUEST');
  const notifyOwner = !('notifyOwner' in input) || input.notifyOwner === true;
  if ('notifyOwner' in input && typeof input.notifyOwner !== 'boolean') return fail('INVALID_REQUEST');
  const rawReminderKind = 'reminderKind' in input ? input.reminderKind : undefined;
  if (rawReminderKind !== undefined && rawReminderKind !== 'proposal' && rawReminderKind !== 'guardrail-setup') {
    return fail('INVALID_REQUEST');
  }
  const reminderKind: OwnerTargetedReminderKind = rawReminderKind ?? 'proposal';
  const chatThread = 'chatThread' in input ? input.chatThread : undefined;
  if (chatThread !== undefined && (!chatThread || typeof chatThread !== 'object' || Array.isArray(chatThread)
    || Object.keys(chatThread).some(k => k !== 'chatId' && k !== 'rootMessageId')
    || !('chatId' in chatThread) || typeof chatThread.chatId !== 'string'
    || !/^[^\s\x00-\x1f\x7f]{1,2048}$/.test(chatThread.chatId)
    || !('rootMessageId' in chatThread) || typeof chatThread.rootMessageId !== 'string'
    || !/^[^\s\x00-\x1f\x7f]{1,512}$/.test(chatThread.rootMessageId))) return fail('INVALID_REQUEST');
  const messageId = 'messageId' in input ? input.messageId : undefined;
  if (update && (typeof messageId !== 'string' || !/^[^\s\x00-\x1f\x7f]{1,512}$/.test(messageId))) return fail('INVALID_REQUEST');
  if (!/^[\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12}$/i.test(ownerOid)) return fail('FORBIDDEN');
  const { conversationId } = input;
  if (!update && (!('body' in input.card) || !Array.isArray(input.card.body))) return fail('INVALID_REQUEST');
  const card = update || !notifyOwner ? input.card : mentionCardOwner(input.card, ownerOid, ownerDisplayName);
  if (Buffer.byteLength(JSON.stringify(card)) > 24_000) return fail('INVALID_REQUEST');
  // No legacy, sibling-thread, or client-supplied route.
  const ref = state.conversationRefs.get(refCacheKey(botAppId, conversationId)) as MemberRef | undefined;
  if (!ref || !boundRef(ref, botAppId, tenantId) || ref.conversation.id !== conversationId) return fail('NO_THREAD_REF');
  const channel = ref.conversation.conversationType === 'channel';
  const personal = ref.conversation.conversationType === 'personal';
  if (channel ? !channelThread.test(conversationId) || chatThread !== undefined
    : !['personal', 'groupChat'].includes(ref.conversation.conversationType ?? '')) return fail('NO_THREAD_REF');
  let target = conversationId;
  let rootMessageId: string | undefined;
  if (chatThread && 'chatId' in chatThread && 'rootMessageId' in chatThread
    && typeof chatThread.chatId === 'string' && typeof chatThread.rootMessageId === 'string') {
    if (!(ref.conversation.conversationType === 'groupChat' && chatThread.chatId === ref.conversation.id
      || ref.conversation.conversationType === 'personal' && ref.memberContext?.scope === 'chat'
        && ref.memberContext.chatId === chatThread.chatId)) return fail('NO_THREAD_REF');
    target = chatThread.chatId;
    rootMessageId = chatThread.rootMessageId;
  }
  const adapter = layer.adapters.get(botAppId);
  if (!adapter) return fail('AUTH_UNAVAILABLE');
  let result: { messageId: string } | { error: { code: string; retryAfterMs?: number } } = fail('DELIVERY_UNCERTAIN');
  let stage = 'adapter';
  let memberCacheHit = false;
  let lastHttpStatus: number | undefined;
  const startedAt = Date.now();
  state.outboundInFlight++;
  try {
    await adapter.continueConversation(botAppId, ref, async ctx => {
      // Do not let a raw connector error reach the adapter's logging hook.
      try {
        if (!stillAuthorized()) { result = fail('FORBIDDEN'); return; }
        if (signal.aborted) return;
        const connector = ctx.turnState.get<ConnectorClient>(adapter.ConnectorClientKey);
        if (!connector) { result = fail('AUTH_UNAVAILABLE'); return; }
        let recipient = `8:orgid:${ownerOid}`;
        const memberCacheKey = `${botAppId}\0${tenantId.toLowerCase()}\0${ownerOid.toLowerCase()}\0${conversationId}`;
        const cachedMember = verifiedOwnerMembers.get(ref);
        const memberVerified = update && cachedMember?.key === memberCacheKey && cachedMember.expiresAt > Date.now();
        memberCacheHit = memberVerified;
        const requiresMemberLookup = !channel || !notifyOwner || (!update && reminderKind === 'proposal');
        if (requiresMemberLookup && !memberVerified) {
          stage = 'owner-member-lookup';
          const member = await connector.getConversationMember(ownerOid, conversationId);
          if (!stillAuthorized() || signal.aborted) { verifiedOwnerMembers.delete(ref); result = fail('FORBIDDEN'); return; }
          if (!member || typeof member.id !== 'string' || !/^(?:29:|8:orgid:)\S+$/.test(member.id)
            || member.aadObjectId?.toLowerCase() !== ownerOid.toLowerCase()
            || member.tenantId !== undefined && member.tenantId.toLowerCase() !== tenantId.toLowerCase()) {
            verifiedOwnerMembers.delete(ref);
            result = fail('FORBIDDEN'); return;
          }
          verifiedOwnerMembers.set(ref, { key: memberCacheKey, expiresAt: Date.now() + OWNER_MEMBER_CACHE_TTL_MS });
          recipient = member.id;
        }
        // The SDK's Axios interceptors log raw request/response data. Keep only the
        // authenticated instance defaults; no body logging or route-replay adapter.
        const client = connector.axiosInstance.create({ adapter: 'http' });
        if (!client.defaults.headers.common.Authorization) { result = fail('AUTH_UNAVAILABLE'); return; }
        if (update && typeof messageId === 'string') {
          stage = 'connector-update';
          // Teams preserves the original message audience. Recipient fields are invalid on updates.
          const response = await client.put(
            `v3/conversations/${encodeURIComponent(target)}/activities/${encodeURIComponent(messageId)}${personal ? '' : '?isTargetedActivity=true'}`,
            { type: 'message', id: messageId,
              attachments: [{ contentType: 'application/vnd.microsoft.card.adaptive', content: card }] },
            { timeout: 10_000, maxRedirects: 0, signal, maxContentLength: 16_384, validateStatus: () => true },
          );
          if (response.status < 200 || response.status >= 300) {
            lastHttpStatus = response.status;
            verifiedOwnerMembers.delete(ref);
            log.warn('[owner-targeted] update unconfirmed', { botAppId, conversationId, target, rootMessageId,
              messageId, stage, httpStatus: response.status });
            if (response.status === 429) {
              result = { error: { code: 'RATE_LIMITED', retryAfterMs: parseRetryAfterMs(response.headers) } };
            }
            return;
          }
          result = { messageId };
          return;
        }
        if (personal) {
          // A verified Owner 1:1 is already private. Teams rejects targeted messages in this scope.
          stage = 'owner-personal-send';
          const path = `v3/conversations/${encodeURIComponent(target)}/` + (rootMessageId
            ? `replyChains/${encodeURIComponent(rootMessageId)}` : 'activities');
          const response = await client.post(path, { type: 'message',
            attachments: [{ contentType: 'application/vnd.microsoft.card.adaptive', content: card }] },
          { timeout: 10_000, maxRedirects: 0, signal, maxContentLength: 16_384, validateStatus: () => true });
          const id = response.data?.id;
          if (response.status < 200 || response.status >= 300 || typeof id !== 'string'
            || !/^[^\s\x00-\x1f\x7f]{1,512}$/.test(id)) {
            lastHttpStatus = response.status;
            log.warn('[owner-targeted] personal chat delivery unconfirmed', {
              botAppId, conversationId, target, rootMessageId, stage, httpStatus: response.status });
            if (response.status === 429) {
              result = { error: { code: 'RATE_LIMITED', retryAfterMs: parseRetryAfterMs(response.headers) } };
            }
            return;
          }
          messageStats.record(botAppId, 'teams', 'sent');
          result = { messageId: id };
          log.info('[owner-targeted] Owner personal card delivered', {
            botAppId, conversationId, target, rootMessageId, messageId: id });
          return;
        }
        stage = 'connector-send';
        result = { messageId: await postTargeted(client, botAppId, target, recipient, {
          ...(rootMessageId ? { replyToId: rootMessageId } : {}),
          attachments: [{ contentType: 'application/vnd.microsoft.card.adaptive', content: card }],
        }, signal) };
        if (notifyOwner && reminderKind === 'guardrail-setup') void remindProposalOwner(client, botAppId, target, ownerOid, ownerDisplayName, result.messageId,
          stillAuthorized, 'lang' in card && card.lang === 'zh-CN', signal, reminderKind, rootMessageId);
      } catch (error) {
        if (stage === 'owner-member-lookup' || stage === 'connector-update') verifiedOwnerMembers.delete(ref);
        const detail = error as { httpStatus?: unknown; retryAfterMs?: unknown; response?: { status?: unknown; headers?: unknown }; message?: unknown } | null;
        const prefix = typeof detail?.message === 'string'
          ? /^Request failed with status code ([1-5]\d{2})(?=\{|$)/.exec(detail.message) : null;
        const status = typeof detail?.httpStatus === 'number'
          ? detail.httpStatus
          : typeof detail?.response?.status === 'number'
            ? detail.response.status
            : prefix ? Number(prefix[1]) : undefined;
        lastHttpStatus = status;
        log.warn('[owner-targeted] delivery unconfirmed', { botAppId, conversationId, target, rootMessageId, stage,
          errorClass: safeErrorClass(error), ...(typeof status === 'number' ? { httpStatus: status } : {}) });
        if (status === 429) {
          const retryAfterMs = typeof detail?.retryAfterMs === 'number'
            ? detail.retryAfterMs
            : parseRetryAfterMs(detail?.response?.headers);
          result = { error: { code: 'RATE_LIMITED', retryAfterMs } };
        } else {
          result = fail('DELIVERY_UNCERTAIN');
        }
      }
    });
  } catch { result = fail('DELIVERY_UNCERTAIN'); }
  finally {
    state.outboundInFlight = Math.max(0, state.outboundInFlight - 1);
    const parts = splitConversation(conversationId);
    const durMs = Date.now() - startedAt;
    const finalResult = result as { messageId: string } | { error: { code: string; retryAfterMs?: number } };
    if ('messageId' in finalResult) {
      trackUsage('relay_usage', {
        dir: 'out',
        kind: update ? 'targeted_update' : 'targeted_send',
        bot: botAppId,
        conv: parts.conv,
        channel: parts.channel,
        thread: parts.thread,
        msg: truncMsgId(finalResult.messageId),
        ...(update ? { cacheHit: memberCacheHit ? '1' : '0' } : {}),
      }, { durMs });
    } else {
      trackUsage('relay_usage', {
        dir: 'out',
        kind: 'targeted_failed',
        bot: botAppId,
        conv: parts.conv,
        channel: parts.channel,
        thread: parts.thread,
        code: finalResult.error.code,
        stage,
        ...(typeof lastHttpStatus === 'number' ? { httpStatus: String(lastHttpStatus) } : {}),
      }, { durMs });
    }
  }
  return result;
}

export async function deleteOwnerTargetedCard(
  layer: TeamsLayer,
  botAppId: string,
  tenantId: string,
  ownerOid: string,
  input: unknown,
  stillAuthorized: () => boolean,
  signal: AbortSignal,
): Promise<{ messageId: string } | { error: { code: string } }> {
  const fail = (code: string) => ({ error: { code } });
  if (!input || typeof input !== 'object'
    || Object.keys(input).some(k => !['conversationId', 'messageId', 'chatThread'].includes(k))
    || !('conversationId' in input) || typeof input.conversationId !== 'string' || input.conversationId.length > 2048
    || !/^[^\s\x00-\x1f\x7f]+$/.test(input.conversationId)
    || !('messageId' in input) || typeof input.messageId !== 'string'
    || !/^[^\s\x00-\x1f\x7f]{1,512}$/.test(input.messageId)) return fail('INVALID_REQUEST');
  if (input.conversationId.includes('@thread.tacv2') && !channelThread.test(input.conversationId)) return fail('INVALID_REQUEST');
  const chatThread = 'chatThread' in input ? input.chatThread : undefined;
  if (chatThread !== undefined && (!chatThread || typeof chatThread !== 'object' || Array.isArray(chatThread)
    || Object.keys(chatThread).some(k => k !== 'chatId' && k !== 'rootMessageId')
    || !('chatId' in chatThread) || typeof chatThread.chatId !== 'string'
    || !/^[^\s\x00-\x1f\x7f]{1,2048}$/.test(chatThread.chatId)
    || !('rootMessageId' in chatThread) || typeof chatThread.rootMessageId !== 'string'
    || !/^[^\s\x00-\x1f\x7f]{1,512}$/.test(chatThread.rootMessageId))) return fail('INVALID_REQUEST');
  if (!/^[\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12}$/i.test(ownerOid)) return fail('FORBIDDEN');
  const { conversationId, messageId } = input;
  const ref = state.conversationRefs.get(refCacheKey(botAppId, conversationId)) as MemberRef | undefined;
  if (!ref || !boundRef(ref, botAppId, tenantId) || ref.conversation.id !== conversationId) return fail('NO_THREAD_REF');
  const channel = ref.conversation.conversationType === 'channel';
  const personal = ref.conversation.conversationType === 'personal';
  if (channel ? !channelThread.test(conversationId) || chatThread !== undefined
    : !['personal', 'groupChat'].includes(ref.conversation.conversationType ?? '')) return fail('NO_THREAD_REF');
  let target = conversationId;
  let rootMessageId: string | undefined;
  if (chatThread && 'chatId' in chatThread && 'rootMessageId' in chatThread
    && typeof chatThread.chatId === 'string' && typeof chatThread.rootMessageId === 'string') {
    if (!(ref.conversation.conversationType === 'groupChat' && chatThread.chatId === ref.conversation.id
      || ref.conversation.conversationType === 'personal' && ref.memberContext?.scope === 'chat'
        && ref.memberContext.chatId === chatThread.chatId)) return fail('NO_THREAD_REF');
    target = chatThread.chatId;
    rootMessageId = chatThread.rootMessageId;
  }
  const adapter = layer.adapters.get(botAppId);
  if (!adapter) return fail('AUTH_UNAVAILABLE');
  let result: { messageId: string } | { error: { code: string } } = fail('DELIVERY_UNCERTAIN');
  let stage = 'adapter';
  let lastHttpStatus: number | undefined;
  const startedAt = Date.now();
  state.outboundInFlight++;
  try {
    await adapter.continueConversation(botAppId, ref, async ctx => {
      try {
        if (!stillAuthorized()) { result = fail('FORBIDDEN'); return; }
        if (signal.aborted) return;
        const connector = ctx.turnState.get<ConnectorClient>(adapter.ConnectorClientKey);
        if (!connector) { result = fail('AUTH_UNAVAILABLE'); return; }
        const client = connector.axiosInstance.create({ adapter: 'http' });
        if (!client.defaults.headers.common.Authorization) { result = fail('AUTH_UNAVAILABLE'); return; }
        stage = 'connector-delete';
        const response = await client.delete(
          `v3/conversations/${encodeURIComponent(target)}/activities/${encodeURIComponent(messageId)}${personal ? '' : '?isTargetedActivity=true'}`,
          { timeout: 10_000, maxRedirects: 0, signal, maxContentLength: 16_384, validateStatus: () => true },
        );
        if (response.status < 200 || response.status >= 300) {
          lastHttpStatus = response.status;
          log.warn('[owner-targeted] delete unconfirmed', {
            botAppId, conversationId, target, rootMessageId, messageId, stage, httpStatus: response.status,
          });
          return;
        }
        result = { messageId };
      } catch (error) {
        const detail = error as { response?: { status?: unknown }; message?: unknown } | null;
        const prefix = typeof detail?.message === 'string'
          ? /^Request failed with status code ([1-5]\d{2})(?=\{|$)/.exec(detail.message) : null;
        const status = detail?.response?.status ?? (prefix ? Number(prefix[1]) : undefined);
        if (typeof status === 'number') lastHttpStatus = status;
        log.warn('[owner-targeted] delete unconfirmed', {
          botAppId, conversationId, target, rootMessageId, messageId, stage,
          errorClass: safeErrorClass(error), ...(typeof status === 'number' ? { httpStatus: status } : {}),
        });
        result = fail('DELIVERY_UNCERTAIN');
      }
    });
  } catch { result = fail('DELIVERY_UNCERTAIN'); }
  finally {
    state.outboundInFlight = Math.max(0, state.outboundInFlight - 1);
    const parts = splitConversation(conversationId);
    const durMs = Date.now() - startedAt;
    const finalResult = result as { messageId: string } | { error: { code: string } };
    if ('messageId' in finalResult) {
      trackUsage('relay_usage', {
        dir: 'out', kind: 'targeted_delete', bot: botAppId,
        conv: parts.conv, channel: parts.channel, thread: parts.thread, msg: truncMsgId(finalResult.messageId),
      }, { durMs });
    } else {
      trackUsage('relay_usage', {
        dir: 'out', kind: 'targeted_delete_failed', bot: botAppId,
        conv: parts.conv, channel: parts.channel, thread: parts.thread,
        code: finalResult.error.code, stage,
        ...(typeof lastHttpStatus === 'number' ? { httpStatus: String(lastHttpStatus) } : {}),
      }, { durMs });
    }
  }
  return result;
}
