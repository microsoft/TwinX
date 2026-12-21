// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { randomUUID } from 'node:crypto';
import type { Activity, ConversationReference } from '@microsoft/agents-activity';
import type { ConnectorClient } from '@microsoft/agents-hosting';
import type { Socket } from 'socket.io';
import type { TeamsLayer } from './teams.js';
import type { MembersResultPayload, ReadMembersPayload } from './types.js';
import { state, type BotState } from './state.js';
import { refCacheKey } from './refs-store.js';
import { log } from '../shared/log.js';
import { splitConversation } from '../shared/ids.js';

type MemberScope = NonNullable<MembersResultPayload['scope']>;
export interface MemberContext {
  botAppId: string;
  conversationId: string;
  tenantId: string;
  scope: MemberScope;
  teamId?: string;
  channelId?: string;
  /** Physical Teams chat ID observed on authenticated inbound activity (personal BF IDs differ). */
  chatId?: string;
}
export type MemberRef = ConversationReference & { memberContext?: MemberContext };
type MemberError = NonNullable<MembersResultPayload['error']>;
type MemberPageResult = Pick<MembersResultPayload, 'members' | 'continuationToken' | 'memberPage' | 'error'>;
const TIMEOUT_MS = 15_000;
const MAX_BYTES = 2 * 1024 * 1024;
const MAX_ROWS = 10_000;
const CURSOR_TTL_MS = 5 * 60_000;
const guards = new WeakMap<BotState, {
  busy: boolean;
  nextAt: number;
  cursors: Map<string, { context: string; raw: string; expiresAt: number }>;
}>();

function text(value: unknown, max = 2048): value is string {
  return typeof value === 'string' && value.length > 0 && value.length <= max
    && !/[\x00-\x1f\x7f]/.test(value);
}

function isBot(agentId: unknown, botAppId: string): boolean {
  return typeof agentId === 'string'
    && [botAppId.toLowerCase(), `28:${botAppId.toLowerCase()}`].includes(agentId.toLowerCase());
}

/** Called only after inbound Bot Framework authentication, never on laptop input. */
export function captureMemberContext(
  activity: Activity, botAppId: string, tenantId: string, ref: ConversationReference,
): ConversationReference {
  const result = { ...ref } as MemberRef;
  delete result.memberContext;
  const conversationId = activity.conversation?.id;
  const data = activity.channelData as {
    tenant?: { id?: string }; team?: { id?: string }; channel?: { id?: string }; chat?: { id?: string };
  } | undefined;
  const previous = state.conversationRefs.get(refCacheKey(botAppId, conversationId ?? '')) as MemberRef | undefined;
  const prior = previous?.memberContext;
  const same = !!previous && prior?.botAppId === botAppId && prior.conversationId === conversationId
    && prior.tenantId === tenantId && boundRef(previous, botAppId, tenantId)
    && previous.serviceUrl === ref.serviceUrl;
  const suppliedTenants = [activity.conversation?.tenantId, data?.tenant?.id].filter((id) => id !== undefined);
  if (!conversationId || !tenantId || activity.channelId !== 'msteams'
    || ref.conversation?.id !== conversationId
    || !isBot(ref.agent?.id, botAppId)
    || suppliedTenants.some((id) => id !== tenantId)
    || (!suppliedTenants.length && !same)) return result;
  const kind = activity.conversation?.conversationType;
  const scope = kind === 'channel' || text(data?.team?.id) ? 'team'
    : kind === 'personal' || kind === 'groupChat' ? 'chat'
    : same ? prior.scope : undefined;
  if (!scope) return result;
  result.memberContext = {
    botAppId, conversationId, tenantId, scope,
    ...(scope === 'team' ? {
      teamId: text(data?.team?.id) ? data.team.id : same && prior.scope === 'team' ? prior.teamId : undefined,
      channelId: text(data?.channel?.id) ? data.channel.id
        : same && prior.scope === 'team' && (!data?.team?.id || data.team.id === prior.teamId) ? prior.channelId : undefined,
    } : {
      ...(text(data?.chat?.id) ? { chatId: data.chat.id }
        : data?.chat === undefined && same && prior.scope === 'chat' && prior.chatId ? { chatId: prior.chatId } : {}),
    }),
  };
  return result;
}

function channelRoot(id: string | undefined): string | undefined {
  if (!id || !/^19:[A-Za-z0-9_-]+@thread\.tacv2(?:;messageid=[0-9]+)?$/.test(id)) return undefined;
  return splitConversation(id).channel;
}

function validServiceUrl(value: string | undefined): boolean {
  try {
    const url = new URL(value ?? '');
    return url.protocol === 'https:' && !url.username && !url.password && !url.search && !url.hash;
  } catch {
    return false;
  }
}

export function boundRef(ref: MemberRef, botAppId: string, tenantId: string): boolean {
  const ctx = ref.memberContext;
  return !!tenantId && ref.channelId === 'msteams' && isBot(ref.agent?.id, botAppId)
    && text(ref.conversation?.id) && validServiceUrl(ref.serviceUrl)
    && (ref.conversation.tenantId === tenantId || ref.conversation.tenantId === undefined && ctx?.tenantId === tenantId)
    && (ctx === undefined || !!ctx && ctx.botAppId === botAppId && ctx.tenantId === tenantId
      && ctx.conversationId === ref.conversation.id && ['chat', 'team', 'channel'].includes(ctx.scope));
}

export function resolveMemberRef(botAppId: string, conversationId: string, tenantId: string): MemberRef | undefined {
  let trustedUrls: Set<string | undefined> | undefined;
  const readRef = (ref: MemberRef | undefined, legacy: boolean): MemberRef | undefined => {
    if (!ref || boundRef(ref, botAppId, tenantId)) return ref;
    // Legacy storage was keyed only by conversation: another installed bot
    // could replace its agent/user fields. Reuse routing, not that bot's identity.
    if (!legacy || ref.memberContext !== undefined
      || !['groupChat', 'channel'].includes(ref.conversation?.conversationType ?? '')) return undefined;
    const routing: MemberRef = {
      channelId: ref.channelId,
      serviceUrl: ref.serviceUrl,
      conversation: {
        id: ref.conversation.id, tenantId: ref.conversation.tenantId,
        conversationType: ref.conversation.conversationType,
      },
      agent: { id: `28:${botAppId}`, role: 'bot' },
    };
    if (!boundRef(routing, botAppId, tenantId)) return undefined;
    // Never introduce a token destination from a foreign legacy reference.
    // Pin the complete URL to an existing authenticated route for this bot.
    trustedUrls ??= new Set([...state.conversationRefs].filter(([key, own]) =>
      key === refCacheKey(botAppId, own.conversation?.id)
      && boundRef(own, botAppId, tenantId)).map(([, own]) => own.serviceUrl));
    return trustedUrls.has(routing.serviceUrl) ? routing : undefined;
  };
  const exact = state.conversationRefs.get(refCacheKey(botAppId, conversationId)) as MemberRef | undefined;
  const stored = exact ?? state.conversationRefs.get(refCacheKey(undefined, conversationId)) as MemberRef | undefined;
  const candidate = readRef(stored, !exact);
  if (stored && (!candidate || candidate.conversation.id !== conversationId)) return undefined;
  const ctx = candidate?.memberContext;
  if (candidate && (ctx?.scope === 'chat' || ctx === undefined
    && ['personal', 'groupChat'].includes(candidate.conversation.conversationType ?? ''))) {
    if (channelRoot(conversationId)) return undefined;
    return { ...candidate, memberContext: { botAppId, conversationId, tenantId, scope: 'chat' } };
  }
  const root = channelRoot(conversationId);
  // Existing authenticated team metadata does not depend on inferring the
  // conversation-id shape. Only legacy channel association needs that inference.
  if (!root) return ctx?.scope === 'team' && text(ctx.teamId) ? candidate : undefined;
  if (candidate && (candidate.conversation.conversationType !== 'channel' && ctx?.scope !== 'team' && ctx?.scope !== 'channel'
    || ctx?.channelId !== undefined && ctx.channelId !== root)) return undefined;

  const teams = new Set<string>();
  if (ctx?.scope === 'team' && text(ctx.teamId)) teams.add(ctx.teamId);
  const associated: MemberRef[] = [];
  for (const [key, value] of state.conversationRefs) {
    const id = value.conversation?.id;
    const legacy = key === refCacheKey(undefined, id);
    if (!id || key !== refCacheKey(botAppId, id) && !legacy) continue;
    if (legacy && state.conversationRefs.has(refCacheKey(botAppId, id))) continue;
    const ref = readRef(value, legacy);
    if (!ref) continue;
    const peer = ref.memberContext;
    if (peer?.scope === 'chat') continue;
    const peerRoot = channelRoot(id);
    // Explicit metadata must agree with a canonical channel id when both exist.
    if (peerRoot && peer?.channelId !== undefined && peer.channelId !== peerRoot) continue;
    const explicit = peer?.scope === 'team' && peer.channelId === root && text(peer.teamId);
    const sameChannel = peerRoot === root && (ref.conversation.conversationType === 'channel'
      || peer?.scope === 'team' || peer?.scope === 'channel');
    if (!explicit && !sameChannel) continue;
    if (explicit) teams.add(peer.teamId!);
    associated.push(ref);
  }
  if (teams.size > 1) return undefined;
  // A missing post ref cannot be invented from a sibling. A root UI request can
  // use an associated stored post, but the Connector target remains that full id.
  const source = candidate ?? (conversationId === root
    ? associated.sort((a, b) => a.conversation.id.localeCompare(b.conversation.id))[0] : undefined);
  if (!source) return undefined;
  const teamId = teams.values().next().value;
  return {
    ...source,
    memberContext: {
      botAppId, tenantId, conversationId: source.conversation.id, channelId: root,
      scope: teamId ? 'team' : 'channel', ...(teamId ? { teamId } : {}),
    },
  };
}

function validate(msg: unknown): msg is ReadMembersPayload {
  if (!msg || typeof msg !== 'object' || Array.isArray(msg)) return false;
  const m = msg as ReadMembersPayload;
  return Object.keys(m).every((key) => ['type', 'requestId', 'conversationId', 'pageSize', 'continuationToken'].includes(key))
    && m.type === 'readMembers' && text(m.requestId, 200) && text(m.conversationId)
    && (m.pageSize === undefined || Number.isInteger(m.pageSize) && m.pageSize >= 50 && m.pageSize <= 500)
    && (m.continuationToken === undefined || text(m.continuationToken, 200));
}

export function emitMembersFailure(socket: Pick<Socket, 'emit'>, msg: unknown, error: MemberError): void {
  const id = (msg as { requestId?: unknown } | null)?.requestId;
  log.info('[members] rejected', { requestId: text(id, 200) ? id : '', code: error.code });
  socket.emit('membersResult', {
    type: 'membersResult', requestId: text(id, 200) ? id : '', error,
  } satisfies MembersResultPayload);
}

function failure(code: string, message: string, retryAfterMs?: number): MemberError {
  return { code, message, ...(retryAfterMs === undefined ? {} : { retryAfterMs }) };
}

function mapMembers(data: unknown, scope: MemberScope, pageSize: number): MemberPageResult {
  if (scope !== 'chat' && (!data || typeof data !== 'object' || Array.isArray(data))) {
    throw failure('UPSTREAM_MALFORMED', 'Connector did not return a members object');
  }
  const body = data as { members?: unknown; continuationToken?: unknown } | null;
  const rows = scope === 'chat' ? data : body?.members;
  if (!Array.isArray(rows)) throw failure('UPSTREAM_MALFORMED', 'Connector did not return a members array');
  if (rows.length > MAX_ROWS || Buffer.byteLength(JSON.stringify(data)) > MAX_BYTES) {
    throw failure('RESPONSE_TOO_LARGE', 'Connector roster exceeds the response limit');
  }
  const cursor = scope !== 'chat' ? body?.continuationToken : undefined;
  if (cursor !== undefined && cursor !== null && cursor !== '' && !text(cursor, 8192)) {
    throw failure('UPSTREAM_MALFORMED', 'Connector returned an invalid continuation token');
  }
  const members: NonNullable<MembersResultPayload['members']> = [];
  const memberPage = { received: rows.length, considered: Math.min(rows.length, pageSize), skipped: 0, bots: 0 };
  for (const raw of rows.slice(0, memberPage.considered)) {
    if (!raw || typeof raw !== 'object' || Array.isArray(raw)) {
      memberPage.skipped++;
      continue;
    }
    const row = raw as Record<string, unknown>;
    // Bot app IDs are not human AAD identities, even if Teams returns an objectId.
    if (typeof row.id === 'string' && row.id.startsWith('28:')) {
      if (/^28:[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i.test(row.id)
        && text(row.name, 1024) && row.name.trim()) {
        members.push({ mri: row.id, displayName: row.name.trim() });
      } else {
        memberPage.bots++;
      }
      continue;
    }
    if (!text(row.id) || !/^29:[A-Za-z0-9:_=+/.\-]+$/.test(row.id) || !text(row.name, 1024) || !row.name.trim()) {
      memberPage.skipped++;
      continue;
    }
    // Legacy /members returns objectId; /pagedmembers returns aadObjectId.
    const oid = row.aadObjectId ?? (scope === 'chat' ? row.objectId : undefined);
    const aadOid = typeof oid === 'string' && /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i.test(oid) ? oid : undefined;
    members.push({ mri: row.id, displayName: row.name.trim(), ...(aadOid ? { aadOid } : {}) });
  }
  return {
    members, memberPage,
    ...(typeof cursor === 'string' && cursor ? { continuationToken: cursor } : {}),
    ...(!members.length && memberPage.skipped > 0
      ? { error: failure('NO_USABLE_MEMBERS', 'Connector page contained no usable members') } : {}),
  };
}

export async function handleReadMembers(
  socket: Socket, layer: TeamsLayer, botAppId: string, tenantId: string, msg: unknown,
): Promise<void> {
  if (!validate(msg)) {
    emitMembersFailure(socket, msg, failure('BAD_REQUEST', 'Invalid readMembers request'));
    return;
  }
  const started = Date.now();
  let scope: MemberScope | undefined;
  const respond = (result: Omit<MembersResultPayload, 'type' | 'requestId'>) => {
    socket.emit('membersResult', { type: 'membersResult', requestId: msg.requestId, ...result } satisfies MembersResultPayload);
    log.info('[members] result', {
      botAppId, conversationId: msg.conversationId, requestId: msg.requestId,
      scope, code: result.error?.code ?? 'OK', count: result.members?.length,
      ...result.memberPage,
      hasMore: !!result.continuationToken, durationMs: Date.now() - started,
    });
  };
  const botState = state.bots.get(botAppId);
  if (!socket.connected || !botState || botState.socket?.id !== socket.id) {
    respond({ error: failure('FORBIDDEN', 'Socket is no longer active for this bot') });
    return;
  }
  const ref = resolveMemberRef(botAppId, msg.conversationId, tenantId);
  const context = ref?.memberContext;
  const adapter = layer.adapters.get(botAppId);
  if (!ref || !context || !adapter || context.botAppId !== botAppId
    || context.conversationId !== ref.conversation?.id || context.tenantId !== tenantId
    || context.conversationId !== msg.conversationId && (context.scope === 'chat' || context.channelId !== msg.conversationId)
    || ref.conversation?.tenantId && ref.conversation.tenantId !== tenantId
    || ref.channelId !== 'msteams' || !isBot(ref.agent?.id, botAppId)
    || !['chat', 'team', 'channel'].includes(context.scope)
    || context.scope === 'team' && !text(context.teamId)) {
    respond({ error: failure('CONTEXT_UNAVAILABLE', 'Fresh authenticated Teams context is required for this bot and conversation') });
    return;
  }
  if (!validServiceUrl(ref.serviceUrl)) {
    respond({ error: failure('CONTEXT_UNAVAILABLE', 'Trusted Teams service URL is unavailable') });
    return;
  }
  scope = context.scope;
  if (scope === 'chat' && msg.continuationToken) {
    respond({ scope, error: failure('BAD_REQUEST', 'Chat membership is not paged') });
    return;
  }
  let guard = guards.get(botState);
  if (!guard) {
    guard = { busy: false, nextAt: 0, cursors: new Map() };
    guards.set(botState, guard);
  }
  const pageSize = msg.pageSize ?? 200;
  const target = scope === 'team' ? context.teamId! : context.conversationId;
  const cursorContext = JSON.stringify([botAppId, tenantId, msg.conversationId, context.conversationId, scope, target, ref.serviceUrl, pageSize]);
  const now = Date.now();
  for (const [key, value] of guard.cursors) if (value.expiresAt <= now) guard.cursors.delete(key);
  const cursor = msg.continuationToken ? guard.cursors.get(msg.continuationToken) : undefined;
  if (msg.continuationToken && (!cursor || cursor.context !== cursorContext)) {
    respond({ scope, error: failure('INVALID_CURSOR', 'Cursor is expired or belongs to another context') });
    return;
  }
  if (guard.busy || now < guard.nextAt) {
    respond({ scope, error: failure('RATE_LIMITED', 'Only one membership read per bot per second is allowed', Math.max(1000, guard.nextAt - now)) });
    return;
  }
  guard.busy = true;
  guard.nextAt = now + 1000;
  const controller = new AbortController();
  let timer: NodeJS.Timeout | undefined;
  try {
    let result: MemberPageResult | undefined;
    let callbackError: MemberError | undefined;
    const timeout = new Promise<never>((_, reject) => {
      timer = setTimeout(() => {
        controller.abort();
        reject(failure('TIMEOUT', 'Membership read timed out'));
      }, TIMEOUT_MS);
    });
    await Promise.race([timeout, adapter.continueConversation(botAppId, ref, async (ctx) => {
      // Authentication can finish after the deadline; do not start a late GET.
      if (controller.signal.aborted) return;
      try {
        const connector = ctx.turnState.get(adapter.ConnectorClientKey) as ConnectorClient | undefined;
        if (!connector?.axiosInstance) throw failure('UPSTREAM_FAILED', 'Authenticated connector is unavailable');
        const url = `v3/conversations/${encodeURIComponent(target)}/${scope === 'chat' ? 'members' : 'pagedmembers'}`;
        const response = await connector.axiosInstance.get(url, {
          ...(scope !== 'chat' ? { params: { pageSize, ...(cursor ? { continuationToken: cursor.raw } : {}) } } : {}),
          signal: controller.signal, timeout: TIMEOUT_MS, maxContentLength: MAX_BYTES,
          maxRedirects: 0,
          // The installed SDK's rejection interceptor strips response status and
          // headers. Inspect HTTP failures here so 403/429 remain distinguishable.
          validateStatus: () => true,
        });
        if (response.status === 403) throw failure('FORBIDDEN', 'Teams denied access to this roster');
        if (response.status === 429) {
          const retry = String(response.headers?.['retry-after'] ?? '');
          const delay = /^\d+(\.\d+)?$/.test(retry) ? Number(retry) * 1000 : Date.parse(retry) - Date.now();
          throw failure('RATE_LIMITED', 'Teams throttled the membership read', Number.isFinite(delay) ? Math.max(0, delay) : 1000);
        }
        if (response.status !== 200) throw failure('UPSTREAM_FAILED', `Connector returned HTTP ${response.status}`);
        result = mapMembers(response.data, scope!, pageSize);
      } catch (error) {
        const err = error as { code?: string };
        callbackError = ['FORBIDDEN', 'RATE_LIMITED', 'UPSTREAM_FAILED', 'UPSTREAM_MALFORMED', 'RESPONSE_TOO_LARGE'].includes(err?.code ?? '')
          ? error as MemberError
          : failure(controller.signal.aborted || ['ECONNABORTED', 'ETIMEDOUT', 'ERR_CANCELED'].includes(err?.code ?? '') ? 'TIMEOUT' : 'UPSTREAM_FAILED', 'Connector membership read failed');
      }
    })]);
    if (callbackError) throw callbackError;
    if (!result) throw failure('UPSTREAM_FAILED', 'Adapter completed without a membership response');
    if (result.continuationToken) {
      while (guard.cursors.size >= 32) guard.cursors.delete(guard.cursors.keys().next().value!);
      const token = randomUUID();
      guard.cursors.set(token, { context: cursorContext, raw: result.continuationToken, expiresAt: Date.now() + CURSOR_TTL_MS });
      result.continuationToken = token;
    }
    respond({ scope, ...result });
  } catch (error) {
    const err = error as MemberError;
    respond({ scope, error: ['TIMEOUT', 'FORBIDDEN', 'RATE_LIMITED', 'UPSTREAM_FAILED', 'UPSTREAM_MALFORMED', 'RESPONSE_TOO_LARGE'].includes(err?.code)
      ? err : failure('UPSTREAM_FAILED', 'Adapter membership read failed') });
  } finally {
    if (timer) clearTimeout(timer);
    controller.abort();
    guard.busy = false;
  }
}
