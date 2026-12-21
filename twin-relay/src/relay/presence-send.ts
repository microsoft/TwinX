// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { Activity, type ConversationReference } from '@microsoft/agents-activity';
import type { ConnectorClient } from '@microsoft/agents-hosting';
import type { BotsRepo } from '../registry/bots-repo.js';
import type { PresenceStateRow } from '../registry/backend.js';
import { log } from '../shared/log.js';
import { messageStats } from '../shared/message-stats.js';
import { truncMsgId } from '../shared/ids.js';
import { boundRef } from './members.js';
import { refCacheKey } from './refs-store.js';
import { ensureRefName } from './refs.js';
import { state } from './state.js';
import type { TeamsLayer } from './teams.js';
import type { PresenceSendResult } from './presence.js';

export function ownerPresenceRef(
  refs: ReadonlyMap<string, ConversationReference>,
  botAppId: string,
  ownerOid: string,
  tenantId: string,
): ConversationReference | undefined {
  return selectOwnerPresenceTarget(refs, botAppId, ownerOid, tenantId).ref;
}

export function selectOwnerPresenceTarget(
  refs: ReadonlyMap<string, ConversationReference>,
  botAppId: string,
  ownerOid: string,
  tenantId: string,
): {
  ref?: ConversationReference;
  result: 'selected' | 'missing' | 'ambiguous';
  source: 'new' | 'legacy' | null;
} {
  const exact: ConversationReference[] = [];
  const legacy: ConversationReference[] = [];
  for (const [key, ref] of refs) {
    if (!boundRef(ref, botAppId, tenantId) || ref.conversation.conversationType !== 'personal'
      || ref.user?.aadObjectId?.toLowerCase() !== ownerOid.toLowerCase()
      || (ref.user?.tenantId !== undefined && ref.user.tenantId.toLowerCase() !== tenantId.toLowerCase())) continue;
    const id = ref.conversation.id;
    if (key === refCacheKey(botAppId, id)) exact.push(ref);
    else if (key === refCacheKey(undefined, id) && !refs.has(refCacheKey(botAppId, id))) legacy.push(ref);
  }
  const candidates = exact.length ? exact : legacy;
  return {
    ref: candidates.at(-1),
    result: candidates.length ? 'selected' : 'missing',
    source: exact.length ? 'new' : legacy.length ? 'legacy' : null,
  };
}

interface SenderOptions {
  repo: BotsRepo;
  tenantId: string;
  getLayer: () => TeamsLayer;
  readGates: (botAppId: string) => Promise<{ adminEnabled: boolean; botEnabled: boolean }>;
  isPersistedCurrent?: (row: PresenceStateRow) => Promise<boolean>;
}

export function presenceNotificationText(name: string, row: PresenceStateRow): string {
  const clean = name.replace(/[\r\n]/g, ' ');
  const fence = '`'.repeat(Math.max(0, ...(clean.match(/`+/g) ?? []).map(run => run.length)) + 1);
  const content = clean.startsWith('`') || clean.endsWith('`') ? ` ${clean} ` : clean;
  const time = new Date(row.confirmedAt).toISOString().slice(0, 19).replace('T', ' ') + ' (UTC+0)';
  return `System Notification: ${row.state === 'offline' ? '\u26a0\ufe0f' : '\u2705'} Your bot ${fence}${content}${fence} is ${row.state} at ${time}.`;
}

export async function sendPresence(
  options: SenderOptions,
  row: PresenceStateRow,
  isCurrent: () => boolean,
  suppressionReason?: string,
): Promise<PresenceSendResult> {
  let gates = await options.readGates(row.botAppId);
  let persistedCurrent = await options.isPersistedCurrent?.(row) ?? true;
  const bot = options.repo.getByBotAppId(row.botAppId);
  const target = bot
    ? selectOwnerPresenceTarget(state.conversationRefs, bot.botAppId, bot.ownerOid, options.tenantId)
    : { result: 'missing', source: null, ref: undefined } as const;
  const reasons = (): string[] => [
    ...(!gates.adminEnabled ? ['admin_disabled'] : []),
    ...(!gates.botEnabled ? ['bot_disabled'] : []),
    ...(!bot ? ['bot_unavailable'] : []),
    ...(target.result === 'missing' ? ['no_owner_conversation'] : []),
    ...(target.result === 'ambiguous' ? ['ambiguous_owner_conversation'] : []),
    ...(!isCurrent() ? ['state_changed'] : []),
    ...(!persistedCurrent ? ['connection_superseded'] : []),
    ...(suppressionReason ? [suppressionReason] : []),
  ];
  const decision = (stage: string, blocked: string[]): PresenceSendResult | undefined => {
    log.info('[presence] delivery evaluated', {
      botAppId: row.botAppId, state: row.state, confirmedAt: row.confirmedAt,
      ...gates, targetResult: target.result, targetSource: target.source,
      conversationId: target.ref?.conversation.id,
      stage, decision: blocked.length ? 'suppressed' : 'send', reasons: blocked,
    });
    return blocked.length ? { kind: 'skipped', reason: blocked.join(',') } : undefined;
  };
  const blocked = decision('eligibility', reasons());
  if (blocked) return blocked;
  const ref = target.ref;
  if (!bot || !ref) throw new Error('Presence target invariant failed');
  const adapter = options.getLayer().adapters.get(bot.botAppId);
  if (!adapter) return decision('adapter', ['adapter_unavailable'])!;

  const outcome: { result: PresenceSendResult } = { result: { kind: 'failed', code: 'NO_SEND_RESULT' } };
  let callbackError: unknown;
  try {
    await adapter.continueConversation(bot.botAppId, ensureRefName(ref), async (ctx) => {
      try {
        gates = await options.readGates(bot.botAppId);
        persistedCurrent = await options.isPersistedCurrent?.(row) ?? true;
        const blocked = decision('before_send', [
          ...reasons(),
          ...(options.repo.getByBotAppId(bot.botAppId)?.ownerOid !== bot.ownerOid ? ['owner_changed'] : []),
        ]);
        if (blocked) {
          outcome.result = blocked;
          return;
        }
        const connector = ctx.turnState.get(adapter.ConnectorClientKey) as ConnectorClient | undefined;
        if (!connector) throw new Error('Authenticated bot connector unavailable');
        const activity = Activity.fromObject({
          type: 'message', textFormat: 'markdown',
          text: presenceNotificationText(bot.displayName, row),
        }).applyConversationReference({ ...ensureRefName(ref), activityId: undefined });
        // As in members.ts: inspect HTTP responses before the SDK strips status/Retry-After.
        const response = await connector.axiosInstance.post(
          `v3/conversations/${encodeURIComponent(ref.conversation.id)}/activities`,
          activity.toJsonString(),
          { headers: { 'Content-Type': 'application/json' }, validateStatus: () => true, maxRedirects: 0, timeout: 15_000 },
        );
        if (response.status >= 200 && response.status < 300) {
          const messageId: unknown = response.data?.id;
          outcome.result = typeof messageId === 'string' && messageId.length > 0
            ? { kind: 'sent', messageId } : { kind: 'failed', code: 'EMPTY_MESSAGE_ID' };
        } else {
          const retry = String(response.headers?.['retry-after'] ?? '');
          const retryDelay = /^\d+(\.\d+)?$/.test(retry) ? Number(retry) * 1000 : Date.parse(retry) - Date.now();
          outcome.result = {
            kind: 'failed', code: `HTTP_${response.status}`,
            ...((response.status === 429 || response.status >= 500 && response.status <= 599)
              ? { retryAfterMs: Number.isFinite(retryDelay) ? Math.max(1_000, retryDelay) : 10_000 } : {}),
          };
        }
      } catch (error) {
        callbackError = error;
      }
    });
    if (callbackError) throw callbackError;
  } catch (error) {
    log.error('[presence] send failed', {
      botAppId: bot.botAppId, state: row.state,
      err: error instanceof Error ? error.stack : 'Connector failed; delivery outcome unknown',
    });
    return { kind: 'failed', code: 'OUTCOME_UNKNOWN' };
  }
  const result = outcome.result;
  if (result.kind === 'sent') {
    messageStats.record(bot.botAppId, 'teams', 'sent');
    log.info('[presence] sent', {
      botAppId: bot.botAppId, state: row.state, confirmedAt: row.confirmedAt, messageId: truncMsgId(result.messageId),
    });
  } else if (result.kind === 'failed') {
    log.warn('[presence] send failed', { botAppId: bot.botAppId, state: row.state, code: result.code });
  }
  return result;
}
