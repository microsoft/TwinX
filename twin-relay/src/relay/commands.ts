// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { Activity } from '@microsoft/agents-activity';
import type { ConnectorClient } from '@microsoft/agents-hosting';
import sanitizeHtml from 'sanitize-html';
import { effectiveBotEnabled, type BotRecord } from '../registry/bots-repo.js';
import { getBotState } from './state.js';
import { log } from '../shared/log.js';
import { messageStats } from '../shared/message-stats.js';
import { postTargeted } from './targeted.js';
import type { EnrichResult } from './enrich.js';
import type { TeamsCommandReply, TeamsCommandRequest } from './types.js';

const delivered = new Map<string, number>();
const pending = new Map<string, Promise<boolean>>();
const TIMEOUT_MS = 120_000;
const quotedOrCode = /<(?:blockquote|pre|code|attachment)\b|schema\.skype\.com\/Reply\b/i;
const validId = (id: unknown, max = 2048): id is string =>
  typeof id === 'string' && id.length > 0 && id.length <= max && !/[\s\x00-\x1f\x7f]/.test(id);

const MAX_COMMAND_CARD_BYTES = 24_000;

function isValidCommandCard(card: unknown): card is Record<string, unknown> {
  if (!card || typeof card !== 'object' || Array.isArray(card)) return false;
  if (!('type' in card) || card.type !== 'AdaptiveCard') return false;
  if (!('body' in card) || !Array.isArray(card.body)) return false;
  return Buffer.byteLength(JSON.stringify(card), 'utf8') <= MAX_COMMAND_CARD_BYTES;
}

function isValidCommandSuggestedActions(
  value: unknown,
): value is { to?: string[]; actions: Record<string, unknown>[] } {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return false;
  const candidate = value as { to?: unknown; actions?: unknown };
  if (candidate.to !== undefined && (!Array.isArray(candidate.to) || candidate.to.some(v => typeof v !== 'string'))) {
    return false;
  }
  if (!Array.isArray(candidate.actions) || candidate.actions.length === 0 || candidate.actions.length > 3) {
    return false;
  }
  for (const item of candidate.actions) {
    if (!item || typeof item !== 'object' || Array.isArray(item)) return false;
    const action = item as { type?: unknown; title?: unknown };
    if (action.type !== 'Action.Compose' || typeof action.title !== 'string' || !action.title.trim()) return false;
  }
  return Buffer.byteLength(JSON.stringify(value), 'utf8') <= MAX_COMMAND_CARD_BYTES;
}

async function postPersonalReplyChain(
  client: Pick<ConnectorClient['axiosInstance'], 'post'>,
  botAppId: string,
  chatId: string,
  rootMessageId: string,
  payload: {
    text?: string;
    textFormat?: 'markdown' | 'plain';
    attachments?: Record<string, unknown>[];
    suggestedActions?: { to?: string[]; actions: Record<string, unknown>[] };
  },
): Promise<string> {
  const response = await client.post(
    `v3/conversations/${encodeURIComponent(chatId)}/replyChains/${encodeURIComponent(rootMessageId)}`,
    { type: 'message', ...payload },
    { timeout: 10_000, maxRedirects: 0, maxContentLength: 16_384, validateStatus: () => true },
  );
  const id = response.data?.id;
  if (response.status < 200 || response.status >= 300 || !validId(id, 512)) {
    throw new Error(`Personal thread command reply unconfirmed (HTTP ${response.status ?? 'unknown'})`);
  }
  messageStats.record(botAppId, 'teams', 'sent');
  return id;
}

function isSettingHtmlBody(content: string): boolean {
  let quoted = quotedOrCode.test(content);
  const text = sanitizeHtml(content, {
    allowedTags: [], allowedAttributes: {},
    onOpenTag: (_name, attributes) => {
      // The parser decodes character references in Teams reply metadata.
      if (Object.values(attributes).some(value => /schema\.skype\.com\/Reply\b/i.test(value))) quoted = true;
    },
  });
  return !quoted && !!text.replace(/^[\s\u200b\u2060]+/u, '');
}

export function splitCommandOutput(text: string): string[] {
  const chunks: string[] = [];
  while (text.length > 4_000) {
    let end = text.lastIndexOf('\n', 4_000);
    if (end < 1) end = 4_000;
    else end += 1;
    if (/[\uD800-\uDBFF]/.test(text[end - 1])) end -= 1;
    chunks.push(text.slice(0, end));
    text = text.slice(end);
  }
  if (text) chunks.push(text);
  return chunks;
}

// Only the authenticated raw envelope retains isTargeted in Agents SDK 1.3.1.
export async function handleTeamsCommand(activity: Activity, targeted: unknown, deps: {
  bot: BotRecord;
  tenantId: string;
  connector: ConnectorClient | undefined;
  sendPersonal: (text: string, markdown: boolean, suggestedActions?: { to?: string[]; actions: Record<string, unknown>[] }) => Promise<unknown>;
  sendPersonalCard?: (card: Record<string, unknown>) => Promise<unknown>;
  onOwnerCommand?: () => Promise<void>;
  currentBot: () => Promise<BotRecord | null>;
  enrich?: () => Promise<EnrichResult>;
}): Promise<boolean> {
  if (activity.type !== 'message') return false;
  const privateMessage = targeted === true;
  const kind = activity.conversation?.conversationType;
  const personal = kind === 'personal';
  const normalVisibility = targeted === undefined || targeted === false;
  if (!privateMessage && normalVisibility && !activity.text?.includes('/')) return false;
  const copy = Activity.fromObject(JSON.parse(activity.toJsonString()));
  const raw = copy.removeRecipientMention();
  const text = sanitizeHtml(raw, { allowedTags: [], allowedAttributes: {} })
    .replace(/&(?:nbsp|#160|#xa0);/gi, ' ')
    .replace(/^[\s\u200b\u2060]+|[\s\u200b\u2060]+$/gu, '');
  const setting = /^(?:\/\s*)?setting(?:\s|$)/i.test(text);
  const diagnose = /^(?:\/\s*)?diagnose(?:\s|$)/i.test(text);
  const hasFileCard = /<attachment\b/i.test(raw) || activity.attachments?.some(attachment =>
    typeof attachment.content === 'string' && attachment.contentType?.toLowerCase().startsWith('text/html')
    && /<attachment\b/i.test(attachment.content));
  const addressedSetting = setting && text.startsWith('/') && (kind === 'channel' || kind === 'groupChat')
    && activity.getMentions(activity).some(mention => mention.mentioned?.id?.toLowerCase() === `28:${deps.bot.botAppId.toLowerCase()}`);
  const mentionedText = sanitizeHtml(activity.text ?? '', { allowedTags: ['at'], allowedAttributes: {} })
    .replace(/&(?:nbsp|#160|#xa0);|\u00a0/gi, ' ')
    .replace(/^[\s\u200b\u2060]+/u, '');
  const addressedCommand = (kind === 'channel' || kind === 'groupChat') && text.startsWith('/')
    && activity.value == null && !quotedOrCode.test(raw)
    && activity.getMentions(activity).some(mention => {
      if (mention.mentioned?.id?.toLowerCase() !== `28:${deps.bot.botAppId.toLowerCase()}` || !mention.text) return false;
      const prefix = sanitizeHtml(mention.text, { allowedTags: ['at'], allowedAttributes: {} })
        .replace(/&(?:nbsp|#160|#xa0);|\u00a0/gi, ' ')
        .replace(/^[\s\u200b\u2060]+|[\s\u200b\u2060]+$/gu, '');
      return !!prefix && mentionedText.startsWith(prefix)
        && /^[\u200b\u2060]*\s[\s\u200b\u2060]*\//u.test(mentionedText.slice(prefix.length));
    });
  // Addressing selects the private transport; Main interprets commands and arguments.
  const botAddress = `/twin-${deps.bot.botAppId.slice(0, 8).toLowerCase()}:`;
  if (!privateMessage && normalVisibility && !(personal && text.startsWith('/'))
    && !addressedSetting && !addressedCommand && !text.startsWith(botAddress)) return false;
  const conversationId = activity.conversation?.id;
  const activityId = activity.id;
  const actorOid = activity.from?.aadObjectId, actorMri = activity.from?.id;
  const tenant = (activity.channelData as { tenant?: { id?: string } } | undefined)?.tenant?.id;
  const same = (a: string | undefined, b: string) => a?.toLowerCase() === b.toLowerCase();
  if ((!normalVisibility && !privateMessage) || activity.channelId !== 'msteams'
    || !conversationId || !activityId || !actorOid || !actorMri
    || !privateMessage && addressedCommand && !/^(?:29:|8:orgid:)/i.test(actorMri)
    || !same(tenant, deps.tenantId)
    || activity.conversation?.tenantId && !same(activity.conversation.tenantId, deps.tenantId)
    || !same(activity.recipient?.id, `28:${deps.bot.botAppId}`)) {
    log.warn('[teams-command] invalid envelope', { botAppId: deps.bot.botAppId, activityId: activity.id });
    return true;
  }
  if (setting && ((!privateMessage && !addressedSetting && !(personal && text.startsWith('/')))
    || !/^(?:29:|8:orgid:)/i.test(actorMri) || activity.value != null
    // Teams includes an inline HTML body even for ordinary typed text.
    || activity.attachments?.some(attachment => attachment.contentType !== 'text/html'
      || typeof attachment.content !== 'string'
      || attachment.contentUrl != null || attachment.thumbnailUrl != null || !isSettingHtmlBody(attachment.content))
    || quotedOrCode.test(raw))) {
    log.warn('[teams-command] settings requires native human text', { botAppId: deps.bot.botAppId, activityId: activity.id });
    return true;
  }
  const key = JSON.stringify([deps.bot.botAppId, conversationId, actorOid, activity.id]);
  for (const [id, expires] of delivered) if (expires < Date.now()) delivered.delete(id);
  if (delivered.has(key)) return true;
  const previous = pending.get(key);
  if (previous) return previous;
  log.info('[teams-command] received', {
    botAppId: deps.bot.botAppId, activityId: activity.id, conversationId, actorOid, targeted,
    textLength: text.length,
    attachmentTypes: activity.attachments?.map(attachment => attachment.contentType).slice(0, 8),
    hasFileCard: !!hasFileCard,
  });
  const operation = (async () => {
    const state = getBotState(deps.bot.botAppId), socket = state.socket;
    const data = activity.channelData as { chat?: { id?: unknown }; replyChain?: { id?: unknown } } | undefined;
    const chatId = validId(data?.chat?.id, 2048) ? data.chat.id : undefined;
    const chatRootMessageId = validId(data?.replyChain?.id, 512) ? data.replyChain.id : undefined;
    const personalReplyThread = !privateMessage && personal && chatId && chatRootMessageId && chatRootMessageId !== activityId
      ? { chatId, rootMessageId: chatRootMessageId }
      : undefined;
    const attachments = diagnose ? activity.attachments
      ?.filter(attachment => attachment.contentType?.toLowerCase().startsWith('image/'))
      .map(attachment => ({
        contentType: attachment.contentType!.toLowerCase(), contentUrl: attachment.contentUrl, name: attachment.name,
      })) : undefined;
    let reply: TeamsCommandReply;
    let forwarded = false;
    if (!effectiveBotEnabled(deps.bot)) reply = { ok: false, text: 'This bot is disabled.' };
    else if (!same(actorOid, deps.bot.ownerOid)) reply = { ok: false, text: 'Commands are available only to this bot owner.' };
    else if (text.length > 2048) reply = { ok: false, text: 'Command request exceeds the 2048-character transport limit.' };
    else if (!socket?.connected || !state.caps.includes('teams-commands')
      || !same(state.ownerOid ?? undefined, deps.bot.ownerOid))
      reply = { ok: false, text: 'Commands are not supported by the connected Twin client, or the client is offline. Connect a command-capable client.' };
    else if (attachments?.length && !state.caps.includes('teams-command-images'))
      reply = { ok: false, text: 'Update the Twin client to use images with commands. No command was forwarded.' };
    else {
      try {
        const media = attachments?.length ? await deps.enrich?.() : undefined;
        const chatAddress = state.caps.includes('chat-threads-v1') && (personal || kind === 'groupChat') ? {
          ...(chatId ? { chatId } : {}),
          ...(chatRootMessageId ? { chatRootMessageId } : {}),
        } : {};
        forwarded = true;
        const response: unknown = await socket.timeout(TIMEOUT_MS).emitWithAck('teamsCommand', {
          botAppId: deps.bot.botAppId, tenantId: deps.tenantId, actorOid, conversationId,
          activityId, command: text, deadline: Date.now() + TIMEOUT_MS,
          ...(setting ? { ownerManualSetting: true } : {}),
          ...(attachments?.length ? { attachments, ...media } : {}),
          ...chatAddress,
        } satisfies TeamsCommandRequest);
        if (!response || typeof response !== 'object' || !('ok' in response) || typeof response.ok !== 'boolean'
          || !('text' in response) || typeof response.text !== 'string' || !response.text.length || response.text.length > 160_000
          || ('markdown' in response && response.markdown !== undefined && typeof response.markdown !== 'boolean')
          || ('preformatted' in response && response.preformatted !== undefined && typeof response.preformatted !== 'boolean')
          || ('card' in response && response.card !== undefined && !isValidCommandCard(response.card))
          || ('actionCard' in response && response.actionCard !== undefined && !isValidCommandCard(response.actionCard))
          || ('suggestedActions' in response && response.suggestedActions !== undefined && !isValidCommandSuggestedActions(response.suggestedActions)))
          throw new Error('Unsupported command response shape');
        reply = {
          ok: response.ok, text: response.text,
          markdown: 'markdown' in response && response.markdown === true,
          preformatted: 'preformatted' in response && response.preformatted === true,
          ...('card' in response && isValidCommandCard(response.card) ? { card: response.card } : {}),
          ...('actionCard' in response && isValidCommandCard(response.actionCard) ? { actionCard: response.actionCard } : {}),
          ...('suggestedActions' in response && isValidCommandSuggestedActions(response.suggestedActions)
            ? { suggestedActions: response.suggestedActions } : {}),
        };
      } catch (error) {
        log.warn('[teams-command] client request failed', {
          botAppId: deps.bot.botAppId, conversationId, activityId: activity.id,
          error: error instanceof Error ? error.stack : String(error),
        });
        reply = { ok: false, text: 'Command result unavailable. Check the Twin client before retrying; the operation may already have started.' };
      }
    }
    try {
      const current = await deps.currentBot();
      if (!current || !same(current.ownerOid, deps.bot.ownerOid)) return true;
      if (forwarded && (!effectiveBotEnabled(current) || state.socket !== socket || !socket?.connected
        || !same(state.ownerOid ?? undefined, current.ownerOid))) {
        log.warn('[teams-command] stale result discarded', { botAppId: deps.bot.botAppId, activityId: activity.id });
        return true;
      }
      if (forwarded) await deps.onOwnerCommand?.();
      const sendCard = async (card: Record<string, unknown>) => {
        const attachmentsPayload = [{ contentType: 'application/vnd.microsoft.card.adaptive', content: card }];
        if (personalReplyThread) {
          if (!deps.connector) throw new Error('No authenticated Connector client');
          await postPersonalReplyChain(
            deps.connector.axiosInstance,
            deps.bot.botAppId,
            personalReplyThread.chatId,
            personalReplyThread.rootMessageId,
            { attachments: attachmentsPayload },
          );
        } else if (!privateMessage && personal && deps.sendPersonalCard) {
          await deps.sendPersonalCard(card);
        } else {
          if (!deps.connector) throw new Error('No authenticated Connector client');
          await postTargeted(deps.connector.axiosInstance, deps.bot.botAppId, conversationId, actorMri, {
            attachments: attachmentsPayload,
            ...(privateMessage ? { entities: [{ type: 'targetedMessageInfo', messageId: activity.id }] } : {}),
          });
        }
      };
      if (reply.card && (personalReplyThread || privateMessage || !personal || deps.sendPersonalCard)) {
        await sendCard(reply.card);
      } else {
        const chunks = splitCommandOutput(reply.text);
        for (let i = 0; i < chunks.length; i++) {
          const chunk = chunks[i]!;
          const isLast = i === chunks.length - 1;
          const suggestedActions = isLast ? reply.suggestedActions : undefined;
          // Teams collapses plain newlines. Fence each terminal chunk independently, preserving native bytes.
          const fence = '`'.repeat(Math.max(3, ...[...chunk.matchAll(/`+/g)].map(match => match[0].length + 1)));
          const chunkText = reply.preformatted ? `${fence}\n${chunk}\n${fence}` : chunk;
          const markdown = !!(reply.markdown || reply.preformatted);
          if (personalReplyThread) {
            if (!deps.connector) throw new Error('No authenticated Connector client');
            await postPersonalReplyChain(
              deps.connector.axiosInstance,
              deps.bot.botAppId,
              personalReplyThread.chatId,
              personalReplyThread.rootMessageId,
              {
                text: chunkText,
                textFormat: markdown ? 'markdown' : 'plain',
                ...(suggestedActions ? { suggestedActions } : {}),
              },
            );
          } else if (!privateMessage && personal) {
            await deps.sendPersonal(chunkText, markdown, suggestedActions);
          } else {
            if (!deps.connector) throw new Error('No authenticated Connector client');
            await postTargeted(deps.connector.axiosInstance, deps.bot.botAppId, conversationId, actorMri, {
              text: chunkText, textFormat: markdown ? 'markdown' : 'plain',
              ...(suggestedActions ? { suggestedActions } : {}),
              ...(privateMessage ? { entities: [{ type: 'targetedMessageInfo', messageId: activity.id }] } : {}),
            });
          }
        }
        if (reply.actionCard && (personalReplyThread || privateMessage || !personal || deps.sendPersonalCard)) {
          await sendCard(reply.actionCard);
        }
      }
      delivered.set(key, Date.now() + 600_000);
      log.info('[teams-command] replied', { botAppId: deps.bot.botAppId, activityId: activity.id, ok: reply.ok, hasCard: !!(reply.card || reply.actionCard) });
    } catch (error) {
      log.error('[teams-command] reply failed; no public fallback', {
        botAppId: deps.bot.botAppId, conversationId, activityId: activity.id,
        error: error instanceof Error ? error.stack : String(error),
      });
    }
    return true;
  })();
  pending.set(key, operation);
  try { return await operation; }
  finally { pending.delete(key); }
}
