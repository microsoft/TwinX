// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Laptop -> Teams: handle a sendActivity / updateActivity request.
//
// Authentication boundary: this handler trusts `callerBotAppId` from the
// socket binding (validated in ws.ts:authorize against the bearer token's
// oid + the bot's registered owner). It then calls
// `adapter.continueConversation(callerBotAppId, ref, ...)`, which signs the
// HTTPS POST to Teams with that bot's AAD credentials. Teams itself rejects
// (403 / "BotNotInConversationRoster") if the bot isn't actually installed
// in the conversation — that is the real cross-tenant guarantee, not any
// state in the relay.
//
// We used to maintain a `state.convBot: Map<convId, botAppId>` preflight
// here to short-circuit Teams round-trips, but it was single-owner and
// trampled by inbound from any second bot installed in the same chat
// (yielding spurious "caller does not own this conversation" rejections
// for legitimate multi-bot chats). The map is gone; the preflight is gone.
// If the laptop targets a conversation Teams doesn't think it's in, Teams
// answers — at the cost of one extra HTTPS round-trip per misdirected send,
// which is negligible (misdirected sends are rare).
//
// Per-bot adapter selection: outbound goes through the adapter for the
// caller's bot (validated by the WS handshake).

import type { Activity, ConversationReference } from '@microsoft/agents-activity';
import type { ConnectorClient } from '@microsoft/agents-hosting';
import type { Socket } from 'socket.io';
import { createHash } from 'node:crypto';

import { getConversationRef, persistRef, state } from './state.js';
import { refCacheKey } from './refs-store.js';
import { channelThread } from './targeted.js';
import { deliverChatThread, type ChatThreadPayload, type ChatThreadOperation } from './chat-thread.js';
import type { MemberRef } from './members.js';
import { exactPeerRef, PeerQualificationError } from '../peer/teams-scope.js';
import { peerConversationAfterSend } from '../peer/addressing.js';
import type {
  SendActivityPayload, SendResultPayload, UpdateActivityPayload, DeleteActivityPayload, ReactActivityPayload,
  PeerDeliveryAcceptedItem, PeerDeliveryAcceptedPayload, PeerDeliveryFailedPayload, PeerDeliveryFailureItem,
} from './types.js';
import { applyClientOverrides } from './refs.js';
import { attachAiGeneratedLabel } from './ai-label.js';
import { peerMentionContent, stripBotMentionsForTeams } from './bot-mentions.js';
import type { TeamsLayer } from './teams.js';
import type { BotsRepo } from '../registry/bots-repo.js';
import { PeerOutboundDeliveryError, type PeerRelayService } from '../peer/service.js';
import { log } from '../shared/log.js';
import { splitConversation, truncMsgId } from '../shared/ids.js';
import { trackUsage } from '../shared/telemetry.js';

function peerRequestId(clientMessageId: string, targetBotId: string): string {
  const readable = `${clientMessageId}:${targetBotId}`;
  if (readable.length <= 200) return readable;
  return `outbound-${createHash('sha256').update(clientMessageId).update('\0').update(targetBotId).digest('hex')}`;
}

function rememberSentThreadRef(
  botAppId: string, tenantId: string, ref: ConversationReference,
  conversationId: string, messageId: string, activity: Record<string, unknown>,
): void {
  const threadId = peerConversationAfterSend(conversationId, messageId);
  if (activity.type !== 'message' || !/^\d+$/.test(messageId) || threadId.length > 2048
    || !channelThread.test(threadId) || state.conversationRefs.has(refCacheKey(botAppId, threadId))) return;
  const fields = { botAppId, conversationId: threadId };
  if (['conversation', 'serviceUrl', 'recipient', 'from', 'replyToId'].some(key => key in activity)) {
    log.warn('[refs] outbound thread capture skipped', { ...fields, reason: 'activity_route_override' });
    return;
  }
  try {
    const trusted = exactPeerRef(botAppId, conversationId, tenantId);
    if (ref.conversation.id !== conversationId || ref.serviceUrl !== trusted.serviceUrl
      || trusted.conversation.conversationType !== 'channel') {
      log.warn('[refs] outbound thread capture skipped', { ...fields, reason: 'unmatched_trusted_route' });
      return;
    }
    const sentRef: MemberRef = {
      ...trusted, activityId: undefined,
      conversation: { ...trusted.conversation, id: threadId },
      memberContext: { ...trusted.memberContext!, conversationId: threadId },
    };
    // persistRef installs the exact route synchronously; disk failure must not replay a successful post.
    void persistRef(botAppId, threadId, sentRef).then(
      () => log.info('[refs] outbound thread persisted', fields),
      error => log.warn('[refs] outbound upsert failed', { ...fields, err: (error as Error).message }),
    );
  } catch (error) {
    log.warn('[refs] outbound thread capture skipped', { ...fields,
      reason: error instanceof PeerQualificationError ? 'no_trusted_route' : 'capture_failed',
      err: (error as Error).message });
  }
}

async function routeCommittedPeerMentions(
  peerService: PeerRelayService | undefined,
  sourceBotId: string,
  msg: SendActivityPayload,
  teamsMessageId?: string,
): Promise<{
  error?: SendResultPayload['error'];
  clientMessageId?: string;
  acceptedPeerTargetIds?: string[];
  acceptedPeers?: PeerDeliveryAcceptedItem[];
  failedPeerTargets?: PeerDeliveryFailureItem[];
  peerRateLimited?: boolean;
}> {
  const activity = msg.activity as {
    type?: unknown;
    text?: unknown;
    entities?: unknown;
    channelData?: {
      twinCommittedMessage?: unknown;
      twinClientMessageId?: unknown;
      twinPeerNetworkEnabled?: unknown;
    };
  };
  if (
    !peerService ||
    activity.channelData?.twinPeerNetworkEnabled !== true ||
    activity.type !== 'message' ||
    activity.channelData?.twinCommittedMessage !== true
  ) {
    return {};
  }
  const content = peerMentionContent(msg.activity as Record<string, unknown>);
  if (!content.text.trim()) return {};
  const clientMessageId = typeof msg.clientMessageId === 'string'
    ? msg.clientMessageId
    : typeof activity.channelData.twinClientMessageId === 'string'
      ? activity.channelData.twinClientMessageId
      : '';
  if (!clientMessageId || clientMessageId.length > 256) {
    return { error: { code: 'BAD_REQUEST', message: 'committed message is missing a stable clientMessageId' } };
  }
  const entities = content.entities;
  const mentionedIds = new Set<string>();
  for (const entity of entities) {
    if (!entity || typeof entity !== 'object') continue;
    const mentioned = (entity as { type?: unknown; mentioned?: { id?: unknown } }).mentioned;
    if ((entity as { type?: unknown }).type !== 'mention' || typeof mentioned?.id !== 'string') continue;
    const rawId = mentioned.id.toLowerCase();
    const id = rawId.replace(/^28:/, '');
    if (rawId.startsWith('28:') && /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/.test(id)) {
      mentionedIds.add(id);
    }
  }
  // Self-mentions remain in Teams, but must not become Peer recipients.
  mentionedIds.delete(sourceBotId.toLowerCase());
  if (!mentionedIds.size) return {};

  let replyToTargetBotId: string | undefined;
  let replyToMessageId: string | undefined;
  if (msg.peerReplyTo !== undefined) {
    const rawTarget = typeof msg.peerReplyTo?.targetBotId === 'string'
      ? msg.peerReplyTo.targetBotId.trim().toLowerCase()
      : '';
    const rawMessageId = typeof msg.peerReplyTo?.messageId === 'string'
      ? msg.peerReplyTo.messageId.trim()
      : '';
    if (
      /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/.test(rawTarget)
      && rawMessageId.length > 0
      && rawMessageId.length <= 256
      && !/[\u0000-\u001f\u007f]/.test(rawMessageId)
    ) {
      replyToTargetBotId = rawTarget;
      replyToMessageId = rawMessageId;
    } else {
      log.warn('[outbound-peer] ignoring invalid peerReplyTo metadata', {
        requestId: msg.requestId,
        clientMessageId,
        sourceBotId,
        conversationId: msg.conversationId,
      });
    }
  }

  const targets = [...mentionedIds];
  const targetInputs = targets.map((targetBotId) => ({
    requestId: peerRequestId(clientMessageId, targetBotId),
    targetBotId,
    ...(replyToTargetBotId === targetBotId && replyToMessageId ? { replyTo: replyToMessageId } : {}),
  }));
  try {
    const outcome = await peerService.sendMentionsFromOutbound(sourceBotId, {
      clientMessageId,
      conversationId: msg.conversationId,
      text: content.text,
      targets: targetInputs,
      ...(teamsMessageId ? { teamsMessageId } : {}),
    });
    if (outcome.rateLimited) {
      return {
        clientMessageId,
        acceptedPeerTargetIds: [],
        acceptedPeers: [],
        failedPeerTargets: targetInputs.map(({ targetBotId, requestId }) => ({
          targetBotId,
          peerRequestId: requestId,
          code: 'RATE_LIMITED',
          message: 'Peer forwarding is rate-limited',
        })),
        peerRateLimited: true,
      };
    }
    const acceptedPeers = outcome.accepted;
    const acceptedPeerTargetIds = acceptedPeers.length
      ? acceptedPeers.map((item) => item.targetBotId)
      : targets;
    log.info('[outbound-peer] recipients classified', {
      event: 'peer.outbound.recipients.classified',
      requestId: msg.requestId,
      clientMessageId,
      sourceBotId,
      conversationId: msg.conversationId,
      mentionCount: mentionedIds.size,
      eligibleBotCount: targets.length,
      rejectedBotCount: 0,
    });
    if (targets.length) {
      log.info('[outbound-peer] recipients accepted', {
        event: 'peer.outbound.acceptance.succeeded',
        requestId: msg.requestId,
        clientMessageId,
        sourceBotId,
        targetBotIds: acceptedPeerTargetIds,
        conversationId: msg.conversationId,
        backendState: 'accepted',
      });
    }
    return { clientMessageId, acceptedPeerTargetIds, acceptedPeers };
  } catch (error) {
    const errorCode = typeof (error as { code?: unknown })?.code === 'string'
      ? (error as { code: string }).code
      : 'SEND_FAILED';
    const errorMessage = error instanceof Error ? error.message : String(error);
    const acceptedPeerTargetIds = error instanceof PeerOutboundDeliveryError
      ? error.acceptedTargetIds
      : [];
    const acceptedPeers: PeerDeliveryAcceptedItem[] = error instanceof PeerOutboundDeliveryError
      ? error.acceptedTargets
      : [];
    const failedPeerTargets: PeerDeliveryFailureItem[] = error instanceof PeerOutboundDeliveryError
      ? error.failures
      : targetInputs.map(({ targetBotId, requestId }) => ({
          targetBotId,
          peerRequestId: requestId,
          code: errorCode,
          message: errorMessage,
        }));
    log.error('[outbound-peer] acceptance failed', {
      event: 'peer.outbound.acceptance.failed',
      requestId: msg.requestId,
      clientMessageId,
      sourceBotId,
      targetBotIds: failedPeerTargets.map((f) => f.targetBotId),
      acceptedTargetBotIds: acceptedPeerTargetIds,
      conversationId: msg.conversationId,
      errorClass: error instanceof Error ? error.name : 'UnknownError',
      errorMessage,
      ...(error instanceof Error && error.stack ? { errorStack: error.stack.slice(0, 8_192) } : {}),
    });
    return {
      clientMessageId,
      acceptedPeerTargetIds,
      acceptedPeers,
      failedPeerTargets,
      error: { code: 'SEND_FAILED', message: 'Peer recipient delivery was not accepted' },
    };
  }
}

type PeerRoutingOutcome = Omit<Awaited<ReturnType<typeof routeCommittedPeerMentions>>, 'error'> & {
  error?: { code: string; message: string };
};

function peerBackendState(peerResult: PeerRoutingOutcome): string {
  return peerResult.peerRateLimited ? 'rate-limited'
    : peerResult.error
      ? (peerResult.acceptedPeerTargetIds?.length ? 'partial-failed' : 'failed')
      : peerResult.acceptedPeerTargetIds?.length ? 'accepted' : 'not-applicable';
}

async function forwardCommittedPeerMentions(
  socket: Socket,
  peerService: PeerRelayService | undefined,
  callerBotAppId: string,
  msg: SendActivityPayload,
  messageId: string,
): Promise<PeerRoutingOutcome> {
  // ponytail: no durable Relay outbox yet; failed forwarding is logged and reported to the sender, not replayed.
  // Teams success must never become SEND_FAILED merely because Peer is unavailable.
  const deliveryConversationId = peerConversationAfterSend(msg.conversationId, messageId);
  const peerResult = await routeCommittedPeerMentions(peerService, callerBotAppId, {
    ...msg,
    conversationId: deliveryConversationId,
  }, messageId).catch((error) => {
    log.error('[outbound-peer] forwarding failed after Teams send', {
      requestId: msg.requestId, messageId, botAppId: callerBotAppId, conversationId: msg.conversationId,
      err: error instanceof Error ? error.stack : String(error),
    });
    return {
      clientMessageId: msg.clientMessageId,
      acceptedPeerTargetIds: [] as string[],
      acceptedPeers: [] as PeerDeliveryAcceptedItem[],
      failedPeerTargets: [] as PeerDeliveryFailureItem[],
      peerRateLimited: false,
      error: { code: 'PEER_FAILED', message: 'Peer forwarding failed' },
    };
  });
  if (peerResult.acceptedPeers?.length) {
    emitPeerDeliveryAccepted(socket, {
      type: 'peerDeliveryAccepted',
      requestId: msg.requestId,
      clientMessageId: peerResult.clientMessageId ?? msg.clientMessageId ?? '',
      messageId,
      conversationId: deliveryConversationId,
      accepted: peerResult.acceptedPeers,
    });
  }
  if (peerResult.failedPeerTargets?.length) {
    emitPeerDeliveryFailed(socket, {
      type: 'peerDeliveryFailed',
      requestId: msg.requestId,
      clientMessageId: peerResult.clientMessageId ?? msg.clientMessageId ?? '',
      messageId,
      conversationId: deliveryConversationId,
      reason: peerResult.peerRateLimited ? 'rate-limited' : 'failed',
      failures: peerResult.failedPeerTargets,
      acceptedTargetBotIds: peerResult.acceptedPeerTargetIds ?? [],
    });
  }
  return peerResult;
}

async function handleChatThreadOutbound(
  socket: Socket,
  layer: TeamsLayer,
  botAppId: string,
  msg: ChatThreadPayload,
  operation: ChatThreadOperation,
  peerService?: PeerRelayService,
  callerBotAppId: string = botAppId,
): Promise<void> {
  state.outboundInFlight++;
  const startedAt = Date.now();
  try {
    const result = await deliverChatThread(layer, botAppId, msg, operation);
    const socketConnected = emitResult(socket, { type: 'sendResult', requestId: msg.requestId, ...result });
    const peerResult = operation === 'send' && !result.error && result.messageId
      ? await forwardCommittedPeerMentions(socket, peerService, callerBotAppId, msg as SendActivityPayload, result.messageId)
      : undefined;
    const parts = splitConversation(msg.conversationId);
    const dur = Date.now() - startedAt;
    log.info('[outbound] chat thread result', { req: msg.requestId, bot: botAppId, operation, dur,
      socketConnected,
      chatId: msg.chatThread?.chatId, rootMessageId: msg.chatThread?.rootMessageId,
      upstreamStatus: result.upstreamStatus, errorCode: result.error?.code,
      connectorCode: result.error?.connectorCode,
      ...(peerResult ? {
        peerTargetCount: peerResult.acceptedPeerTargetIds?.length ?? 0,
        peerFailedTargetCount: peerResult.failedPeerTargets?.length ?? 0,
        backendState: peerBackendState(peerResult),
        displayState: 'posted',
      } : {}) });
    trackUsage('relay_usage', { dir: 'out', kind: result.error ? `${operation}_failed` : operation,
      bot: botAppId, conv: parts.conv, channel: parts.channel, thread: parts.thread,
      ...(result.messageId ? { msg: truncMsgId(result.messageId) } : {}) }, { durMs: dur });
  } finally {
    state.outboundInFlight = Math.max(0, state.outboundInFlight - 1);
  }
}

export async function handleOutbound(
  socket: Socket,
  layer: TeamsLayer,
  repo: BotsRepo,
  callerBotAppId: string,
  msg: SendActivityPayload,
  peerService?: PeerRelayService,
): Promise<void> {
  const { requestId } = msg ?? {};
  if (!requestId || typeof requestId !== 'string') {
    log.warn('[outbound] dropping sendActivity without requestId');
    return;
  }

  const validationError = validate(msg);
  if (validationError) {
    emitResult(socket, { type: 'sendResult', requestId, error: validationError });
    return;
  }

  const bot = repo.getByBotAppId(callerBotAppId);
  if (!bot) {
    emitResult(socket, {
      type: 'sendResult',
      requestId,
      error: { code: 'BAD_REQUEST', message: 'no bot registered' },
    });
    return;
  }
  const adapter = layer.adapters.get(bot.botAppId);
  if (!adapter) {
    emitResult(socket, {
      type: 'sendResult',
      requestId,
      error: { code: 'SEND_FAILED', message: 'no adapter for bot — relay was not rebuilt after register' },
    });
    log.error('[outbound] no adapter for bot', { bot: bot.botAppId.slice(0, 8) });
    return;
  }

  if (msg.chatThread !== undefined) {
    await handleChatThreadOutbound(socket, layer, bot.botAppId, msg, 'send', peerService, callerBotAppId);
    return;
  }

  const cachedRef = getConversationRef(bot.botAppId, msg.conversationId);
  const refSource = cachedRef ? 'cached' : 'minimal';
  const ref = resolveRef(msg, bot.botAppId);
  if (!ref) {
    const socketConnected = emitResult(socket, {
      type: 'sendResult',
      requestId,
      error: {
        code: 'MISSING_SERVICE_URL',
        message: `no cached ConversationReference for ${msg.conversationId} and no serviceUrl in request`,
      },
    });
    const noRefParts = splitConversation(msg.conversationId);
    log.warn('[outbound] no ref', { req: requestId, bot: bot.botAppId, conv: noRefParts.conv, socketConnected });
    trackUsage('relay_usage', { dir: 'out', kind: 'no_ref', bot: bot.botAppId, conv: noRefParts.conv, channel: noRefParts.channel, thread: noRefParts.thread });
    return;
  }
  const safeRef = applyClientOverrides(ref, {
    conversationName: msg.conversationName,
    recipient: msg.recipient,
  });

  state.outboundInFlight++;
  const t0 = Date.now();
  // Typing indicators are ephemeral: Teams returns NO messageId for a
  // `type:'typing'` activity, so the missing-messageId path below is NOT a
  // failure for them. Track it so we report success instead of a silent_fail.
  const isEphemeral = (msg.activity as { type?: string } | undefined)?.type === 'typing';
  try {
    let messageId: string | undefined;
    // Teams rejects bot-to-bot mention entities and then mis-binds the surviving
    // ones by position (#484). Send a copy without them; `msg.activity` keeps the
    // originals for Peer classification below.
    const teamsBound = msg.activity && typeof msg.activity === 'object'
      ? stripBotMentionsForTeams(msg.activity as Record<string, unknown>)
      : { activity: msg.activity as Record<string, unknown>, strippedBotIds: [] };
    if (teamsBound.strippedBotIds.length) {
      log.info('[outbound] bot mentions rendered as text for Teams', {
        req: requestId,
        bot: bot.botAppId,
        strippedBotCount: teamsBound.strippedBotIds.length,
      });
    }
    const teamsActivity = attachAiGeneratedLabel(teamsBound.activity);
    await adapter.continueConversation(bot.botAppId, safeRef, async (ctx) => {
      const sendRes = await ctx.sendActivity(teamsActivity as unknown as Activity);
      messageId = (sendRes as { id?: string } | undefined)?.id;
    });
    if (!messageId) {
      if (isEphemeral) {
        // Typing delivered fine; no id is expected. Report success so the
        // laptop's best-effort sendTyping doesn't see a spurious error.
        const socketConnected = emitResult(socket, { type: 'sendResult', requestId });
        const typingParts = splitConversation(msg.conversationId);
        log.info('[outbound] typing ok', { req: requestId, dur: Date.now() - t0, bot: bot.botAppId, conv: typingParts.conv, socketConnected });
        return;
      }

      const socketConnected = emitResult(socket, {
        type: 'sendResult',
        requestId,
        error: {
          code: 'SEND_FAILED',
          message: 'continueConversation returned ok but no messageId — SDK likely swallowed an error',
        },
      });
      const silentParts = splitConversation(msg.conversationId);
      const silentDur = Date.now() - t0;
      log.warn('[outbound] silent_fail', { req: requestId, dur: silentDur, refSource, bot: bot.botAppId, conv: silentParts.conv, socketConnected });
      trackUsage('relay_usage', { dir: 'out', kind: 'silent_fail', bot: bot.botAppId, conv: silentParts.conv, channel: silentParts.channel, thread: silentParts.thread }, { durMs: silentDur });
      return;
    }
    rememberSentThreadRef(bot.botAppId, layer.authConfig?.tenantId ?? '', ref,
      msg.conversationId, messageId, teamsBound.activity);
    const socketConnected = emitResult(socket, { type: 'sendResult', requestId, messageId });
    // ponytail: no durable Relay outbox yet; failed forwarding is logged and reported to the sender, not replayed.
    // Teams success must never become SEND_FAILED merely because Peer is unavailable.
    const peerResult = await forwardCommittedPeerMentions(socket, peerService, callerBotAppId, msg, messageId);
    const okParts = splitConversation(msg.conversationId);
    const okDur = Date.now() - t0;
    log.info('[outbound] ok', {
      req: requestId,
      msg: truncMsgId(messageId),
      dur: okDur,
      bot: bot.botAppId,
      conv: okParts.conv,
      socketConnected,
      peerTargetCount: peerResult.acceptedPeerTargetIds?.length ?? 0,
      peerFailedTargetCount: peerResult.failedPeerTargets?.length ?? 0,
      backendState: peerBackendState(peerResult),
      displayState: 'posted',
      aiLabel: Array.isArray(teamsActivity.entities) && teamsActivity.entities.some(
        (e) => !!e && typeof e === 'object' && (e as { type?: unknown }).type === 'https://schema.org/Message',
      ),
      ...(okParts.thread ? { channelId: okParts.channel, thread: okParts.thread } : {}),
    });
    trackUsage('relay_usage', { dir: 'out', kind: 'send', bot: bot.botAppId, conv: okParts.conv, channel: okParts.channel, thread: okParts.thread, msg: truncMsgId(messageId) }, { durMs: okDur });
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    const socketConnected = emitResult(socket, {
      type: 'sendResult',
      requestId,
      error: { code: 'SEND_FAILED', message },
    });
    const failParts = splitConversation(msg.conversationId);
    const failDur = Date.now() - t0;
    log.warn('[outbound] SEND_FAILED', {
      req: requestId,
      dur: failDur,
      refSource,
      bot: bot.botAppId,
      conv: failParts.conv,
      socketConnected,
      err: message,
      backendState: 'not-submitted',
      displayState: 'failed',
      ...(err instanceof Error && err.stack ? { errorStack: err.stack.slice(0, 8_192) } : {}),
    });
    trackUsage('relay_usage', { dir: 'out', kind: 'send_failed', bot: bot.botAppId, conv: failParts.conv, channel: failParts.channel, thread: failParts.thread }, { durMs: failDur });
  } finally {
    state.outboundInFlight = Math.max(0, state.outboundInFlight - 1);
  }
}

export async function handleUpdate(
  socket: Socket,
  layer: TeamsLayer,
  repo: BotsRepo,
  callerBotAppId: string,
  msg: UpdateActivityPayload,
): Promise<void> {
  const { requestId } = msg ?? {};
  if (!requestId || typeof requestId !== 'string') {
    log.warn('[outbound] dropping updateActivity without requestId');
    return;
  }
  const validationError = validateUpdate(msg);
  if (validationError) {
    emitResult(socket, { type: 'sendResult', requestId, error: validationError });
    return;
  }

  const bot = repo.getByBotAppId(callerBotAppId);
  if (!bot) {
    emitResult(socket, {
      type: 'sendResult',
      requestId,
      error: { code: 'BAD_REQUEST', message: 'no bot registered' },
    });
    return;
  }
  const adapter = layer.adapters.get(bot.botAppId);
  if (!adapter) {
    emitResult(socket, {
      type: 'sendResult',
      requestId,
      error: { code: 'SEND_FAILED', message: 'no adapter for bot' },
    });
    return;
  }

  if (msg.chatThread !== undefined) {
    await handleChatThreadOutbound(socket, layer, bot.botAppId, msg, 'update');
    return;
  }
  const ref = resolveRefForUpdate(msg, bot.botAppId);
  if (!ref) {
    emitResult(socket, {
      type: 'sendResult',
      requestId,
      error: {
        code: 'MISSING_SERVICE_URL',
        message: `no cached ConversationReference for ${msg.conversationId} and no serviceUrl in request`,
      },
    });
    return;
  }
  const safeRef = applyClientOverrides(ref, {
    conversationName: msg.conversationName,
    recipient: undefined,
  });

  state.outboundInFlight++;
  const t0 = Date.now();
  try {
    let editedId: string | undefined;
    await adapter.continueConversation(bot.botAppId, safeRef, async (ctx) => {
      // An edit re-submits the body, so it needs the same bot-mention handling as a
      // send — otherwise editing a message would reintroduce the mis-binding (#484).
      const { activity: edited } = stripBotMentionsForTeams(msg.activity as Record<string, unknown>);
      const patched = attachAiGeneratedLabel({ ...edited, id: msg.messageId, type: 'message' });
      const res = await ctx.updateActivity(patched as unknown as Activity);
      editedId = (res as { id?: string } | undefined)?.id ?? msg.messageId;
    });
    if (!editedId) {
      emitResult(socket, {
        type: 'sendResult',
        requestId,
        error: { code: 'SEND_FAILED', message: 'updateActivity returned ok but no messageId' },
      });
      return;
    }
    const socketConnected = emitResult(socket, { type: 'sendResult', requestId, messageId: editedId });
    const updParts = splitConversation(msg.conversationId);
    const updDur = Date.now() - t0;
    log.info('[outbound] update_ok', {
      req: requestId,
      msg: truncMsgId(editedId),
      dur: updDur,
      bot: bot.botAppId,
      conv: updParts.conv,
      socketConnected,
      ...(updParts.thread ? { channelId: updParts.channel, thread: updParts.thread } : {}),
    });
    trackUsage('relay_usage', { dir: 'out', kind: 'update', bot: bot.botAppId, conv: updParts.conv, channel: updParts.channel, thread: updParts.thread, msg: truncMsgId(editedId) }, { durMs: updDur });
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    const socketConnected = emitResult(socket, {
      type: 'sendResult',
      requestId,
      error: { code: 'SEND_FAILED', message },
    });
    const updFailParts = splitConversation(msg.conversationId);
    const updFailDur = Date.now() - t0;
    log.warn('[outbound] update SEND_FAILED', { req: requestId, dur: updFailDur, bot: bot.botAppId, conv: updFailParts.conv, socketConnected, err: message });
    trackUsage('relay_usage', { dir: 'out', kind: 'update_failed', bot: bot.botAppId, conv: updFailParts.conv, channel: updFailParts.channel, thread: updFailParts.thread }, { durMs: updFailDur });
  } finally {
    state.outboundInFlight = Math.max(0, state.outboundInFlight - 1);
  }
}

// Laptop -> Teams: delete a previously posted activity (the bot's own
// message). Uses TurnContext.deleteActivity(messageId), which signs a
// `DELETE {serviceUrl}/v3/conversations/{convId}/activities/{messageId}`
// connector call with the bot's AAD creds. Teams enforces that the bot may
// only delete its OWN messages and must still be installed in the conv —
// otherwise the connector answers 403 (surfaced here as SEND_FAILED).
export async function handleDelete(
  socket: Socket,
  layer: TeamsLayer,
  repo: BotsRepo,
  callerBotAppId: string,
  msg: DeleteActivityPayload,
): Promise<void> {
  const { requestId } = msg ?? {};
  if (!requestId || typeof requestId !== 'string') {
    log.warn('[outbound] dropping deleteActivity without requestId');
    return;
  }
  const validationError = validateDelete(msg);
  if (validationError) {
    emitResult(socket, { type: 'sendResult', requestId, error: validationError });
    return;
  }

  const bot = repo.getByBotAppId(callerBotAppId);
  if (!bot) {
    emitResult(socket, {
      type: 'sendResult',
      requestId,
      error: { code: 'BAD_REQUEST', message: 'no bot registered' },
    });
    return;
  }
  const adapter = layer.adapters.get(bot.botAppId);
  if (!adapter) {
    emitResult(socket, {
      type: 'sendResult',
      requestId,
      error: { code: 'SEND_FAILED', message: 'no adapter for bot' },
    });
    return;
  }

  if (msg.chatThread !== undefined) {
    await handleChatThreadOutbound(socket, layer, bot.botAppId, msg, 'delete');
    return;
  }
  const ref = resolveRefForDelete(msg, bot.botAppId);
  if (!ref) {
    emitResult(socket, {
      type: 'sendResult',
      requestId,
      error: {
        code: 'MISSING_SERVICE_URL',
        message: `no cached ConversationReference for ${msg.conversationId} and no serviceUrl in request`,
      },
    });
    return;
  }
  // Guarantee a non-empty conversation.name. The SDK's deleteActivity
  // zod-validates the ConversationReference (both conversation.name and
  // relatesTo.conversation.name) and rejects empty strings — which is exactly
  // what the minimal fallback ref carries after a relay restart (no cached
  // ref). applyClientOverrides fills a fallbackName when none is supplied.
  const safeRef = applyClientOverrides(ref, {
    conversationName: msg.conversationName,
    recipient: undefined,
  });

  state.outboundInFlight++;
  const t0 = Date.now();
  try {
    await adapter.continueConversation(bot.botAppId, safeRef, async (ctx) => {
      try {
        await ctx.deleteActivity(msg.messageId);
      } catch (err) {
        const errMsg = err instanceof Error
          ? err.message
          : typeof (err as { message?: unknown })?.message === 'string'
            ? (err as { message: string }).message
            : String(err);
        if (!/Targeted Message/i.test(errMsg)) throw err;
        const connector = ctx.turnState.get(adapter.ConnectorClientKey) as ConnectorClient | undefined;
        if (!connector) throw err;
        const client = connector.axiosInstance.create({ adapter: 'http' });
        const url = `v3/conversations/${encodeURIComponent(msg.conversationId)}/activities/${encodeURIComponent(msg.messageId)}?isTargetedActivity=true`;
        const response = await client.delete(url, { timeout: 10_000, maxRedirects: 0, maxContentLength: 16_384, validateStatus: () => true });
        if (response.status < 200 || response.status >= 300) {
          throw new Error(`Targeted delete failed: HTTP ${response.status}`);
        }
      }
    });
    const socketConnected = emitResult(socket, { type: 'sendResult', requestId, messageId: msg.messageId });
    const delParts = splitConversation(msg.conversationId);
    const delDur = Date.now() - t0;
    log.info('[outbound] delete_ok', {
      req: requestId,
      msg: truncMsgId(msg.messageId),
      bot: bot.botAppId,
      conv: delParts.conv,
      socketConnected,
      ...(delParts.thread ? { channelId: delParts.channel, thread: delParts.thread } : {}),
      dur: delDur,
    });
    trackUsage('relay_usage', { dir: 'out', kind: 'delete', bot: bot.botAppId, conv: delParts.conv, channel: delParts.channel, thread: delParts.thread, msg: truncMsgId(msg.messageId) }, { durMs: delDur });
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    const socketConnected = emitResult(socket, {
      type: 'sendResult',
      requestId,
      error: { code: 'SEND_FAILED', message },
    });
    const delFailParts = splitConversation(msg.conversationId);
    const delFailDur = Date.now() - t0;
    log.warn('[outbound] delete SEND_FAILED', { req: requestId, dur: delFailDur, bot: bot.botAppId, conv: delFailParts.conv, socketConnected, err: message });
    trackUsage('relay_usage', { dir: 'out', kind: 'delete_failed', bot: bot.botAppId, conv: delFailParts.conv, channel: delFailParts.channel, thread: delFailParts.thread }, { durMs: delFailDur });
  } finally {
    state.outboundInFlight = Math.max(0, state.outboundInFlight - 1);
  }
}

// Laptop -> Teams: add/remove an emoji reaction on an activity. This is the
// in-process, GENERIC executor for twin-main's reaction-ack feature. twin-main
// owns ALL the policy (whether/when/what to react, mode gating, emoji catalog,
// rate limit); the relay just performs the connector call verbatim, because
// only the relay holds the bot's app-only identity (its UAMI mints the
// api.botframework.com token). It mirrors handleDelete exactly, but issues the
// raw Bot Connector v3 reactions call instead of a delete:
//
//   add    -> PUT    {serviceUrl}/v3/conversations/{convId}/activities/{activityId}/reactions/{type}
//   remove -> DELETE {same}
//
// We reuse the authed ConnectorClient the SDK attaches to the turn
// (ctx.turnState.get(adapter.ConnectorClientKey)); its axiosInstance.baseURL is
// the conversation's serviceUrl, so the relative v3/... path is all we need
// (same URL shape as the SDK's own sendToConversation/updateActivity). Verified
// app-only capable (HTTP 200) against the prod Bot Connector.
export async function handleReaction(
  socket: Socket,
  layer: TeamsLayer,
  repo: BotsRepo,
  callerBotAppId: string,
  msg: ReactActivityPayload,
): Promise<void> {
  const { requestId } = msg ?? {};
  if (!requestId || typeof requestId !== 'string') {
    log.warn('[outbound] dropping reactActivity without requestId');
    return;
  }
  const validationError = validateReaction(msg);
  if (validationError) {
    emitResult(socket, { type: 'sendResult', requestId, error: validationError });
    return;
  }

  const bot = repo.getByBotAppId(callerBotAppId);
  if (!bot) {
    emitResult(socket, {
      type: 'sendResult',
      requestId,
      error: { code: 'BAD_REQUEST', message: 'no bot registered' },
    });
    return;
  }
  const adapter = layer.adapters.get(bot.botAppId);
  if (!adapter) {
    emitResult(socket, {
      type: 'sendResult',
      requestId,
      error: { code: 'SEND_FAILED', message: 'no adapter for bot' },
    });
    return;
  }

  const ref = resolveRefForReaction(msg, bot.botAppId);
  if (!ref) {
    emitResult(socket, {
      type: 'sendResult',
      requestId,
      error: {
        code: 'MISSING_SERVICE_URL',
        message: `no cached ConversationReference for ${msg.conversationId} and no serviceUrl in request`,
      },
    });
    return;
  }
  const safeRef = applyClientOverrides(ref, {
    conversationName: msg.conversationName,
    recipient: undefined,
  });

  const op = msg.op === 'remove' ? 'remove' : 'add';
  // Raw convId (Teams conv ids contain sub-delims that are valid in a path
  // segment — same shape the SDK's own connector calls use); encode the
  // activity id + reaction type.
  const url = `v3/conversations/${msg.conversationId}/activities/${encodeURIComponent(msg.activityId)}/reactions/${encodeURIComponent(msg.reactionType)}`;

  state.outboundInFlight++;
  const t0 = Date.now();
  try {
    await adapter.continueConversation(bot.botAppId, safeRef, async (ctx) => {
      const connector = ctx.turnState.get(adapter.ConnectorClientKey) as ConnectorClient;
      if (op === 'remove') {
        await connector.axiosInstance.delete(url);
      } else {
        await connector.axiosInstance.put(url);
      }
    });
    const socketConnected = emitResult(socket, { type: 'sendResult', requestId, messageId: msg.activityId });
    const parts = splitConversation(msg.conversationId);
    const dur = Date.now() - t0;
    log.info('[outbound] reaction_ok', {
      req: requestId,
      op,
      type: msg.reactionType,
      msg: truncMsgId(msg.activityId),
      dur,
      bot: bot.botAppId,
      conv: parts.conv,
      socketConnected,
      ...(parts.thread ? { channelId: parts.channel, thread: parts.thread } : {}),
    });
    trackUsage('relay_usage', { dir: 'out', kind: op === 'remove' ? 'reaction_remove' : 'reaction_add', bot: bot.botAppId, conv: parts.conv, channel: parts.channel, thread: parts.thread, msg: truncMsgId(msg.activityId) }, { durMs: dur });
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    const socketConnected = emitResult(socket, {
      type: 'sendResult',
      requestId,
      error: { code: 'SEND_FAILED', message },
    });
    const parts = splitConversation(msg.conversationId);
    const dur = Date.now() - t0;
    log.warn('[outbound] reaction SEND_FAILED', { req: requestId, op, dur, bot: bot.botAppId, conv: parts.conv, socketConnected, err: message });
    trackUsage('relay_usage', { dir: 'out', kind: 'reaction_failed', bot: bot.botAppId, conv: parts.conv, channel: parts.channel, thread: parts.thread }, { durMs: dur });
  } finally {
    state.outboundInFlight = Math.max(0, state.outboundInFlight - 1);
  }
}

function validate(msg: SendActivityPayload): SendResultPayload['error'] | null {
  if (!msg.conversationId || typeof msg.conversationId !== 'string') {
    return { code: 'BAD_REQUEST', message: 'missing conversationId' };
  }
  if (!msg.activity || typeof msg.activity !== 'object') {
    return { code: 'BAD_REQUEST', message: 'missing activity' };
  }
  return null;
}

function validateReaction(msg: ReactActivityPayload): SendResultPayload['error'] | null {
  if (!msg.conversationId || typeof msg.conversationId !== 'string') {
    return { code: 'BAD_REQUEST', message: 'missing conversationId' };
  }
  if (!msg.activityId || typeof msg.activityId !== 'string') {
    return { code: 'BAD_REQUEST', message: 'missing activityId' };
  }
  if (!msg.reactionType || typeof msg.reactionType !== 'string') {
    return { code: 'BAD_REQUEST', message: 'missing reactionType' };
  }
  return null;
}

function validateUpdate(msg: UpdateActivityPayload): SendResultPayload['error'] | null {
  if (!msg.conversationId || typeof msg.conversationId !== 'string') {
    return { code: 'BAD_REQUEST', message: 'missing conversationId' };
  }
  if (!msg.messageId || typeof msg.messageId !== 'string') {
    return { code: 'BAD_REQUEST', message: 'missing messageId' };
  }
  if (!msg.activity || typeof msg.activity !== 'object') {
    return { code: 'BAD_REQUEST', message: 'missing activity' };
  }
  return null;
}

function validateDelete(msg: DeleteActivityPayload): SendResultPayload['error'] | null {
  if (!msg.conversationId || typeof msg.conversationId !== 'string') {
    return { code: 'BAD_REQUEST', message: 'missing conversationId' };
  }
  if (!msg.messageId || typeof msg.messageId !== 'string') {
    return { code: 'BAD_REQUEST', message: 'missing messageId' };
  }
  return null;
}

function resolveRef(msg: SendActivityPayload, botAppId: string): ConversationReference | null {
  const cached = getConversationRef(botAppId, msg.conversationId);
  if (cached) return cached;
  if (msg.conversationId.includes('@thread.tacv2') && msg.tenantId) {
    try {
      return exactPeerRef(botAppId, msg.conversationId, msg.tenantId);
    } catch (error) {
      if (!(error instanceof PeerQualificationError)) throw error;
      log.info('[outbound] no owned channel reference', {
        botAppId, conversationId: msg.conversationId, reason: error.message,
      });
    }
  }
  if (!msg.serviceUrl) return null;
  return {
    activityId: undefined,
    user: undefined,
    agent: { id: botAppId, name: 'Twin', role: 'bot' },
    conversation: { id: msg.conversationId, isGroup: false, conversationType: 'personal', name: '', tenantId: msg.tenantId },
    channelId: 'msteams',
    locale: undefined,
    serviceUrl: msg.serviceUrl,
  } as unknown as ConversationReference;
}

function resolveRefForUpdate(msg: UpdateActivityPayload, botAppId: string): ConversationReference | null {
  const cached = getConversationRef(botAppId, msg.conversationId);
  if (cached) return cached;
  if (!msg.serviceUrl) return null;
  return {
    activityId: undefined,
    user: undefined,
    agent: { id: botAppId, name: 'Twin', role: 'bot' },
    conversation: { id: msg.conversationId, isGroup: false, conversationType: 'personal', name: '', tenantId: msg.tenantId },
    channelId: 'msteams',
    locale: undefined,
    serviceUrl: msg.serviceUrl,
  } as unknown as ConversationReference;
}

function resolveRefForDelete(msg: DeleteActivityPayload, botAppId: string): ConversationReference | null {
  const cached = getConversationRef(botAppId, msg.conversationId);
  if (cached) return cached;
  if (!msg.serviceUrl) return null;
  return {
    activityId: undefined,
    user: undefined,
    agent: { id: botAppId, name: 'Twin', role: 'bot' },
    conversation: { id: msg.conversationId, isGroup: false, conversationType: 'personal', name: '', tenantId: msg.tenantId },
    channelId: 'msteams',
    locale: undefined,
    serviceUrl: msg.serviceUrl,
  } as unknown as ConversationReference;
}

function resolveRefForReaction(msg: ReactActivityPayload, botAppId: string): ConversationReference | null {
  const cached = getConversationRef(botAppId, msg.conversationId);
  if (cached) return cached;
  if (!msg.serviceUrl) return null;
  return {
    activityId: undefined,
    user: undefined,
    agent: { id: botAppId, name: 'Twin', role: 'bot' },
    conversation: { id: msg.conversationId, isGroup: false, conversationType: 'personal', name: '', tenantId: msg.tenantId },
    channelId: 'msteams',
    locale: undefined,
    serviceUrl: msg.serviceUrl,
  } as unknown as ConversationReference;
}

function emitResult(socket: Socket, payload: SendResultPayload): boolean {
  const socketConnected = Boolean(socket.connected);
  socket.emit('sendResult', payload);
  return socketConnected;
}

function emitPeerDeliveryAccepted(socket: Socket, payload: PeerDeliveryAcceptedPayload): void {
  try {
    socket.emit('peerDeliveryAccepted', payload);
  } catch (error) {
    log.warn('[outbound-peer] failed to notify sender of peer delivery acceptance', {
      requestId: payload.requestId,
      clientMessageId: payload.clientMessageId,
      messageId: payload.messageId,
      err: error instanceof Error ? error.message : String(error),
    });
  }
}

function emitPeerDeliveryFailed(socket: Socket, payload: PeerDeliveryFailedPayload): void {
  try {
    socket.emit('peerDeliveryFailed', payload);
  } catch (error) {
    log.warn('[outbound-peer] failed to notify sender of peer delivery failure', {
      requestId: payload.requestId,
      clientMessageId: payload.clientMessageId,
      messageId: payload.messageId,
      err: error instanceof Error ? error.message : String(error),
    });
  }
}
