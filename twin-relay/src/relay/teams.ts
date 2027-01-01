// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Multi-bot Bot Framework adapter + /api/messages handler.
//
// Key difference from twin-relay/teams.ts:
//   - One CloudAdapter per registered bot. The SDK's `connections` map is
//     used to validate inbound JWTs (audience must match one registered
//     botId), and we pick the bot-specific adapter for outbound.
//   - The set of registered bots is loaded from the registry at startup and
//     can be updated at runtime via rebuildTeamsLayer() after a register/
//     deprovision in the portal.

import { createHash, randomUUID } from 'node:crypto';
import {
  authorizeJWT,
  CloudAdapter,
  type AuthConfiguration,
  type Request as AgentRequest,
  type TurnContext,
} from '@microsoft/agents-hosting';
import { Activity } from '@microsoft/agents-activity';
import type { Express, Response, NextFunction, Request as ExpressRequest } from 'express';
import { rateLimit } from 'express-rate-limit';

import { ensureRefName } from './refs.js';
import { captureMemberContext } from './members.js';
import { isPeerMembershipActivity } from '../peer/teams-scope.js';
import { enrichInboundActivity, type AttachmentToken, type EnrichResult } from './enrich.js';
import { configureIdentityProvider, type IdentityResolver } from './identity-provider.js';
import { installConnectorFallback } from './connector-fallback.js';
import { state, persistRef, getBotBuffer, getBotState, BUFFER_TTL_MS } from './state.js';
import { invalidateOfflineNoticeOnLoss, notifyOfflineIfMessage } from './offline-notice.js';
import { handleTeamsCommand } from './commands.js';
import { channelThread } from './targeted.js';
import { bufferActivity, deliverActivity } from './activity-delivery.js';
import type { BufferedActivity } from './types.js';
import { effectiveBotEnabled, type BotRecord, type BotsRepo } from '../registry/bots-repo.js';
import { log } from '../shared/log.js';
import { splitConversation, truncMsgId } from '../shared/ids.js';
import { trackUsage } from '../shared/telemetry.js';
import { messageStats } from '../shared/message-stats.js';
import type { ConnectorClient } from '@microsoft/agents-hosting';

export interface TeamsLayer {
  /** Map<botAppId, CloudAdapter> */
  adapters: Map<string, CloudAdapter>;
  /** Combined AuthConfiguration used by authorizeJWT — uses the SDK connections map. */
  authConfig: AuthConfiguration;
}

export function disabledBotReply(bot: BotRecord): string | null {
  if (bot.status !== 'active' && bot.status !== 'disabled') return null;
  if (effectiveBotEnabled(bot)) return null;
  return `This bot is disabled by ${bot.adminEnabled === false ? 'admin' : 'owner'}.`;
}

/**
 * Build a TeamsLayer from the bot registry.
 *
 * SDK contract: authorizeJWT(authConfig) looks at authConfig.connections —
 * for each inbound activity it decodes the JWT, finds the entry whose
 * clientId matches `aud`, then verifies. With zero connections it rejects.
 * With one connection it works as the single-bot setup did. With N it
 * accepts any of N audiences.
 */
export function buildTeamsLayer(bots: BotRecord[], tenantId: string, resolveIdentity?: IdentityResolver, readConnectorFallbackEnabled?: () => Promise<boolean>): TeamsLayer {
  const connections = new Map<string, AuthConfiguration>();
  const adapters = new Map<string, CloudAdapter>();

  for (const bot of bots) {
    const cfg: AuthConfiguration = {
      tenantId,
      clientId: bot.botAppId,
      issuers: [
        `https://login.microsoftonline.com/${tenantId}/v2.0`,
        'https://api.botframework.com',
      ],
      // UserAssignedMSI: token is acquired via MSI; the Web App must have the
      // bot's UAMI assigned (we do this in provision time, see provision-shared
      // and the portal's bot-register flow).
      clientSecret: undefined,
    } as unknown as AuthConfiguration;

    connections.set(bot.botAppId, cfg);

    const adapter = new CloudAdapter(cfg);
    configureIdentityProvider(adapter, cfg, resolveIdentity);
    adapter.use(async (context, next) => {
      const activity = context.activity;
      if (readConnectorFallbackEnabled) {
        const connector = context.turnState.get<ConnectorClient>(adapter.ConnectorClientKey);
        if (connector) installConnectorFallback(connector.axiosInstance, {
          botAppId: bot.botAppId, tenantId, conversationId: activity.conversation?.id,
        }, readConnectorFallbackEnabled);
      }
      if (activity.type === 'message') {
        messageStats.record(bot.botAppId, 'teams', 'received');
        log.info('[inbound] message received', {
          botAppId: bot.botAppId,
          activityId: activity.id,
          conversationId: activity.conversation?.id,
        });
      }
      context.onSendActivities(async (_context, activities, send) => {
        const responses = await send();
        activities.forEach((outgoing, index) => {
          const id = responses[index]?.id;
          if (outgoing.type === 'message' && id) {
            messageStats.record(bot.botAppId, 'teams', 'sent');
          }
        });
        return responses;
      });
      await next();
    });
    adapter.onTurnError = async (ctx, error: Error) => {
      const convId = ctx?.activity?.conversation?.id ?? 'unknown';
      log.error('[adapter] onTurnError', {
        bot: bot.botAppId.slice(0, 8),
        conv: convId.slice(0, 14),
        err: error.message,
        stack: error.stack,
      });
    };
    adapters.set(bot.botAppId, adapter);
  }

  // The SDK reads `clientId` off the top-level AuthConfiguration too (for
  // outbound default). Set it to the first registered bot if any. The
  // jwt-middleware uses connections-map for verification regardless.
  const first = bots[0];
  const authConfig: AuthConfiguration = {
    tenantId,
    clientId: first?.botAppId,
    connections,
  } as unknown as AuthConfiguration;

  return { adapters, authConfig };
}

/**
 * Mount /api/messages. Looks up the adapter by JWT audience (== botAppId)
 * and dispatches to it. If no matching bot is registered, returns 401.
 */
export function mountMessagesRoute(
  app: Express,
  getLayer: () => TeamsLayer,
  repo: BotsRepo,
  offlineNotice = true,
  getOfflineAutoReply?: () => Promise<string>,
  onAuthenticatedInbound?: (bot: BotRecord, conversationId: string) => Promise<void>,
): void {
  // Per-bot inbound cap so one misbehaving or flooded bot cannot starve others.
  const teamsInboundRateLimit = rateLimit({
    windowMs: 60_000,
    limit: 600,
    standardHeaders: true,
    legacyHeaders: false,
    validate: false,
    keyGenerator: (req) => pickAudienceFromAuthHeader(req.headers.authorization) ?? req.ip ?? 'unknown',
  });

  // The SDK's authorizeJWT uses the current snapshot of the connections map.
  // It's captured by reference — when we rebuild the layer (new bot added),
  // we resolve the current layer per-request on /api/messages.
  app.use('/api/messages', teamsInboundRateLimit, (req, res, next) => {
    const layer = getLayer();
    // authorizeJWT returns express middleware; call it inline.
    return authorizeJWT(layer.authConfig)(req as AgentRequest, res, next as NextFunction);
  });

  app.post('/api/messages', async (req: ExpressRequest, res: Response) => {
    const layer = getLayer();
    const aud = pickAudienceFromAuthHeader(req.headers.authorization);
    if (!aud) {
      res.status(401).json({ error: 'no audience in token' });
      return;
    }
    const adapter = layer.adapters.get(aud);
    if (!adapter) {
      log.warn('[inbound] unknown bot in aud', { aud: aud.slice(0, 8) });
      res.status(401).json({ error: 'bot not registered' });
      return;
    }

    log.info('[inbound] adapter process start', {
      botAppId: aud, activityId: req.body?.id, activityType: req.body?.type,
      ...(req.body?.type === 'invoke' && typeof req.body?.name === 'string' ? { activityName: req.body.name } : {}),
      conversationId: req.body?.conversation?.id,
    });
    await adapter.process(req as AgentRequest, res, async (ctx) => {
      await handleInboundTurn(ctx, aud, layer, repo, {
        getLayer, offlineNotice, getOfflineAutoReply, onAuthenticatedInbound,
        isTargeted: req.body?.recipient?.isTargeted,
        rawEnvelope: req.body,
      });
    });
  });
}

/** Shared post-authentication processing; integration hosts supply their own external Adapter. */
export async function handleInboundTurn(
  ctx: TurnContext,
  aud: string,
  layer: TeamsLayer,
  repo: BotsRepo,
  options: {
    getLayer: () => TeamsLayer;
    offlineNotice?: boolean;
    reconnectGraceMs?: number;
    isTargeted?: boolean;
    rawEnvelope?: unknown;
    getOfflineAutoReply?: () => Promise<string>;
    onAuthenticatedInbound?: (bot: BotRecord, conversationId: string) => Promise<void>;
  },
): Promise<void> {
  const { getLayer, offlineNotice = true, reconnectGraceMs, getOfflineAutoReply, onAuthenticatedInbound } = options;
  const adapter = layer.adapters.get(aud);
  if (!adapter) throw new Error('Inbound Adapter is not registered.');
  const activity = ctx.activity;
  try {
    await repo.reload('delay');
  } catch (err) {
    log.warn('[inbound] bot availability read failed', {
      botAppId: aud,
      reason: 'registry_unavailable',
      effectiveEnabled: null,
    });
    throw err;
  }
  const bot = repo.getByBotAppId(aud);
  if (!bot || (bot.status !== 'active' && bot.status !== 'disabled')) {
    log.info('[inbound] bot lifecycle unavailable', {
      botAppId: aud,
      status: bot?.status ?? 'missing',
    });
    return;
  }
  if (await handleMessageCheckView(ctx, bot, layer.authConfig.tenantId ?? '')) return;
  if (activity.type === 'invoke') {
    log.info('[inbound] unsupported invoke rejected', {
      botAppId: aud, activityId: activity.id, activityName: activity.name,
      conversationId: activity.conversation?.id,
    });
    await ctx.sendActivity(Activity.fromObject({ type: 'invokeResponse', value: { status: 400 } }));
    return;
  }
  const value = activity.value as { action?: unknown } | undefined;
  if (value?.action === 'channelMemoryApproval' && activity.conversation?.conversationType !== 'personal') {
    // Consume even stale/invalid/offline clicks before generic command, disabled and offline replies.
    const current = getBotState(aud), tenant = layer.authConfig.tenantId?.toLowerCase();
    const dataTenant = (activity.channelData as { tenant?: { id?: string } } | undefined)?.tenant?.id;
    const checks = {
      message: activity.type === 'message', activityId: !!activity.id, enabled: effectiveBotEnabled(bot),
      connected: !!current.socket?.connected, connectedOwner: current.ownerOid?.toLowerCase() === bot.ownerOid.toLowerCase(),
      teams: activity.channelId === 'msteams', channel: activity.conversation?.conversationType === 'channel',
      thread: channelThread.test(activity.conversation?.id ?? ''),
      tenant: !!tenant && activity.conversation?.tenantId?.toLowerCase() === tenant,
      channelTenant: !dataTenant || dataTenant.toLowerCase() === tenant,
      recipient: activity.recipient?.id?.toLowerCase() === `28:${aud.toLowerCase()}`,
      owner: activity.from?.aadObjectId?.toLowerCase() === bot.ownerOid.toLowerCase(),
      sender: /^(?:29:|8:orgid:)/i.test(activity.from?.id ?? ''),
      size: Buffer.byteLength(JSON.stringify(value)) <= 80_000,
    };
    const failedChecks = Object.entries(checks).filter(([, passed]) => !passed).map(([name]) => name);
    log.info('[memory-card] action evaluated', {
      botAppId: aud, activityId: activity.id, conversationId: activity.conversation?.id,
      activityType: activity.type, hasReplyToId: !!activity.replyToId,
      outcome: failedChecks.length ? 'rejected' : 'forwarded', failedChecks,
    });
    if (!failedChecks.length) {
      current.socket!.emit('ownerTargetedCardAction', {
        id: activity.id, receivedAt: new Date().toISOString(),
        activity: { id: activity.id, type: activity.type, channelId: activity.channelId, serviceUrl: activity.serviceUrl,
          conversation: activity.conversation, recipient: activity.recipient, from: activity.from, replyToId: activity.replyToId, value },
      });
    }
    return;
  }
  if (value?.action === 'mainAgentStop' || value?.action === 'nativePermissionDecision' || value?.action === 'nativeElicitationDecision' || value?.action === 'guardrailSetup' || value?.action === 'ownerPersonalSetup' || value?.action === 'commandCard') {
    // Consume even stale/invalid/offline clicks before generic command, disabled and offline replies.
    const actionTag = value.action === 'nativePermissionDecision'
      ? '[native-permission-card]'
      : value.action === 'nativeElicitationDecision'
        ? '[native-elicitation-card]'
        : value.action === 'guardrailSetup'
          ? '[guardrail-setup-card]'
          : value.action === 'ownerPersonalSetup'
            ? '[owner-personal-setup-card]'
            : value.action === 'commandCard'
              ? '[command-card]'
              : '[main-agent-stop]';
    const current = getBotState(aud), tenant = layer.authConfig.tenantId?.toLowerCase();
    const dataTenant = (activity.channelData as { tenant?: { id?: string } } | undefined)?.tenant?.id;
    const convType = activity.conversation?.conversationType;
    const convId = activity.conversation?.id ?? '';
    const convTenant = activity.conversation?.tenantId;
    const validScope = value.action === 'ownerPersonalSetup'
      ? convType === 'personal' && convId.length > 0 && convId.length <= 2048
      : convType === 'channel'
        ? channelThread.test(convId)
        : (convType === 'groupChat' || convType === 'personal') && convId.length > 0 && convId.length <= 2048;
    const maxBytes = value.action === 'guardrailSetup' || value.action === 'nativeElicitationDecision' ? 8_192 : 4_096;
    const checks = {
      message: activity.type === 'message', activityId: !!activity.id, enabled: effectiveBotEnabled(bot),
      connected: !!current.socket?.connected, connectedOwner: current.ownerOid?.toLowerCase() === bot.ownerOid.toLowerCase(),
      teams: activity.channelId === 'msteams', scope: validScope,
      replyToId: typeof activity.replyToId === 'string' && activity.replyToId.trim().length > 0,
      tenant: !!tenant && (convTenant ? convTenant.toLowerCase() === tenant : dataTenant?.toLowerCase() === tenant),
      channelTenant: !dataTenant || dataTenant.toLowerCase() === tenant,
      recipient: activity.recipient?.id?.toLowerCase() === `28:${aud.toLowerCase()}`,
      owner: activity.from?.aadObjectId?.toLowerCase() === bot.ownerOid.toLowerCase(),
      sender: /^(?:29:|8:orgid:)/i.test(activity.from?.id ?? ''),
      size: Buffer.byteLength(JSON.stringify(value)) <= maxBytes,
    };
    const failedChecks = Object.entries(checks).filter(([, passed]) => !passed).map(([name]) => name);
    log.info(`${actionTag} action evaluated`, {
      botAppId: aud, activityId: activity.id, conversationId: activity.conversation?.id,
      conversationType: convType, hasReplyToId: !!activity.replyToId,
      outcome: failedChecks.length ? 'rejected' : 'forwarded', failedChecks,
    });
    if (!failedChecks.length) {
      if (value.action === 'commandCard') {
        await rememberCommandCardRef(activity, aud, repo, layer.authConfig.tenantId ?? '');
      }
      current.socket!.emit('ownerTargetedCardAction', {
        id: activity.id, receivedAt: new Date().toISOString(),
        activity: { id: activity.id, type: activity.type, channelId: activity.channelId, serviceUrl: activity.serviceUrl,
          conversation: activity.conversation, channelData: activity.channelData,
          recipient: activity.recipient, from: activity.from, replyToId: activity.replyToId, value },
      });
    }
    return;
  }
  const enrich = async (): Promise<EnrichResult> => {
    const connector = ctx.turnState.get(adapter.ConnectorClientKey) as ConnectorClient | undefined;
    const cfg = (layer.authConfig as unknown as {
      connections?: Map<string, AuthConfiguration>;
    }).connections?.get(aud);
    log.info('[inbound] enrich precheck', {
      bot: aud.slice(0, 8),
      hasConnector: Boolean(connector),
      hasCfg: Boolean(cfg),
    });
    return cfg ? enrichInboundActivity(activity, connector, cfg, adapter.connectionManager.getDefaultConnection()) : {};
  };
  if (await handleTeamsCommand(activity, options.isTargeted, {
    bot, tenantId: layer.authConfig.tenantId ?? '',
    connector: ctx.turnState.get(adapter.ConnectorClientKey) as ConnectorClient | undefined,
    sendPersonal: (text, markdown, suggestedActions) => ctx.sendActivity(Activity.fromObject({
      type: 'message', text, textFormat: markdown ? 'markdown' : 'plain',
      ...(suggestedActions ? { suggestedActions } : {}),
    })),
    sendPersonalCard: (card) => ctx.sendActivity(Activity.fromObject({
      type: 'message',
      attachments: [{ contentType: 'application/vnd.microsoft.card.adaptive', content: card }],
    })),
    onOwnerCommand: () => rememberCommandCardRef(activity, aud, repo, layer.authConfig.tenantId ?? ''),
    currentBot: async () => { await repo.reload('delay'); return repo.getByBotAppId(aud); },
    enrich,
  })) return;
  const disabledReply = activity.type === 'message' && bot ? disabledBotReply(bot) : null;
  if (bot && disabledReply) {
    const disabledBy = bot.adminEnabled === false ? 'admin' : 'owner';
    await ctx.sendActivity({
      type: 'message',
      text: disabledReply,
    } as unknown as Activity);
    log.info('[inbound] disabled bot reply', {
      botAppId: aud,
      actorType: disabledBy,
      reason: 'bot_disabled',
      effectiveEnabled: false,
    });
    return;
  }
  await captureRefAndOwner(activity, aud, repo, layer.authConfig.tenantId ?? '');
  const conversationId = activity.conversation?.id;
  if (conversationId && onAuthenticatedInbound && isPeerMembershipActivity(activity, aud)) {
    void onAuthenticatedInbound(bot, conversationId).catch((error) => {
      log.warn('[peer] authenticated inbound observation failed', {
        botAppId: aud,
        conversationId,
        err: error instanceof Error ? error.message : String(error),
      });
    });
  }
  // Enrich relay-side (mention AAD resolution + image-download token) — the
  // bot identity + ConnectorClient only exist here, not on the laptop. (#54)
  let attachmentToken: AttachmentToken | undefined;
  try {
    attachmentToken = (await enrich()).attachmentToken;
  } catch (err) {
    log.warn('[inbound] enrichment failed', { err: (err as Error).message });
  }
  const delivery = forwardActivityToLaptop(activity, aud, bot.ownerOid, offlineNotice, attachmentToken);
  // If the laptop is offline the activity is now buffered (auto-delivered on
  // reconnect within BUFFER_TTL_MS). Reply immediately so the sender knows —
  // fire-and-forget; notifyOfflineIfMessage self-gates to user messages and
  // dedups per (bot, conversation).
  if (offlineNotice && delivery === 'buffered') {
    void notifyOfflineIfMessage(
      getLayer,
      repo,
      aud,
      activity,
      getOfflineAutoReply,
      reconnectGraceMs !== undefined ? { graceMs: reconnectGraceMs } : undefined,
    );
  }
}

export async function handleMessageCheckView(ctx: Pick<TurnContext, 'activity' | 'sendActivity'>,
  bot: BotRecord, tenantId: string): Promise<boolean> {
  const activity = ctx.activity;
  if (activity.type !== 'invoke' || activity.name !== 'adaptiveCard/action') return false;
  const value: unknown = activity.value;
  if (!value || typeof value !== 'object' || !('action' in value)
    || !value.action || typeof value.action !== 'object' || !('verb' in value.action)
    || value.action.verb !== 'twinMessageCheckView') return false;
  const capability = 'message-check-user-views';
  const current = getBotState(bot.botAppId), socket = current.socket;
  let response: { status: number; body?: Record<string, unknown> } = { status: 503 };
  try {
    if (!effectiveBotEnabled(bot) || !socket?.connected || !current.caps.includes(capability)
      || current.ownerOid?.toLowerCase() !== bot.ownerOid.toLowerCase()) {
      throw new Error('Message check views require a connected, enabled, compatible Twin client.');
    }
    if (activity.channelId !== 'msteams' || !activity.from?.id || !activity.from.aadObjectId
      || activity.conversation?.tenantId?.toLowerCase() !== tenantId.toLowerCase()
      || activity.recipient?.id?.toLowerCase() !== `28:${bot.botAppId.toLowerCase()}`) {
      throw new Error('Invalid authenticated message check view envelope.');
    }
    // Keep the existing transport event for reply-review clients during rolling upgrades.
    const result: unknown = await socket.timeout(4_000).emitWithAck('feedbackView',
      JSON.parse(activity.toJsonString()));
    if (!result || typeof result !== 'object' || !('status' in result)
      || typeof result.status !== 'number' || !Number.isInteger(result.status)
      || result.status < 200 || result.status > 599
      || (result.status === 200 && (!('body' in result) || !result.body || typeof result.body !== 'object'))) {
      throw new Error('Invalid message check view response.');
    }
    if (current.socket !== socket || !socket.connected) throw new Error('Message check view client changed.');
    response = { status: result.status,
      ...('body' in result && result.body && typeof result.body === 'object'
        ? { body: result.body as Record<string, unknown> } : {}) };
    log.info('[message-check-view] response', { botAppId: bot.botAppId, activityId: activity.id,
      conversationId: activity.conversation?.id, actorOid: activity.from.aadObjectId, status: response.status });
  } catch (error) {
    log.warn('[message-check-view] request failed; base card remains read-only', {
      botAppId: bot.botAppId, activityId: activity.id, conversationId: activity.conversation?.id,
      error: error instanceof Error ? error.stack : String(error),
    });
  }
  await ctx.sendActivity(Activity.fromObject({ type: 'invokeResponse', value: response }));
  return true;
}

function pickAudienceFromAuthHeader(header: string | undefined): string | null {
  if (!header) return null;
  const [scheme, raw] = header.split(' ');
  if (scheme !== 'Bearer' || !raw) return null;
  // Decode JWT payload without verifying (signature is verified by SDK middleware
  // before we reach the handler).
  const parts = raw.split('.');
  if (parts.length < 2) return null;
  try {
    const json = Buffer.from(parts[1], 'base64url').toString('utf8');
    const payload = JSON.parse(json) as { aud?: string };
    return typeof payload.aud === 'string' ? payload.aud : null;
  } catch {
    return null;
  }
}

async function rememberCommandCardRef(activity: Activity, botAppId: string, repo: BotsRepo, tenantId: string): Promise<void> {
  await captureRefAndOwner(activity, botAppId, repo, tenantId);
}

async function captureRefAndOwner(activity: Activity, botAppId: string, repo: BotsRepo, tenantId: string): Promise<void> {
  const conversationId = activity.conversation?.id;
  if (!conversationId) return;

  const ref = captureMemberContext(activity, botAppId, tenantId, ensureRefName(activity.getConversationReference()));
  try {
    await persistRef(botAppId, conversationId, ref);
  } catch (err) {
    log.warn('[refs] upsert failed', {
      conv: splitConversation(conversationId).conv,
      err: (err as Error).message,
    });
  }

  // (Previously stamped state.convBot[conversationId] = botAppId here so that
  // outbound could short-circuit. The map is gone — see outbound.ts header.
  // Teams itself gates outbound by checking that the calling bot is installed
  // in the conv. We only need the activity ref + the per-activity recipient
  // (used by forwardActivityToLaptop) here.)
  const bot = repo.getByBotAppId(botAppId);
  if (!bot) {
    log.warn('[inbound] activity for unregistered bot — should have been rejected upstream', {
      bot: botAppId.slice(0, 8),
    });
    return;
  }

  const cachedParts = splitConversation(conversationId);
  log.info('[inbound] cached', {
    bot: botAppId,
    ownerOid: bot.ownerOid.slice(0, 8),
    conv: cachedParts.conv,
    ...(cachedParts.thread ? { channelId: cachedParts.channel, thread: cachedParts.thread } : {}),
    refs: state.conversationRefs.size,
  });
}

function forwardActivityToLaptop(
  activity: Activity,
  botAppId: string,
  ownerOid: string,
  offlineNotice: boolean,
  attachmentToken?: AttachmentToken,
): 'ws' | 'buffered' | 'skipped' {
  const conversationId = activity.conversation?.id;
  if (!conversationId) return 'skipped';
  // Source of truth for inbound routing: the activity's recipient IS the bot
  // (Teams sends a copy to every installed bot with its own recipient.id).
  // Route to that recipient.
  const routedBotAppId = botAppId;
  const id = activity.id ?? `synth-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
  const receivedAt = Date.now();
  const item: BufferedActivity = {
    id,
    ownerOid,
    receivedAt,
    expiresAt: receivedAt + BUFFER_TTL_MS,
    notifyOffline: offlineNotice,
    activity: JSON.parse(JSON.stringify(activity)),
    // attachmentToken rides OUTSIDE `activity` so the laptop never persists it
    // to the durable inbound-payload log. (#54)
    ...(attachmentToken ? { attachmentToken } : {}),
  };

  // Usage dimensions (issue #111): full conv id split into channel/thread so
  // channel threads count distinctly; conversation type + activity type; a
  // truncated msg id. No user identity / title / content.
  const parts = splitConversation(conversationId);
  const convType =
    (activity.conversation as { conversationType?: string } | undefined)?.conversationType ?? 'unknown';
  const actType = activity.type ?? 'unknown';

  const botState = getBotState(routedBotAppId);
  const deliveryId = activity.type === 'message'
    ? createHash('sha256').update(JSON.stringify([ownerOid, activity.conversation?.tenantId, conversationId, id])).digest('hex')
    : randomUUID();
  const buf = getBotBuffer(routedBotAppId);
  const existing = buf.get(deliveryId);
  if (existing && existing.expiresAt > receivedAt) {
    return existing.socketId && botState.socket?.id === existing.socketId ? 'ws' : 'buffered';
  }
  if (existing) {
    buf.delete(deliveryId);
    if (existing.offlineBuffered) invalidateOfflineNoticeOnLoss(routedBotAppId, existing.activity, deliveryId);
  }
  let delivery: 'ws' | 'buffered';
  if (botState.socket && deliverActivity(routedBotAppId, botState.socket, deliveryId, item)) {
    delivery = 'ws';
    log.info('[activity] forwarded ws', {
      msg: truncMsgId(id),
      bot: routedBotAppId,
      ownerOid: (botState.ownerOid ?? '?').slice(0, 8),
      conv: parts.conv,
      ...(parts.thread ? { channelId: parts.channel, thread: parts.thread } : {}),
      convType,
      actType,
      img: attachmentToken ? 1 : 0,
    });
  } else {
    item.offlineBuffered = true;
    bufferActivity(routedBotAppId, deliveryId, item);
    delivery = 'buffered';
    log.info('[activity] buffered', {
      msg: truncMsgId(id),
      bot: routedBotAppId,
      conv: parts.conv,
      ...(parts.thread ? { channelId: parts.channel, thread: parts.thread } : {}),
      convType,
      actType,
      buf: buf.size,
    });
  }

  trackUsage(
    'relay_usage',
    {
      dir: 'in',
      delivery,
      bot: routedBotAppId,
      conv: parts.conv,
      channel: parts.channel,
      thread: parts.thread,
      convType,
      actType,
      msg: truncMsgId(id),
    },
    { img: attachmentToken ? 1 : 0 },
  );

  return delivery;
}
