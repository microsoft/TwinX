// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// socket.io /twin namespace: per-bot laptop connections.
//
// Differs from twin-relay/ws.ts:
//   - At most one socket **per botAppId** (not "one global", and not "one per
//     user" — a user can run multiple bots, each on its own agent process).
//     New connection kicks the prior one for that bot only.
//   - Drains the per-bot buffer (not the global buffer).
//   - Outbound is bot-scoped: handleOutbound signs Teams calls with the
//     calling bot's AAD creds; Teams itself enforces "is this bot installed
//     in this conv". The relay does NOT maintain a per-conv ownership map.
//
// Handshake contract: the laptop agent connects with
//   * AAD bearer token in `socket.handshake.auth.token` (verified for tenant +
//     audience + scope)
//   * botAppId in `socket.handshake.auth.botAppId` OR `?botAppId=` query.
// The relay then validates that the bot exists, is active, and is owned by
// the OID inside the bearer token. Mismatch → kick.

import type { Namespace, Socket } from 'socket.io';
import { deliverActivity } from './activity-delivery.js';
import { invalidateOfflineNoticeOnLoss, notifyOfflineIfMessage, pruneOfflineNotices } from './offline-notice.js';
import type { TeamsLayer } from './teams.js';
import { state, getBotState, getBotBuffer, parseReportedMachineName, type BotProfileSyncPayload } from './state.js';
import { resolveTeamsIcon } from '../portal/bot-icon.js';
import { resolveBotTeamsAppVersion } from '../portal/teams-zip.js';
import { handleOutbound, handleUpdate, handleDelete, handleReaction } from './outbound.js';
import { emitMembersFailure, handleReadMembers } from './members.js';
import { readChannelMetadata, type ChannelMetadataResult } from './channel-metadata.js';
import { sendOwnerTargetedCard, deleteOwnerTargetedCard } from './targeted.js';
import {
  AuthError,
  authorize,
  type TokenVerifier,
} from './auth.js';
import type {
  BotStatePayload,
  BufferedActivity,
  CommandResultPayload,
  KickPayload,
  PingPayload,
  PongPayload,
  RelayCapabilitiesPayload,
  SendActivityPayload,
  UpdateActivityPayload,
  DeleteActivityPayload,
  ReactActivityPayload,
} from './types.js';
import type { BotEventBus, BotPresenceData } from './bot-events.js';
import { effectiveBotEnabled, type BotRecord, type BotsRepo } from '../registry/bots-repo.js';
import { log } from '../shared/log.js';
import { trackUsage } from '../shared/telemetry.js';
import type { PeerRelayService } from '../peer/service.js';
import { matchesCreatorEntry } from '../registry/settings.js';
import type { PresenceStateRow } from '../registry/backend.js';
import { CONNECTION_CHECKPOINT_MS, type PresenceConnections } from '../registry/presence-connections.js';
import type { WamSessions } from './wam-session.js';

export interface MountWsOptions {
  tenantId: string;
  audience: string;
  requiredScope: string;
  getLayer: () => TeamsLayer;
  getOfflineAutoReply?: () => Promise<string>;
  repo: BotsRepo;
  joseVerifier: TokenVerifier;
  readTeamsManifestTemplate?: () => Promise<string>;
  wamOidcEnabled?: boolean;
  wamSessions?: WamSessions;
  /** Test seam; offline-notice grace period after disconnect (defaults to RECONNECT_GRACE_MS). */
  reconnectGraceMs?: number;
  onConnectionChanged?: (botAppId: string, connected: boolean, connectionId?: string, baseline?: PresenceStateRow) => void | Promise<void>;
  connections?: PresenceConnections;
  peerService?: PeerRelayService;
  peerEnabled?: boolean;
  readNetworkUsers?: () => readonly string[];
  botEvents?: BotEventBus;
}

interface SocketData {
  sessionExpiresAt?: number;
  presenceBaseline?: PresenceStateRow;
  oid?: string;
  upn?: string;
  botAppId?: string;
  bot?: BotRecord;
}

function readBotAppId(socket: Socket): string | null {
  const fromAuth = (socket.handshake.auth as { botAppId?: unknown } | undefined)?.botAppId;
  if (typeof fromAuth === 'string' && fromAuth.length > 0) return fromAuth;
  const fromQuery = (socket.handshake.query as { botAppId?: unknown } | undefined)?.botAppId;
  if (typeof fromQuery === 'string' && fromQuery.length > 0) return fromQuery;
  return null;
}

/** twin-main reports its package version on the handshake; informational only. */
function readAgentVersion(socket: Socket): string | null {
  const fromAuth = (socket.handshake.auth as { version?: unknown } | undefined)?.version;
  if (typeof fromAuth === 'string' && fromAuth.length > 0 && fromAuth.length <= 64) return fromAuth;
  return null;
}

/**
 * Capability tokens the agent advertises on the handshake (`auth.caps`). Used by
 * the portal to feature-detect optional agent behaviors (e.g. `update` gates the
 * remote Update button). Parsed DEFENSIVELY — an older agent omits the field, and
 * we never trust its shape: keep only short string entries, cap the count, and
 * fall back to `[]` for anything unexpected so a malformed handshake can't crash
 * the relay or bloat state.
 */
function readAgentCaps(socket: Socket): string[] {
  const raw = (socket.handshake.auth as { caps?: unknown } | undefined)?.caps;
  if (!Array.isArray(raw)) return [];
  const caps: string[] = [];
  for (const c of raw) {
    if (typeof c === 'string' && c.length > 0 && c.length <= 32) caps.push(c);
    if (caps.length >= 16) break;
  }
  return caps;
}

export function mountTwinNamespace(ns: Namespace, opts: MountWsOptions): void {
  const observeConnection = (botAppId: string, connected: boolean, socket: Socket): void => {
    const failed = (error: unknown) => log.error('[presence] observer failed', {
      botAppId, connected, err: error instanceof Error ? error.stack : String(error),
    });
    try {
      Promise.resolve(opts.onConnectionChanged?.(botAppId, connected, socket.id,
        connected ? (socket.data as SocketData).presenceBaseline : undefined)).catch(failed);
    } catch (error) {
      failed(error);
    }
  };
  ns.use(async (socket, next) => {
    const botAppId = readBotAppId(socket);
    const clientVersion = readAgentVersion(socket) ?? 'unknown';
    try {
      if (!botAppId) throw new AuthError('INVALID_TOKEN', 'missing botAppId');
      await opts.repo.reload('delay');
      const bot = opts.repo.getByBotAppId(botAppId);
      if (!bot) throw new AuthError('INVALID_TOKEN', 'unknown botAppId');
      const tokenType = socket.handshake.auth?.tokenType;
      if (tokenType !== undefined && tokenType !== 'wam-session') {
        throw new AuthError('INVALID_TOKEN', 'unknown credential type');
      }
      if (tokenType === 'wam-session' && !opts.wamOidcEnabled) {
        throw new AuthError('OIDC_DISABLED', 'WAM OIDC authentication is disabled');
      }
      const wamSessions = opts.wamSessions;
      if (tokenType === 'wam-session' && !wamSessions) {
        throw new AuthError('OIDC_POLICY_REJECTED', 'WAM sessions are unavailable');
      }
      const claims = tokenType === 'wam-session' && wamSessions
        ? await wamSessions.authorize(socket.handshake.auth.token, botAppId)
        : await authorize(socket.handshake.auth?.token, opts.joseVerifier, {
        tenantId: opts.tenantId,
        audience: opts.audience,
        requiredScope: opts.requiredScope,
      });

      // Re-check after validation, refreshing if the shared 30-second snapshot expired.
      await opts.repo.reload('delay');
      const finalBot = opts.repo.getByBotAppId(bot.botAppId);
      if (
        !finalBot
        || finalBot.ownerOid !== claims.oid
        || !effectiveBotEnabled(finalBot)
      ) {
        throw new AuthError('INVALID_TOKEN', 'bot authorization changed');
      }
      const data = socket.data as SocketData;
      data.oid = claims.oid;
      data.upn = claims.upn;
      data.botAppId = finalBot.botAppId;
      data.bot = finalBot;
      if ('expiresAt' in claims && typeof claims.expiresAt === 'number') {
        data.sessionExpiresAt = claims.expiresAt;
      }
      const clientIp = String(socket.handshake.headers['x-forwarded-for'] ?? '').split(',', 1)[0].trim()
        || socket.handshake.address;
      const userAgent = typeof socket.handshake.headers['user-agent'] === 'string'
        ? socket.handshake.headers['user-agent'].slice(0, 200)
        : undefined;
      const claimUti = 'uti' in claims && typeof claims.uti === 'string' ? claims.uti : undefined;
      const claimAppId = 'appId' in claims && typeof claims.appId === 'string' ? claims.appId : undefined;
      log.info('[ws-auth]', {
        botAppId: finalBot.botAppId,
        oid: claims.oid,
        ...(claimUti ? { uti: claimUti } : {}),
        ...(claimAppId ? { appId: claimAppId } : {}),
        clientIp,
        ...(userAgent ? { userAgent } : {}),
        uriStem: ns.name,
        validator: 'jose',
        tokenType: tokenType ?? 'access',
        outcome: 'accepted',
        version: clientVersion,
      });
      next();
    } catch (err) {
      const code = err instanceof AuthError ? err.code : 'INVALID_TOKEN';
      const clientIp = String(socket.handshake.headers['x-forwarded-for'] ?? '').split(',', 1)[0].trim()
        || socket.handshake.address;
      const userAgent = typeof socket.handshake.headers['user-agent'] === 'string'
        ? socket.handshake.headers['user-agent'].slice(0, 200)
        : undefined;
      log.info('[ws-auth]', {
        ...(botAppId ? { botAppId } : {}),
        clientIp,
        ...(userAgent ? { userAgent } : {}),
        uriStem: ns.name,
        validator: 'jose',
        outcome: 'rejected',
        version: clientVersion,
        code,
        retry: 'terminal',
      });
      next(new Error(code));
    }
  });

  ns.on('connection', (socket) => {
    const data = socket.data as SocketData;
    const oid = data.oid;
    const upn = data.upn ?? 'unknown';
    const bot = data.bot;
    if (!oid || !bot) {
      socket.disconnect(true);
      return;
    }
    if (data.sessionExpiresAt) {
      const expiryTimer = setTimeout(() => socket.conn.close(), Math.max(0, data.sessionExpiresAt - Date.now()));
      expiryTimer.unref();
      socket.once('disconnect', () => clearTimeout(expiryTimer));
    }

    const botState = getBotState(bot.botAppId);
    if (botState.socket && botState.socket.id !== socket.id) {
      const kicked = botState.socket;
      const kickPayload: KickPayload = { type: 'kick', reason: 'NEW_CONNECTION' };
      kicked.emit('kick', kickPayload);
      kicked.disconnect(true);
      log.info('[ws] kick prior', { oid: oid.slice(0, 8), bot: bot.botAppId.slice(0, 8) });
    }
    botState.socket = socket;
    botState.connectedSince = Date.now();
    botState.lastConnectedAt = botState.connectedSince;
    botState.disconnectedAt = null;
    botState.ownerOid = oid;
    botState.ownerUpn = upn;
    botState.lastSeenAt = Date.now();
    const reportedVersion = readAgentVersion(socket);
    if (reportedVersion) botState.agentVersion = reportedVersion;
    // Clear stale names when an older client reconnects without this field.
    botState.machineName = parseReportedMachineName(socket.handshake.auth?.machineName);
    // Capability tokens (empty for agents predating capability reporting). Always
    // overwrite — a reconnecting agent may have gained/lost caps across an update.
    const reportedCaps = readAgentCaps(socket);
    botState.caps = reportedCaps;
    const storeId = socket.handshake.auth?.activityStoreId;
    botState.activityStoreId = reportedCaps.includes('activity-ack-v1')
      && typeof storeId === 'string' && storeId.length > 0 && storeId.length <= 64 ? storeId : undefined;
    socket.emit('relayCapabilities', ['chat-threads-v1', 'owner-targeted-cards-v1', 'owner-targeted-card-delete-v1', 'native-permission-cards-v1', 'native-elicitation-cards-v1', 'guardrail-setup-cards-v1', 'owner-personal-setup-cards-v1', 'peer-delivery-receipts-v1', 'teams-command-cards-v1', 'teams-command-suggested-actions-v1', 'bot-state-v1'] satisfies RelayCapabilitiesPayload);
    const readTemplate = (): Promise<string | undefined> => opts.readTeamsManifestTemplate
      ? opts.readTeamsManifestTemplate().catch(() => undefined)
      : Promise.resolve(undefined);
    void Promise.all([resolveTeamsIcon(bot, 'color'), readTemplate()])
      .then(([icon, templateRaw]) => {
        if (!socket.connected) return;
        const current = opts.repo.getByBotAppId(bot.botAppId) ?? bot;
        const teamsAppVersion = resolveBotTeamsAppVersion(templateRaw, current.manifestRevision);
        const payload: BotProfileSyncPayload = {
          displayName: current.displayName,
          iconColorBase64: icon.bytes.toString('base64'),
          ...(teamsAppVersion ? { teamsAppVersion } : {}),
          updatedAt: current.updatedAt,
        };
        socket.emit('botProfile', payload);
      })
      .catch(async (err) => {
        if (!socket.connected) return;
        log.warn('[ws] botProfile icon resolve failed; syncing displayName only', {
          botAppId: bot.botAppId,
          err: err instanceof Error ? err.message : String(err),
        });
        const current = opts.repo.getByBotAppId(bot.botAppId) ?? bot;
        const teamsAppVersion = resolveBotTeamsAppVersion(await readTemplate(), current.manifestRevision);
        if (!socket.connected) return;
        socket.emit('botProfile', {
          displayName: current.displayName,
          ...(teamsAppVersion ? { teamsAppVersion } : {}),
          updatedAt: current.updatedAt,
        } satisfies BotProfileSyncPayload);
      });
    const buildPresence = (online: boolean): BotPresenceData => ({
      online,
      connectedSince: online ? botState.connectedSince : null,
      agentVersion: botState.agentVersion ?? null,
      machineName: botState.machineName ?? null,
      devBoxUniqueId: null,
      devTunnel: {
        status: 'unavailable',
        url: null,
        tunnelId: null,
      },
    });
    observeConnection(bot.botAppId, true, socket);
    opts.botEvents?.resetBotTopics(bot.botAppId);
    opts.botEvents?.publishPresence(bot.botAppId, oid, buildPresence(true));
    log.info('[ws] connection', { botAppId: bot.botAppId, validator: 'jose', outcome: 'connected', version: reportedVersion ?? 'unknown' });
    trackUsage('relay_usage', { dir: 'ws', kind: 'connect', bot: bot.botAppId, agentVersion: reportedVersion ?? 'unknown' });

    drainBufferTo(socket, bot.botAppId);
    if (opts.peerService) {
      void opts.peerService.deliverPending(bot.botAppId).catch((error) => {
        log.warn('[peer] reconnect inbox scan failed', {
          botAppId: bot.botAppId,
          err: error instanceof Error ? error.message : String(error),
        });
      });
    }

    const withEnabledBot = async (
      action: () => void | Promise<void>,
      onUnavailable?: (code: string) => void,
    ): Promise<void> => {
      try {
        await opts.repo.reload('delay');
      } catch {
        log.warn('[ws] bot availability read failed', {
          botAppId: bot.botAppId,
          actorType: 'agent',
          reason: 'registry_unavailable',
          effectiveEnabled: null,
        });
        onUnavailable?.('AUTH_UNAVAILABLE');
        return;
      }
      const current = opts.repo.getByBotAppId(bot.botAppId);
      if (
        !current
        || current.ownerOid !== oid
        || !effectiveBotEnabled(current)
      ) {
        onUnavailable?.('FORBIDDEN');
        socket.emit('kick', { type: 'kick', reason: 'BOT_DISABLED' } satisfies KickPayload);
        socket.disconnect(true);
        log.info('[ws] bot disabled', {
          botAppId: bot.botAppId,
          actorType: current?.adminEnabled === false ? 'admin' : 'owner',
          reason: 'bot_disabled',
          effectiveEnabled: false,
        });
        return;
      }
      await action();
    };

    for (const event of ['sendOwnerTargetedCard', 'updateOwnerTargetedCard'] as const) {
      socket.on(event, (msg: unknown, ack: unknown) => {
        if (typeof ack !== 'function') return;
        const current = () => opts.repo.getByBotAppId(bot.botAppId);
        const authorized = () => {
          const record = current();
          return socket.connected && state.bots.get(bot.botAppId)?.socket === socket
            && !!record && record.ownerOid === oid && effectiveBotEnabled(record);
        };
        const signal = AbortSignal.timeout(15_000);
        void withEnabledBot(async () => {
          const record = current();
          if (!record || !authorized()) { ack({ error: { code: 'FORBIDDEN' } }); return; }
          ack(await sendOwnerTargetedCard(opts.getLayer(), bot.botAppId, opts.tenantId, record.ownerOid,
            record.ownerDisplayName, msg, authorized, signal, event === 'updateOwnerTargetedCard'));
        }, code => ack({ error: { code } })).catch(() => ack({ error: { code: 'DELIVERY_UNCERTAIN' } }));
      });
    }

    socket.on('deleteOwnerTargetedCard', (msg: unknown, ack: unknown) => {
      if (typeof ack !== 'function') return;
      const current = () => opts.repo.getByBotAppId(bot.botAppId);
      const authorized = () => {
        const record = current();
        return socket.connected && state.bots.get(bot.botAppId)?.socket === socket
          && !!record && record.ownerOid === oid && effectiveBotEnabled(record);
      };
      const signal = AbortSignal.timeout(15_000);
      void withEnabledBot(async () => {
        const record = current();
        if (!record || !authorized()) { ack({ error: { code: 'FORBIDDEN' } }); return; }
        ack(await deleteOwnerTargetedCard(opts.getLayer(), bot.botAppId, opts.tenantId, record.ownerOid,
          msg, authorized, signal));
      }, code => ack({ error: { code } })).catch(() => ack({ error: { code: 'DELIVERY_UNCERTAIN' } }));
    });

    socket.on('sendActivity', (msg: SendActivityPayload) => {
      void withEnabledBot(() => handleOutbound(
        socket,
        opts.getLayer(),
        opts.repo,
        bot.botAppId,
        msg,
        opts.peerService,
      ));
    });

    socket.on('updateActivity', (msg: UpdateActivityPayload) => {
      void withEnabledBot(() => handleUpdate(socket, opts.getLayer(), opts.repo, bot.botAppId, msg));
    });

    socket.on('deleteActivity', (msg: DeleteActivityPayload) => {
      void withEnabledBot(() => handleDelete(socket, opts.getLayer(), opts.repo, bot.botAppId, msg));
    });

    socket.on('reactActivity', (msg: ReactActivityPayload) => {
      void withEnabledBot(() => handleReaction(socket, opts.getLayer(), opts.repo, bot.botAppId, msg));
    });

    socket.on('readMembers', (msg: unknown) => {
      const fail = (code: string) => emitMembersFailure(socket, msg, {
        code, message: code === 'FORBIDDEN' ? 'Bot is no longer authorized' : 'Bot availability check failed',
      });
      if (!socket.connected || state.bots.get(bot.botAppId)?.socket?.id !== socket.id) {
        fail('FORBIDDEN');
        return;
      }
      void withEnabledBot(
        () => handleReadMembers(socket, opts.getLayer(), bot.botAppId, opts.tenantId, msg),
        fail,
      ).catch(() => fail('AUTH_UNAVAILABLE'));
    });

    socket.on('readChannelMetadata', (msg: unknown, ack: (result: ChannelMetadataResult) => void) => {
      if (typeof ack !== 'function') return;
      const fail = (code: string) => ack({ error: { code, message: 'Bot is not available for metadata reads' } });
      if (!socket.connected || state.bots.get(bot.botAppId)?.socket?.id !== socket.id) {
        fail('FORBIDDEN');
        return;
      }
      void withEnabledBot(async () => {
        ack(await readChannelMetadata(opts.getLayer(), bot.botAppId, opts.tenantId, msg));
      }, fail).catch(() => fail('AUTH_UNAVAILABLE'));
    });

    const peerError = (
      ack: unknown,
      error: unknown,
      context: Record<string, unknown> = {},
    ): void => {
      log.error('[peer] operation rejected', {
        event: 'peer.operation.rejected',
        decision: 'deny',
        ...context,
        errorClass: error instanceof Error ? error.name : 'UnknownError',
        errorMessage: error instanceof Error ? error.message : String(error),
        ...(error instanceof Error && error.stack
          ? { errorStack: error.stack.slice(0, 8_192) }
          : {}),
      });
      if (typeof ack !== 'function') return;
      (ack as (result: unknown) => void)({
        ok: false,
        error: {
          code: error && typeof error === 'object' && 'code' in error
            && typeof error.code === 'string' ? error.code : 'PEER_FAILED',
          message: error instanceof Error ? error.message : 'Peer operation failed',
        },
      });
    };

    socket.on('getPeerNetworkEligibility', (_msg: unknown, ack: unknown) => {
      if (typeof ack !== 'function') return;
      void withEnabledBot(() => {
        const current = opts.repo.getByBotAppId(bot.botAppId)!;
        const eligible = opts.peerEnabled === true && (opts.readNetworkUsers?.() ?? []).some(
          (entry) => matchesCreatorEntry(entry, current.ownerUpn, current.ownerOid),
        );
        ack({ ok: true, eligible });
      }, (code) => peerError(ack, Object.assign(new Error('Bot is unavailable'), { code })))
        .catch((error) => peerError(ack, error, { operation: 'getPeerNetworkEligibility', botAppId: bot.botAppId }));
    });

    socket.on('listPeers', (msg: { conversationId?: unknown; includePresence?: unknown }, ack: unknown) => {
      if (typeof ack !== 'function' || !opts.peerService) {
        peerError(ack, new Error('Peer service is not configured'));
        return;
      }
      void withEnabledBot(async () => {
        if (msg?.includePresence !== undefined && typeof msg.includePresence !== 'boolean') {
          throw Object.assign(new Error('includePresence must be a boolean'), { code: 'BAD_REQUEST' });
        }
        const peers = await opts.peerService!.listPeers(
          bot.botAppId, msg?.conversationId, undefined, msg?.includePresence === true,
        );
        (ack as (result: unknown) => void)({ ok: true, peers });
      }, (code) => peerError(ack, Object.assign(new Error('Bot is unavailable'), { code })))
        .catch((error) => peerError(ack, error, {
          operation: 'listPeers',
          sourceBotId: bot.botAppId,
          conversationId: msg?.conversationId,
        }));
    });

    socket.on('sendPeerMessage', (msg: {
      requestId?: unknown;
      conversationId?: unknown;
      targetBotId?: unknown;
      text?: unknown;
      replyTo?: unknown;
    }, ack: unknown) => {
      if (typeof ack !== 'function' || !opts.peerService) {
        peerError(ack, new Error('Peer service is not configured'));
        return;
      }
      void withEnabledBot(async () => {
        const result = await opts.peerService!.sendFromLaptop(bot.botAppId, msg ?? {});
        const peerStatus = result.metadata?.peerStatus;
        const validPeerStatus = peerStatus === 'accepted' || peerStatus === 'rate-limited' || peerStatus === 'failed'
          ? peerStatus : undefined;
        const teamsMessageId = typeof result.metadata?.teamsMessageId === 'string' && result.metadata.teamsMessageId
          ? result.metadata.teamsMessageId : undefined;
        const peerMessageId = validPeerStatus === 'accepted'
          && typeof result.metadata?.peerMessageId === 'string' && result.metadata.peerMessageId
          ? result.metadata.peerMessageId : undefined;
        (ack as (value: unknown) => void)({
          ok: true,
          acknowledgement: {
            messageId: result.messageId,
            contextId: result.contextId,
            ...(validPeerStatus ? { peerStatus: validPeerStatus } : {}),
            ...(teamsMessageId ? { teamsMessageId } : {}),
            ...(peerMessageId ? { peerMessageId } : {}),
          },
        });
      }, (code) => peerError(ack, Object.assign(new Error('Bot is unavailable'), { code })))
        .catch((error) => peerError(ack, error, {
          operation: 'sendPeerMessage',
          requestId: msg?.requestId,
          sourceBotId: bot.botAppId,
          targetBotId: msg?.targetBotId,
          conversationId: msg?.conversationId,
        }));
    });

    socket.on('startPeerTask', (msg: {
      requestId?: unknown;
      conversationId?: unknown;
      targetBotId?: unknown;
      text?: unknown;
    }, ack: unknown) => {
      if (typeof ack !== 'function' || !opts.peerService) {
        peerError(ack, new Error('Peer service is not configured'));
        return;
      }
      void withEnabledBot(async () => {
        const task = await opts.peerService!.startTaskFromLaptop(bot.botAppId, msg ?? {});
        (ack as (value: unknown) => void)({ ok: true, task });
      }, (code) => peerError(ack, Object.assign(new Error('Bot is unavailable'), { code })))
        .catch((error) => peerError(ack, error, {
          operation: 'startPeerTask',
          requestId: msg?.requestId,
          sourceBotId: bot.botAppId,
          targetBotId: msg?.targetBotId,
          conversationId: msg?.conversationId,
        }));
    });

    socket.on('getPeerTask', (msg: {
      taskId?: unknown;
      conversationId?: unknown;
    }, ack: unknown) => {
      if (typeof ack !== 'function' || !opts.peerService) {
        peerError(ack, new Error('Peer service is not configured'));
        return;
      }
      void withEnabledBot(async () => {
        const task = await opts.peerService!.getTaskFromLaptop(
          bot.botAppId,
          msg?.taskId,
          msg?.conversationId,
        );
        (ack as (value: unknown) => void)({ ok: true, task });
      }, (code) => peerError(ack, Object.assign(new Error('Bot is unavailable'), { code })))
        .catch((error) => peerError(ack, error, {
          operation: 'getPeerTask',
          sourceBotId: bot.botAppId,
          taskId: msg?.taskId,
          conversationId: msg?.conversationId,
        }));
    });

    socket.on('listPeerTasks', (msg: {
      conversationId?: unknown;
      pageSize?: unknown;
      pageToken?: unknown;
    }, ack: unknown) => {
      if (typeof ack !== 'function' || !opts.peerService) {
        peerError(ack, new Error('Peer service is not configured'));
        return;
      }
      void withEnabledBot(async () => {
        const result = await opts.peerService!.listTasksFromLaptop(bot.botAppId, msg ?? {});
        (ack as (value: unknown) => void)({ ok: true, ...result });
      }, (code) => peerError(ack, Object.assign(new Error('Bot is unavailable'), { code })))
        .catch((error) => peerError(ack, error, {
          operation: 'listPeerTasks',
          sourceBotId: bot.botAppId,
          conversationId: msg?.conversationId,
        }));
    });

    socket.on('cancelPeerTask', (msg: {
      taskId?: unknown;
      conversationId?: unknown;
    }, ack: unknown) => {
      if (typeof ack !== 'function' || !opts.peerService) {
        peerError(ack, new Error('Peer service is not configured'));
        return;
      }
      void withEnabledBot(async () => {
        const task = await opts.peerService!.cancelTaskFromLaptop(
          bot.botAppId,
          msg?.taskId,
          msg?.conversationId,
        );
        (ack as (value: unknown) => void)({ ok: true, task });
      }, (code) => peerError(ack, Object.assign(new Error('Bot is unavailable'), { code })))
        .catch((error) => peerError(ack, error, {
          operation: 'cancelPeerTask',
          sourceBotId: bot.botAppId,
          taskId: msg?.taskId,
          conversationId: msg?.conversationId,
        }));
    });

    socket.on('peerTaskUpdate', (msg: {
      taskId?: unknown;
      sequence?: unknown;
      state?: unknown;
      text?: unknown;
    }, ack: unknown) => {
      if (typeof ack !== 'function' || !opts.peerService) {
        peerError(ack, new Error('Peer service is not configured'));
        return;
      }
      void withEnabledBot(async () => {
        const task = await opts.peerService!.updateTaskFromLaptop(bot.botAppId, msg ?? {});
        (ack as (value: unknown) => void)({ ok: true, task });
      }, (code) => peerError(ack, Object.assign(new Error('Bot is unavailable'), { code })))
        .catch((error) => peerError(ack, error, {
          operation: 'peerTaskUpdate',
          sourceBotId: bot.botAppId,
          taskId: msg?.taskId,
          sequence: msg?.sequence,
          state: msg?.state,
        }));
    });

    let checkpointAt = Date.now();
    let checkpointRunning = false;
    const checkpoint = async (lastSeenAt: number, disconnectedAt?: number): Promise<void> => {
      if (!data.presenceBaseline) return;
      try {
        await opts.connections?.checkpoint(bot.botAppId, socket.id, lastSeenAt, disconnectedAt);
        checkpointAt = Date.now();
      } catch (error) {
        log.error('[presence] connection checkpoint failed', {
          botAppId: bot.botAppId, connectionId: socket.id,
          err: error instanceof Error ? error.stack : String(error),
        });
      }
    };
    const onHeartbeat = (): void => {
      const s = state.bots.get(bot.botAppId);
      if (!s || s.socket?.id !== socket.id) return;
      s.lastSeenAt = Date.now();
      if (!opts.connections || checkpointRunning || Date.now() - checkpointAt < CONNECTION_CHECKPOINT_MS) return;
      checkpointRunning = true;
      void checkpoint(s.lastSeenAt).finally(() => { checkpointRunning = false; });
    };
    socket.conn.on('heartbeat', onHeartbeat);
    socket.on('ping', (msg: PingPayload) => {
      const s = state.bots.get(bot.botAppId);
      if (s && s.socket?.id === socket.id) s.lastSeenAt = Date.now();
      const pong: PongPayload = { type: 'pong', ts: msg?.ts ?? 0, serverTs: Date.now() };
      socket.emit('pong', pong);
    });

    // Best-effort ack for a relay-issued `command` (portal Update button). The
    // agent usually restarts moments later, so this is purely for observability —
    // we never block on it. Guard on socket identity so a stale socket can't spoof.
    socket.on('commandResult', (msg: CommandResultPayload) => {
      const s = state.bots.get(bot.botAppId);
      if (!s || s.socket?.id !== socket.id) return;
      s.lastSeenAt = Date.now();
      log.info('[ws] commandResult', {
        bot: bot.botAppId.slice(0, 8),
        requestId: typeof msg?.requestId === 'string' ? msg.requestId : 'unknown',
        ok: !!msg?.ok,
        ...(msg?.error ? { errCode: msg.error.code, errMsg: String(msg.error.message).slice(0, 200) } : {}),
      });
    });

    // Generic ephemeral bot state updates (schema-agnostic per-topic JSON stored
    // in memory and fanned out to the owner's /portal/api/events SSE streams).
    socket.on('botState', (msg: BotStatePayload) => {
      const s = state.bots.get(bot.botAppId);
      if (!s || s.socket?.id !== socket.id) return;
      s.lastSeenAt = Date.now();
      opts.botEvents?.setBotTopic(bot.botAppId, oid, msg?.topic, msg?.data);
    });

    socket.on('disconnect', (reason) => {
      socket.conn.off('heartbeat', onHeartbeat);
      const s = state.bots.get(bot.botAppId);
      if (s && s.socket?.id === socket.id) {
        s.socket = null;
        s.connectedSince = null;
        const transientDisconnect = reason !== 'server namespace disconnect' && reason !== 'server shutting down';
        s.disconnectedAt = transientDisconnect ? Date.now() : null;
        if (transientDisconnect) {
          const disconnectedAt = s.disconnectedAt!;
          const retained: BufferedActivity[] = [];
          for (const item of getBotBuffer(bot.botAppId).values()) {
            if (item.socketId !== socket.id || item.expiresAt <= disconnectedAt) continue;
            item.offlineBuffered = true;
            if (item.notifyOffline) retained.push(item);
          }
          for (const item of retained) {
            const current = opts.repo.getByBotAppId(bot.botAppId);
            if (!current || current.ownerOid !== item.ownerOid || !effectiveBotEnabled(current)) break;
            void notifyOfflineIfMessage(
              opts.getLayer,
              opts.repo,
              bot.botAppId,
              item.activity,
              opts.getOfflineAutoReply,
              opts.reconnectGraceMs !== undefined ? { graceMs: opts.reconnectGraceMs } : undefined,
            );
          }
        }
        void checkpoint(s.lastSeenAt ?? s.lastConnectedAt ?? Date.now(), Date.now());
        observeConnection(bot.botAppId, false, socket);
        opts.botEvents?.publishPresence(bot.botAppId, oid, buildPresence(false));
      }
      log.info('[ws] disconnect', {
        botAppId: bot.botAppId,
        validator: 'jose',
        outcome: 'disconnected',
        version: reportedVersion ?? 'unknown',
        reason,
      });
      trackUsage('relay_usage', { dir: 'ws', kind: 'disconnect', bot: bot.botAppId, reason: typeof reason === 'string' ? reason : undefined });
    });

    if (opts.connections) {
      const isCurrent = () => socket.connected && state.bots.get(bot.botAppId)?.socket === socket;
      // One attempt per connection. Retrying an old registration could reclaim a newer owner.
      void opts.connections.register(bot.botAppId, {
        connectionId: socket.id, lastConnectedAt: botState.lastConnectedAt,
        machineName: botState.machineName, agentVersion: reportedVersion,
      }, isCurrent).then((baseline) => {
        if (!isCurrent()) {
          log.info('[presence] registration completion ignored', {
            botAppId: bot.botAppId, connectionId: socket.id, reason: 'connection_superseded',
          });
          return;
        }
        data.presenceBaseline = baseline;
        observeConnection(bot.botAppId, true, socket);
      }).catch((error: unknown) => {
        log.error('[presence] connection registration failed', {
          botAppId: bot.botAppId, connectionId: socket.id, outcome: 'notifications_paused',
          err: error instanceof Error ? error.stack : String(error),
        });
      });
    }
  });
}

export function drainBufferTo(socket: Socket, botAppId: string): { drained: number; expired: number } {
  const now = Date.now();
  let drained = 0;
  let expired = 0;
  const buf = getBotBuffer(botAppId);
  for (const [id, item] of buf) {
    if (item.expiresAt <= now) {
      buf.delete(id);
      if (item.offlineBuffered) invalidateOfflineNoticeOnLoss(botAppId, item.activity, id);
      expired++;
      continue;
    }
    if (deliverActivity(botAppId, socket, id, item)) drained++;
  }
  if (drained > 0 || expired > 0) {
    log.info('[ws] drained', { bot: botAppId.slice(0, 8), drained, expired });
  }
  return { drained, expired };
}

export function sweepBuffer(now: number = Date.now()): number {
  let swept = 0;
  for (const [botAppId, buf] of state.buffer) {
    for (const [id, item] of buf) {
      if (item.expiresAt <= now) {
        buf.delete(id);
        if (item.offlineBuffered) invalidateOfflineNoticeOnLoss(botAppId, item.activity, id);
        swept++;
      }
    }
  }
  pruneOfflineNotices(now);
  return swept;
}

// Re-export for use in index.ts
export type { BufferedActivity };
