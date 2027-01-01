// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// socket.io-client to the shared-relay /twin namespace.
//
// Speaks the 5-event protocol (twin-relay/src/relay/types.ts):
//   relay -> agent: activity / kick / pong / sendResult
//   agent -> relay: sendActivity / updateActivity / deleteActivity / reactActivity / ping
//
// Auth: `auth.token` on the handshake = AAD access_token / WAM session token.

import { io, type Socket } from 'socket.io-client';
import { randomUUID } from 'node:crypto';
import { EventEmitter } from 'node:events';
import { log } from '../log.js';
import { twinMainVersion } from '../version.js';
import { agentCapabilities } from '../capabilities.js';
import type {
  ActivityPayload,
  ChannelMetadataResult,
  CommandPayload,
  CommandResultPayload,
  DeleteActivityPayload,
  HandshakeAuth,
  MembersResultPayload,
  PingPayload,
  ReactActivityPayload,
  ReadChannelMetadataPayload,
  ReadMembersPayload,
  SendActivityPayload,
  SendOperationResult,
  UpdateActivityPayload,
} from '../../../protocol/relay.js';
export type { ChannelMetadataResult, HandshakeAuth } from '../../../protocol/relay.js';
import type {
  CancelPeerTaskRequest,
  GetPeerTaskRequest,
  ListPeersRequest,
  ListPeerTasksRequest,
  PeerAckResult,
  PeerDeliveryAcceptedEvent,
  PeerDeliveryAcceptedItem,
  PeerDeliveryFailedEvent,
  PeerDeliveryFailureItem,
  PeerMessageEvent,
  PeerResult,
  PeerTaskCancelResult,
  PeerTaskEvent,
  PeerTaskProbeResult,
  PeerTaskSnapshot,
  PeerTaskUpdateRequest,
  SendPeerMessageRequest,
  StartPeerTaskRequest,
} from '../../../protocol/peer.js';
export type {
  PeerDeliveryAcceptedEvent,
  PeerDeliveryAcceptedItem,
  PeerDeliveryFailedEvent,
  PeerDeliveryFailureItem,
  PeerMessageEvent,
  PeerResult,
  PeerTaskEvent,
  PeerTaskSnapshot,
} from '../../../protocol/peer.js';
import { resolveHostingMachineName } from '../hosting-machine.js';
import { InteractiveSignInRequired, type TokenSource } from '../auth/az-cli-source.js';

const MAX_RETRY_WINDOW_MS = 3 * 24 * 60 * 60 * 1000;
const PROACTIVE_TOKEN_REFRESH_BUFFER_MS = 2 * 60_000;
const WAKE_DISCONNECT_WINDOW_MS = 30_000;
const RECONNECT_SEND_WAIT_MS = 15_000;
const CAPABILITIES_SETTLE_WAIT_MS = 1_000;

export interface RelayClientOptions {
  activityStoreId?: string;
  relayUrl: string; // e.g. wss://my-twin-relay.azurewebsites.net
  botAppId: string; // required by the relay's per-bot handshake
  pkce: TokenSource;
  /** If set, attached to each new socket to register extra event handlers (e.g. teamsCommand). */
  onSocketReady?: (socket: Socket) => void;
  /** Clock override for deterministic tests. */
  now?: () => number;
}

export type ActivityEvent = Omit<ActivityPayload<Record<string, unknown>>, 'type'>;

export type SendOpts = Omit<SendActivityPayload, 'type' | 'requestId'>;

export interface OwnerTargetedCardOpts {
  conversationId: string;
  card: Record<string, unknown>;
  /** False sends quietly without a public reminder or another owner mention. */
  notifyOwner?: boolean;
  /** Selects Relay-owned public reminder wording when notifyOwner is true. */
  reminderKind?: 'proposal' | 'guardrail-setup';
  chatThread?: { chatId: string; rootMessageId: string };
  /** Client-side capability prerequisites enforced after reconnect/capability settle (never sent on the wire). */
  requiredCapabilities?: readonly string[];
}

export type UpdateOpts = Omit<UpdateActivityPayload, 'type' | 'requestId'>;

export type DeleteOpts = Omit<DeleteActivityPayload, 'type' | 'requestId'>;

export type ReactOpts = Omit<ReactActivityPayload, 'type' | 'requestId'>;

export type SendResult = SendOperationResult;

export type ReadMembersOpts = Omit<ReadMembersPayload, 'type' | 'requestId'>;

export type MembersResult = Omit<MembersResultPayload, 'type' | 'requestId'>;

/**
 * An out-of-band control command the relay pushed down to this agent (portal
 * "Update" button). Distinct from `activity` (Teams traffic). Only `update`
 * exists today; unknown commands are acked with an error and dropped.
 */
export type CommandEvent = Omit<CommandPayload, 'type'>;

export interface BotProfileEvent {
  displayName: string;
  iconColor?: Buffer;
  teamsAppVersion?: string;
  teamsAppUpdateReason?: 'branding' | 'manifest';
  updatedAt?: number;
}

export interface RelayClientEvents {
  connected: () => void;
  disconnected: (reason: string) => void;
  relayCapabilities: (caps: string[]) => void;
  activity: (a: ActivityEvent, acknowledge?: (result: { ok: boolean }) => void) => void;
  ownerTargetedCardAction: (a: ActivityEvent) => void;
  kicked: (reason: string) => void;
  'signin-required': (reason: string) => void;
  command: (c: CommandEvent) => void;
  botProfile: (profile: BotProfileEvent) => void;
  peerMessage: (
    message: PeerMessageEvent,
    acknowledge: (result: PeerAckResult) => void,
  ) => void;
  peerTask: (
    task: PeerTaskEvent,
    acknowledge: (result: PeerAckResult) => void,
  ) => void;
  peerTaskProbe: (
    input: { taskId?: unknown },
    acknowledge: (result: PeerTaskProbeResult) => void,
  ) => void;
  peerTaskCancel: (
    input: { taskId?: unknown; conversationId?: unknown },
    acknowledge: (result: PeerTaskCancelResult) => void,
  ) => void;
  peerDeliveryAccepted: (event: PeerDeliveryAcceptedEvent) => void;
  peerDeliveryFailed: (event: PeerDeliveryFailedEvent) => void;
}

/**
 * Build the handshake `auth` for the relay connection. Centralized so the
 * initial connect and the token-refresh reconnect can NEVER drift: both always
 * carry `version` AND `caps`. (Regression 2026-07: the refresh path rebuilt the
 * auth object without `caps`, so once a relay restart tripped a token refresh —
 * `connect_error INVALID_TOKEN` → `refreshTokenForNextAttempt` — the mutated
 * socket.auth dropped the agent's capabilities on that and every later
 * reconnect. The portal then showed "update unsupported" for a fully-capable
 * agent until a full process restart re-ran the initial connect.)
 */
export function buildHandshakeAuth(params: {
  activityStoreId?: string;
  token: string;
  tokenType?: 'oidc' | 'wam-session';
  botAppId: string;
  machineName?: string;
}): HandshakeAuth {
  return {
    token: params.token,
    ...(params.tokenType ? { tokenType: params.tokenType } : {}),
    botAppId: params.botAppId,
    version: twinMainVersion(),
    caps: [...agentCapabilities(), ...(params.activityStoreId ? ['activity-ack-v1'] : [])],
    ...(params.activityStoreId ? { activityStoreId: params.activityStoreId } : {}),
    ...(params.machineName ? { machineName: params.machineName } : {}),
  };
}

/**
 * Owns the long-lived socket.io connection to the shared relay.
 *
 * Reconnection is handled internally: socket.io has its own backoff, but we
 * intercept failed auth (handshake rejected) and re-fetch the AAD token before
 * the next attempt. If the cached refresh_token has expired we emit
 * `signin-required` and stop attempting until the UI calls `signIn()`.
 */
export class RelayClient extends EventEmitter {
  private socket: Socket | null = null;
  private connected = false;
  private intentionalShutdown = false;
  private retryDeadline: number | null = null;
  private retryWindowTimer: ReturnType<typeof setTimeout> | null = null;
  private authRetryTimer: ReturnType<typeof setTimeout> | null = null;
  private authRetryDelayMs = 2000;
  private refreshingSocket: Socket | null = null;
  private tokenExpiresAt: number | null = null;
  private lastWakeAt: number | null = null;
  private pingInterval: ReturnType<typeof setInterval> | null = null;
  private pendingSends = new Map<string, (r: SendResult) => void>();
  private pendingMemberReads = new Map<string, (r: MembersResult) => void>();
  private relayCapabilities = new Set<string>();
  private hasConnectedOnce = false;
  private awaitingCapabilities = false;
  private readonly reconnectWaiters = new Set<() => void>();
  private readonly botStates = new Map<string, { data: Record<string, unknown>; json: string }>();
  private machineName: Promise<string | undefined> | null = null;

  constructor(private readonly opts: RelayClientOptions) {
    super();
  }

  on<E extends keyof RelayClientEvents>(event: E, fn: RelayClientEvents[E]): this {
    return super.on(event, fn as (...args: unknown[]) => void);
  }

  isConnected(): boolean { return this.connected; }

  private currentTime(): number {
    return (this.opts.now ?? Date.now)();
  }

  /** True while a background connection or automatic retry loop is active. */
  isReconnecting(): boolean {
    return !this.connected
      && !this.intentionalShutdown
      && this.socket !== null
      && this.retryDeadline !== null
      && this.currentTime() < this.retryDeadline;
  }

  readHandbook(slug?: string): Promise<{ data: unknown; sourceUrl: string }> {
    return this.readProductContent(`/portal/guides${slug ? `/${encodeURIComponent(slug)}` : ''}`, 'Handbook');
  }

  private async readProductContent(path: string, label: string): Promise<{ data: unknown; sourceUrl: string }> {
    const url = new URL(path,
      this.opts.relayUrl.replace(/^wss:/i, 'https:').replace(/^ws:/i, 'http:'));
    url.searchParams.set('format', 'json');
    const { accessToken } = await this.opts.pkce.ensureToken();
    const response = await fetch(url, {
      headers: { Authorization: `Bearer ${accessToken}`, Accept: 'application/json' },
      signal: AbortSignal.timeout(20_000),
      redirect: 'error',
    });
    if (!response.ok) throw new Error(`${label} API returned HTTP ${response.status}.`);
    const data: unknown = await response.json();
    url.search = '';
    return { data, sourceUrl: url.href };
  }

  hasRelayCapability(cap: string): boolean {
    return this.relayCapabilities.has(cap);
  }

  async waitForRelayCapabilities(requiredCaps: readonly string[], conversationId = ''): Promise<boolean> {
    return this.waitForConnected('capabilities', conversationId, requiredCaps);
  }

  async sendOwnerTargetedCard(opts: OwnerTargetedCardOpts): Promise<SendResult> {
    return this.ownerTargetedCard('sendOwnerTargetedCard', opts);
  }

  async updateOwnerTargetedCard(opts: OwnerTargetedCardOpts & { messageId: string }): Promise<SendResult> {
    return this.ownerTargetedCard('updateOwnerTargetedCard', opts);
  }

  async deleteOwnerTargetedCard(opts: {
    conversationId: string;
    messageId: string;
    chatThread?: OwnerTargetedCardOpts['chatThread'];
  }): Promise<SendResult> {
    const fail = (code: string) => ({ error: { code, message: 'Private card deletion was not confirmed.' } });
    const ready = await this.waitForConnected(
      'deleteOwnerTargetedCard',
      opts.conversationId,
      ['owner-targeted-card-delete-v1'],
    );
    if (!ready || !this.socket || !this.connected) return fail('NOT_CONNECTED');
    if (!this.relayCapabilities.has('owner-targeted-card-delete-v1')) {
      return fail('RELAY_UPGRADE_REQUIRED');
    }
    try {
      const ack = await this.socket.volatile.timeout(20_000).emitWithAck('deleteOwnerTargetedCard', {
        conversationId: opts.conversationId,
        messageId: opts.messageId,
        ...(opts.chatThread ? { chatThread: opts.chatThread } : {}),
      });
      if (typeof ack?.messageId === 'string' && /^[^\s\x00-\x1f\x7f]{1,512}$/.test(ack.messageId) && !ack.error)
        return { messageId: ack.messageId };
      return fail(['INVALID_REQUEST', 'NO_THREAD_REF', 'FORBIDDEN', 'AUTH_UNAVAILABLE'].includes(ack?.error?.code)
        ? ack.error.code : 'DELIVERY_UNCERTAIN');
    } catch { return fail('DELIVERY_UNCERTAIN'); }
  }

  private async ownerTargetedCard(event: 'sendOwnerTargetedCard' | 'updateOwnerTargetedCard',
    opts: OwnerTargetedCardOpts & { messageId?: string }): Promise<SendResult> {
    const fail = (code: string) => ({ error: { code, message: 'Private card delivery was not confirmed.' } });
    const requiredCaps: string[] = [];
    if (opts.notifyOwner === false || opts.chatThread) requiredCaps.push('owner-targeted-cards-v1');
    if (opts.reminderKind === 'guardrail-setup') requiredCaps.push('guardrail-setup-cards-v1');
    if (opts.requiredCapabilities) {
      for (const cap of opts.requiredCapabilities) {
        if (!requiredCaps.includes(cap)) requiredCaps.push(cap);
      }
    }
    const ready = await this.waitForConnected(event, opts.conversationId, requiredCaps);
    if (!ready || !this.socket || !this.connected) return fail('NOT_CONNECTED');
    if (requiredCaps.some(cap => !this.relayCapabilities.has(cap))) {
      return fail('RELAY_UPGRADE_REQUIRED');
    }
    try {
      // Separate event: older relays must time out, never interpret this as an ordinary send.
      const ack = await this.socket.volatile.timeout(20_000).emitWithAck(event, {
        conversationId: opts.conversationId, card: opts.card,
        ...(opts.notifyOwner === undefined ? {} : { notifyOwner: opts.notifyOwner }),
        ...(event === 'sendOwnerTargetedCard' && opts.reminderKind ? { reminderKind: opts.reminderKind } : {}),
        ...(opts.chatThread ? { chatThread: opts.chatThread } : {}),
        ...(event === 'updateOwnerTargetedCard' ? { messageId: opts.messageId } : {}),
      });
      if (typeof ack?.messageId === 'string' && /^[^\s\x00-\x1f\x7f]{1,512}$/.test(ack.messageId) && !ack.error)
        return { messageId: ack.messageId };
      if (ack?.error?.code === 'RATE_LIMITED') {
        const retryAfterMs = typeof ack.error.retryAfterMs === 'number'
          && Number.isFinite(ack.error.retryAfterMs) && ack.error.retryAfterMs > 0
          ? Math.min(120_000, Math.round(ack.error.retryAfterMs)) : undefined;
        return { error: { code: 'RATE_LIMITED', message: 'Private card delivery was rate-limited.',
          ...(retryAfterMs !== undefined ? { retryAfterMs } : {}) } };
      }
      return fail(['INVALID_REQUEST', 'NO_THREAD_REF', 'FORBIDDEN', 'AUTH_UNAVAILABLE'].includes(ack?.error?.code)
        ? ack.error.code : 'DELIVERY_UNCERTAIN');
    } catch { return fail('DELIVERY_UNCERTAIN'); }
  }

  async readChannelMetadata(conversationId: string): Promise<ChannelMetadataResult> {
    if (!this.socket || !this.connected) {
      return { error: { code: 'NOT_CONNECTED', message: 'Relay is disconnected' } };
    }
    try {
      return await this.socket.timeout(20_000).emitWithAck('readChannelMetadata', {
        conversationId,
      } satisfies ReadChannelMetadataPayload);
    } catch {
      return { error: { code: 'TIMEOUT', message: 'Metadata read timed out; the relay may need an update' } };
    }
  }

  readMembers(opts: ReadMembersOpts): Promise<MembersResult> {
    if (!this.socket || !this.connected) {
      return Promise.resolve({ error: { code: 'NOT_CONNECTED', message: 'Relay is disconnected' } });
    }
    const requestId = randomUUID();
    return new Promise((resolve) => {
      const timer = setTimeout(() => {
        this.pendingMemberReads.delete(requestId);
        resolve({ error: { code: 'TIMEOUT', message: 'Member read timed out; the relay may not support it yet' } });
      }, 20_000);
      this.pendingMemberReads.set(requestId, (result) => {
        clearTimeout(timer);
        resolve(result);
      });
      this.socket!.emit('readMembers', { type: 'readMembers', requestId, ...opts } satisfies ReadMembersPayload);
    });
  }

  /**
   * Publish an ephemeral per-topic JSON snapshot to the relay's in-memory state
   * bus (`botState`). Deduplicated by serialized JSON and replayed automatically
   * on every Socket.IO reconnect; ignored harmlessly by relays that predate
   * `bot-state-v1`. Pass `null` to clear a topic.
   */
  setBotState(topic: string, data: Record<string, unknown> | null): void {
    const cleanTopic = topic.trim().toLowerCase();
    if (!/^[a-z0-9][a-z0-9._-]{0,31}$/i.test(cleanTopic) || cleanTopic === 'presence') return;
    if (data === null) {
      if (!this.botStates.delete(cleanTopic)) return;
      if (this.socket?.connected) this.emitBotState(cleanTopic, null);
      return;
    }
    let json: string;
    try {
      json = JSON.stringify(data);
    } catch {
      return;
    }
    if (this.botStates.get(cleanTopic)?.json === json) return;
    this.botStates.set(cleanTopic, { data, json });
    if (this.socket?.connected) this.emitBotState(cleanTopic, data);
  }

  private emitBotState(topic: string, data: Record<string, unknown> | null): void {
    try {
      this.socket?.emit('botState', { type: 'botState', topic, data });
    } catch (err) {
      log.warn('[relay] botState emit failed', { topic, err: (err as Error).message });
    }
  }

  /** Best-effort ack for a relay `command`. Fire-and-forget — never throws. */
  private emitCommandResult(requestId: string, ok: boolean, error?: { code: string; message: string }): void {
    try {
      this.socket?.emit('commandResult', {
        type: 'commandResult',
        requestId,
        ok,
        ...(error ? { error } : {}),
      } satisfies CommandResultPayload);
      log.info('[relay] commandResult sent', { requestId, ok });
    } catch (err) {
      log.warn('[relay] commandResult failed', { err: (err as Error).message });
    }
  }

  async connect(): Promise<void> {
    this.intentionalShutdown = false;
    const machineName = await (this.machineName ??= resolveHostingMachineName());
    let token: string;
    let tokenType: 'oidc' | 'wam-session' | undefined;
    try {
      const t = await this.opts.pkce.ensureToken();
      token = t.accessToken;
      tokenType = t.tokenType;
      this.tokenExpiresAt = typeof t.expiresAt === 'number' && Number.isFinite(t.expiresAt) ? t.expiresAt : null;
    } catch (err) {
      if (err instanceof InteractiveSignInRequired) {
        log.warn('[relay] sign-in required before connect', { reason: err.message });
        this.emit('signin-required', err.message);
        return;
      }
      throw err;
    }

    if (this.intentionalShutdown) return;
    const url = this.opts.relayUrl;
    this.relayCapabilities.clear();
    this.hasConnectedOnce = false;
    this.awaitingCapabilities = false;
    log.info('[relay] connecting', { url, botAppId: this.opts.botAppId, tokenLen: token.length });
    this.socket = io(`${url}/twin`, {
      transports: ['websocket'],
      // `version` + `caps` ride on the handshake so the relay portal can show
      // this agent's running version and feature-detect optional behaviors
      // (e.g. `caps:['update']` gates the remote Update button). Both are built
      // via buildHandshakeAuth so the token-refresh reconnect can't drop them.
      // Additive + ignored by older relays — see src/capabilities.ts.
      auth: buildHandshakeAuth({ token, tokenType, botAppId: this.opts.botAppId, machineName,
        activityStoreId: this.opts.activityStoreId }),
      reconnection: true,
      reconnectionDelay: 2000,
      reconnectionDelayMax: 30_000,
      reconnectionAttempts: Infinity,
    });
    this.opts.onSocketReady?.(this.socket);
    this.startRetryWindow();

    this.socket.on('connect', () => {
      if (this.stopIfRetryWindowExpired()) return;
      this.connected = true;
      this.hasConnectedOnce = true;
      this.awaitingCapabilities = true;
      if (this.retryWindowTimer) clearTimeout(this.retryWindowTimer);
      this.retryWindowTimer = null;
      this.retryDeadline = null;
      if (this.authRetryTimer) clearTimeout(this.authRetryTimer);
      this.authRetryTimer = null;
      this.authRetryDelayMs = 2000;
      this.lastWakeAt = null;
      log.info('[relay] connected', { socketId: this.socket?.id });
      for (const [topic, entry] of this.botStates.entries()) {
        this.emitBotState(topic, entry.data);
      }
      this.emit('connected');
      this.wakeReconnectWaiters();
    });

    const socket = this.socket;
    socket.on('disconnect', (reason) => {
      this.connected = false;
      this.awaitingCapabilities = false;
      this.relayCapabilities.clear();
      this.failMemberReads();
      log.warn('[relay] disconnected', { reason, intentional: this.intentionalShutdown });
      this.emit('disconnected', reason);
      if (reason === 'io server disconnect') this.shutdown();
      else {
        this.startRetryWindow();
        const now = this.currentTime();
        let recoveredFromWake = false;
        if (this.lastWakeAt !== null) {
          const sinceWakeMs = now - this.lastWakeAt;
          this.lastWakeAt = null;
          if (sinceWakeMs >= 0 && sinceWakeMs <= WAKE_DISCONNECT_WINDOW_MS) {
            recoveredFromWake = true;
            // Defer out of socket.io-client's Manager.onclose() so resetSocketBackoff()
            // + socket.connect() cannot run before Manager.onclose()'s trailing
            // `if (this._reconnection && !this.skipReconnect) this.reconnect()`, which
            // would otherwise leave manager._reconnecting stuck true.
            queueMicrotask(() => {
              if (this.socket === socket && !this.connected && !this.intentionalShutdown) {
                this.recoverAfterWake(this.currentTime());
              }
            });
          }
        }
        if (!recoveredFromWake && reason !== 'io client disconnect' && this.isKnownTokenExpiredOrNearExpiry(now)) {
          this.refreshExpiredTokenOnDisconnect(reason);
        }
        this.wakeReconnectWaiters();
      }
    });

    this.socket.on('connect_error', (err) => {
      if (this.stopIfRetryWindowExpired()) return;
      const msg = (err as Error).message ?? String(err);
      log.warn('[relay] connect_error', { err: msg });
      const oidc = this.socket && typeof this.socket.auth === 'object'
        && ['oidc', 'wam-session'].includes(this.socket.auth.tokenType);
      if (msg === 'OIDC_DISABLED' || msg === 'OIDC_POLICY_REJECTED' || (oidc && msg === 'MISSING_SCOPE')) {
        this.shutdown();
        this.emit('signin-required', msg === 'OIDC_DISABLED' || msg === 'MISSING_SCOPE'
          ? 'This relay does not enable WAM OIDC authentication. Use Azure CLI or contact the relay owner.'
          : 'The relay authentication policy rejected the WAM ID token. Contact the relay owner.');
        return;
      }
      if (msg === 'INVALID_TOKEN') {
        this.opts.pkce.invalidateRejectedToken?.();
        this.scheduleAuthRefresh();
      } else if (msg !== 'AUTH_UNAVAILABLE' && msg !== 'AUTH_POLICY_CHANGED' && !this.socket?.active) {
        // Other namespace rejections are terminal; transport failures retain Socket.IO's retry loop.
        this.shutdown();
        if (msg === 'NOT_OWNER') {
          this.opts.pkce.invalidateRejectedToken?.();
          this.emit('signin-required', msg);
        } else this.emit('kicked', msg);
      }
    });

    // socket.io reconnect lifecycle. Helps tell apart "App Service cold-start"
    // from "we're giving up". Manager events fire alongside connect/connect_error.
    const mgr = this.socket.io;
    mgr.on('reconnect_attempt', (n: number) => {
      if (this.stopIfRetryWindowExpired()) return;
      log.info('[relay] reconnect_attempt', { n });
    });
    mgr.on('reconnect', (n: number) => {
      log.info('[relay] reconnect_succeeded', { afterAttempts: n });
    });
    mgr.on('reconnect_error', (err: Error) => {
      log.warn('[relay] reconnect_error', { err: err.message });
    });
    mgr.on('reconnect_failed', () => {
      log.error('[relay] reconnect_failed — giving up', {});
    });
    mgr.on('ping', () => {
      // engine.io heartbeat from server. Logged at debug level via info-with-tag
      // (we want it in the file so we can prove "server is alive" during silent stalls).
      log.info('[relay] engineio_ping', {});
    });

    // Older clients ignore this event instead of rendering a public card-action result.
    this.socket.on('ownerTargetedCardAction', (a: ActivityEvent) => this.emit('ownerTargetedCardAction', a));
    const activitySocket = this.socket;
    activitySocket.on('activity', (a: ActivityEvent, ack?: (result: { ok: boolean }) => void) => {
      const act = a.activity as { type?: string; id?: string } | undefined;
      log.info('[relay] activity_in', { id: a.id, type: act?.type, activityId: act?.id });
      const connection = activitySocket.id;
      this.emit('activity', a, typeof ack === 'function' ? (result: { ok: boolean }) => {
        if (activitySocket.connected && activitySocket.id === connection) ack(result);
      } : undefined);
    });

    this.socket.on('peerMessage', (
      message: PeerMessageEvent,
      acknowledge: (result: { ok: boolean; error?: string }) => void,
    ) => {
      log.info('[relay] peer_message_in', {
        messageId: message?.messageId,
        peerMessageId: message?.messageId,
        requestId: message?.requestId ?? message?.messageId,
        correlationId: message?.contextId,
        replyTo: message?.replyTo,
        senderBotId: message?.senderBotId,
        targetBotId: message?.targetBotId,
        conversationId: message?.conversationId,
        event: 'peer.runtime.socket.received',
        backendState: 'received',
      });
      this.emit('peerMessage', message, acknowledge);
    });

    this.socket.on('peerTask', (
      task: PeerTaskEvent,
      acknowledge: (result: { ok: boolean; error?: string }) => void,
    ) => {
      log.info('[relay] peer_task_in', {
        event: 'peer.task.socket.received',
        taskId: task?.taskId,
        centralTaskId: task?.centralTaskId,
        messageId: task?.messageId,
        requestId: task?.requestId,
        correlationId: task?.contextId,
        senderBotId: task?.senderBotId,
        targetBotId: task?.targetBotId,
        conversationId: task?.conversationId,
      });
      this.emit('peerTask', task, acknowledge);
    });

    this.socket.on('peerTaskProbe', (
      input: { taskId?: unknown },
      acknowledge: (result: { known: boolean }) => void,
    ) => {
      this.emit('peerTaskProbe', input, acknowledge);
    });

    this.socket.on('peerTaskCancel', (
      input: { taskId?: unknown; conversationId?: unknown },
      acknowledge: (result: { stopped: boolean; reason?: string }) => void,
    ) => {
      this.emit('peerTaskCancel', input, acknowledge);
    });

    this.socket.on('peerDeliveryAccepted', (raw: unknown) => {
      if (!raw || typeof raw !== 'object') return;
      const obj = raw as Record<string, unknown>;
      const messageId = typeof obj.messageId === 'string' ? obj.messageId : '';
      const conversationId = typeof obj.conversationId === 'string' ? obj.conversationId : '';
      const rawAccepted = Array.isArray(obj.accepted) ? obj.accepted : [];
      const accepted: PeerDeliveryAcceptedItem[] = [];
      for (const item of rawAccepted) {
        if (!item || typeof item !== 'object') continue;
        const a = item as Record<string, unknown>;
        if (
          typeof a.targetBotId !== 'string' || !a.targetBotId
          || typeof a.peerRequestId !== 'string' || !a.peerRequestId
          || typeof a.peerMessageId !== 'string' || !a.peerMessageId
          || typeof a.contextId !== 'string' || !a.contextId
        ) continue;
        accepted.push({
          targetBotId: a.targetBotId,
          peerRequestId: a.peerRequestId,
          peerMessageId: a.peerMessageId,
          contextId: a.contextId,
        });
      }
      if (!messageId || !conversationId || !accepted.length) return;
      const payload: PeerDeliveryAcceptedEvent = {
        type: 'peerDeliveryAccepted',
        requestId: typeof obj.requestId === 'string' ? obj.requestId : '',
        clientMessageId: typeof obj.clientMessageId === 'string' ? obj.clientMessageId : '',
        messageId,
        conversationId,
        accepted,
      };
      log.info('[relay] peer delivery accepted after Teams post', {
        event: 'peer.outbound.delivery.accepted',
        requestId: payload.requestId,
        clientMessageId: payload.clientMessageId,
        messageId: payload.messageId,
        conversationId: payload.conversationId,
        targetBotIds: payload.accepted.map((a) => a.targetBotId),
        peerMessageIds: payload.accepted.map((a) => a.peerMessageId),
        displayState: 'posted',
        backendState: 'accepted',
      });
      this.emit('peerDeliveryAccepted', payload);
    });

    this.socket.on('peerDeliveryFailed', (raw: unknown) => {
      if (!raw || typeof raw !== 'object') return;
      const obj = raw as Record<string, unknown>;
      const messageId = typeof obj.messageId === 'string' ? obj.messageId : '';
      const conversationId = typeof obj.conversationId === 'string' ? obj.conversationId : '';
      const rawFailures = Array.isArray(obj.failures) ? obj.failures : [];
      const failures: PeerDeliveryFailureItem[] = [];
      for (const item of rawFailures) {
        if (!item || typeof item !== 'object') continue;
        const f = item as Record<string, unknown>;
        if (typeof f.targetBotId !== 'string' || !f.targetBotId) continue;
        failures.push({
          targetBotId: f.targetBotId,
          peerRequestId: typeof f.peerRequestId === 'string' ? f.peerRequestId : '',
          code: typeof f.code === 'string' ? f.code : 'SEND_FAILED',
          message: typeof f.message === 'string' ? f.message : 'Peer delivery failed',
        });
      }
      if (!messageId || !conversationId || !failures.length) return;
      const payload: PeerDeliveryFailedEvent = {
        type: 'peerDeliveryFailed',
        requestId: typeof obj.requestId === 'string' ? obj.requestId : '',
        clientMessageId: typeof obj.clientMessageId === 'string' ? obj.clientMessageId : '',
        messageId,
        conversationId,
        reason: obj.reason === 'rate-limited' ? 'rate-limited' : 'failed',
        failures,
        acceptedTargetBotIds: Array.isArray(obj.acceptedTargetBotIds)
          ? obj.acceptedTargetBotIds.filter((id): id is string => typeof id === 'string' && id.length > 0)
          : [],
      };
      log.error('[relay] peer delivery failed after Teams post', {
        event: 'peer.outbound.delivery.failed',
        requestId: payload.requestId,
        clientMessageId: payload.clientMessageId,
        messageId: payload.messageId,
        conversationId: payload.conversationId,
        reason: payload.reason,
        targetBotIds: payload.failures.map((f) => f.targetBotId),
        acceptedTargetBotIds: payload.acceptedTargetBotIds,
        failures: payload.failures,
        displayState: 'posted',
        backendState: payload.reason === 'rate-limited' ? 'rate-limited' : 'failed',
      });
      this.emit('peerDeliveryFailed', payload);
    });

    this.socket.on('kick', (k: { reason: string }) => {
      log.warn('[relay] kicked', { reason: k.reason });
      this.shutdown();
      this.emit('kicked', k.reason);
      if (k.reason === 'INVALID_TOKEN' || k.reason === 'NOT_OWNER') {
        this.opts.pkce.invalidateRejectedToken?.();
        this.emit('signin-required', k.reason);
      }
    });

    this.socket.on('pong', () => {
      log.info('[relay] app_pong', {});
    });

    // Out-of-band control command from the relay (portal "Update" button). Only
    // `update` is understood; anything else is acked with an error and dropped.
    // We ack receipt BEFORE emitting the event, because the handler wired to it
    // (server.ts onCommand) runs `twin update` + restart, which tears this
    // socket down — a post-hand-off ack would never leave the process.
    this.socket.on('command', (c: { type?: string; requestId?: string; command?: string }) => {
      const requestId = typeof c?.requestId === 'string' ? c.requestId : '';
      const command = c?.command;
      log.info('[relay] command_in', { requestId, command: String(command) });
      if (command !== 'update') {
        log.warn('[relay] command unrecognized — ignoring', { command: String(command) });
        this.emitCommandResult(requestId, false, { code: 'UNKNOWN_COMMAND', message: `unknown command: ${String(command)}` });
        return;
      }
      this.emitCommandResult(requestId, true);
      this.emit('command', { requestId, command });
    });

    this.socket.on('relayCapabilities', (caps: unknown) => {
      const list = Array.isArray(caps) ? caps.filter((cap): cap is string => typeof cap === 'string') : [];
      this.relayCapabilities = new Set(list);
      this.awaitingCapabilities = false;
      log.info('[relay] capabilities received', { caps: list });
      this.emit('relayCapabilities', list);
      this.wakeReconnectWaiters();
    });

    this.socket.on('botProfile', (raw: unknown) => {
      if (!raw || typeof raw !== 'object') return;
      const obj = raw as {
        displayName?: unknown;
        iconColorBase64?: unknown;
        teamsAppVersion?: unknown;
        teamsAppUpdateReason?: unknown;
        updatedAt?: unknown;
      };
      const displayName = typeof obj.displayName === 'string' ? obj.displayName.trim() : '';
      if (!displayName || displayName.length > 30 || /[\u0000-\u001f\u007f]/.test(displayName)) {
        log.warn('[relay] botProfile ignored: invalid displayName', {});
        return;
      }
      let iconColor: Buffer | undefined;
      if (typeof obj.iconColorBase64 === 'string' && obj.iconColorBase64.length > 0 && obj.iconColorBase64.length <= 100_000) {
        const decoded = Buffer.from(obj.iconColorBase64, 'base64');
        const pngSig = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
        if (decoded.length >= 24 && decoded.length <= 65_536 && decoded.subarray(0, 8).equals(pngSig)) {
          iconColor = decoded;
        }
      }
      const teamsAppVersion = typeof obj.teamsAppVersion === 'string' && /^\d+\.\d+\.\d+$/.test(obj.teamsAppVersion.trim())
        ? obj.teamsAppVersion.trim()
        : undefined;
      const teamsAppUpdateReason = obj.teamsAppUpdateReason === 'branding' || obj.teamsAppUpdateReason === 'manifest'
        ? obj.teamsAppUpdateReason
        : undefined;
      const updatedAt = typeof obj.updatedAt === 'number' && Number.isFinite(obj.updatedAt) ? obj.updatedAt : undefined;
      this.emit('botProfile', {
        displayName,
        ...(iconColor ? { iconColor } : {}),
        ...(teamsAppVersion ? { teamsAppVersion } : {}),
        ...(teamsAppUpdateReason ? { teamsAppUpdateReason } : {}),
        ...(updatedAt !== undefined ? { updatedAt } : {}),
      });
    });

    this.socket.on('sendResult', (r: { requestId: string } & SendResult) => {
      const cb = this.pendingSends.get(r.requestId);
      if (cb) {
        this.pendingSends.delete(r.requestId);
        cb({ messageId: r.messageId, error: r.error,
          ...(r.upstreamStatus === undefined ? {} : { upstreamStatus: r.upstreamStatus }) });
      } else {
        const messageId = typeof r?.messageId === 'string' && r.messageId ? r.messageId : undefined;
        const errCode = typeof r?.error?.code === 'string' && r.error.code ? r.error.code : undefined;
        log.warn('[relay] sendResult for unknown requestId', {
          requestId: r?.requestId,
          ...(messageId ? { messageId } : {}),
          ...(errCode ? { errCode } : {}),
        });
      }
    });

    this.socket.on('membersResult', (result: { requestId: string } & MembersResult) => {
      const callback = this.pendingMemberReads.get(result?.requestId);
      if (!callback) return;
      this.pendingMemberReads.delete(result.requestId);
      callback(result);
    });

    // Periodic ping for liveness.
    this.pingInterval = setInterval(() => {
      if (this.socket?.connected) {
        this.socket.emit('ping', { type: 'ping', ts: Date.now() } satisfies PingPayload);
      }
    }, 30_000);
    this.socket.on('disconnect', () => {
      if (this.pingInterval) clearInterval(this.pingInterval);
      this.pingInterval = null;
    });
  }

  private startRetryWindow(): void {
    if (!this.socket || this.intentionalShutdown || this.retryDeadline !== null) return;
    this.retryDeadline = this.currentTime() + MAX_RETRY_WINDOW_MS;
    this.retryWindowTimer = setTimeout(() => this.expireRetryWindow(), MAX_RETRY_WINDOW_MS);
    this.retryWindowTimer.unref();
  }

  private stopIfRetryWindowExpired(): boolean {
    if (this.retryDeadline === null || this.currentTime() < this.retryDeadline) return false;
    this.expireRetryWindow();
    return true;
  }

  private expireRetryWindow(): void {
    const reason = 'Automatic reconnect stopped after 72 hours; reconnect manually';
    log.error('[relay] retry window expired', { reason });
    this.shutdown();
    this.emit('disconnected', reason);
  }

  /**
   * React to an OS sleep/hibernation wake jump: reset reconnect backoff and
   * proactively refresh an expired or near-expiry Relay token so reconnect does
   * not stall on Socket.IO's exponential backoff or eat an `INVALID_TOKEN` kick.
   * When still appearing connected (possible half-open socket), probe liveness
   * without tearing down a healthy connection and arm fast recovery if the
   * socket drops shortly after wake.
   */
  handleSystemWake(jumpMs?: number): void {
    if (this.intentionalShutdown || !this.socket) return;
    if (this.stopIfRetryWindowExpired()) return;
    const now = this.currentTime();
    this.lastWakeAt = now;
    if (this.connected) {
      log.info('[relay] system wake observed while connected; probing liveness', {
        ...(jumpMs === undefined ? {} : { jumpMs: Math.round(jumpMs) }),
      });
      if (this.socket.connected) {
        this.socket.emit('ping', { type: 'ping', ts: now } satisfies PingPayload);
      }
      return;
    }
    this.recoverAfterWake(now, jumpMs);
  }

  private isTokenExpiredOrNearExpiry(now: number): boolean {
    return this.tokenExpiresAt === null || now >= this.tokenExpiresAt - PROACTIVE_TOKEN_REFRESH_BUFFER_MS;
  }

  private isKnownTokenExpiredOrNearExpiry(now: number): boolean {
    return this.tokenExpiresAt !== null && now >= this.tokenExpiresAt - PROACTIVE_TOKEN_REFRESH_BUFFER_MS;
  }

  private refreshExpiredTokenOnDisconnect(reason: string): void {
    if (this.intentionalShutdown || !this.socket || this.connected || this.stopIfRetryWindowExpired()) return;
    const socket = this.socket;
    if (this.authRetryTimer) {
      clearTimeout(this.authRetryTimer);
      this.authRetryTimer = null;
    }
    log.info('[relay] proactive token refresh on disconnect', {
      reason,
      refreshing: this.refreshingSocket === socket,
    });
    this.resetSocketBackoff(socket);
    if (this.refreshingSocket === socket) return;
    this.opts.pkce.invalidateRejectedToken?.();
    void this.refreshTokenForNextAttempt();
  }

  private resetSocketBackoff(socket: Socket): void {
    // Calling disconnect() on a non-connected socket cancels pending Socket.IO
    // reconnect/opening timers, resets Manager.backoff, and clears _reconnecting
    // without emitting 'disconnect' or removing listeners.
    if (!socket.connected && typeof socket.disconnect === 'function') {
      socket.disconnect();
    }
  }

  private recoverAfterWake(now: number, jumpMs?: number): void {
    this.lastWakeAt = null;
    if (this.intentionalShutdown || !this.socket || this.connected || this.stopIfRetryWindowExpired()) return;
    const socket = this.socket;
    this.authRetryDelayMs = 2000;
    if (this.authRetryTimer) {
      clearTimeout(this.authRetryTimer);
      this.authRetryTimer = null;
    }
    const needsTokenRefresh = this.isTokenExpiredOrNearExpiry(now);
    log.info('[relay] system wake recovery', {
      ...(jumpMs === undefined ? {} : { jumpMs: Math.round(jumpMs) }),
      needsTokenRefresh,
      refreshing: this.refreshingSocket === socket,
    });
    this.resetSocketBackoff(socket);
    if (this.refreshingSocket === socket) return;
    if (needsTokenRefresh) {
      this.opts.pkce.invalidateRejectedToken?.();
      void this.refreshTokenForNextAttempt();
      return;
    }
    socket.connect();
  }

  private scheduleAuthRefresh(): void {
    if (this.stopIfRetryWindowExpired()) return;
    const socket = this.socket;
    if (!socket || this.intentionalShutdown || this.connected
      || this.authRetryTimer || this.refreshingSocket === socket) return;
    const delayMs = Math.min(30_000, Math.round(this.authRetryDelayMs * (1 + Math.random() * 0.5)));
    this.authRetryDelayMs = Math.min(30_000, this.authRetryDelayMs * 2);
    log.info('[relay] auth retry scheduled', { delayMs });
    this.authRetryTimer = setTimeout(() => {
      this.authRetryTimer = null;
      void this.refreshTokenForNextAttempt();
    }, delayMs);
    this.authRetryTimer.unref();
  }

  /** Refresh AAD access token and update socket.auth for next reconnect attempt. */
  private async refreshTokenForNextAttempt(): Promise<void> {
    if (this.stopIfRetryWindowExpired()) return;
    const socket = this.socket;
    if (!socket || this.intentionalShutdown || this.connected || this.refreshingSocket === socket) return;
    this.refreshingSocket = socket;
    let retry = false;
    try {
      const t = await this.opts.pkce.ensureToken();
      const machineName = await this.machineName;
      if (this.socket === socket && !this.intentionalShutdown && !this.connected && !this.stopIfRetryWindowExpired()) {
        this.tokenExpiresAt = typeof t.expiresAt === 'number' && Number.isFinite(t.expiresAt) ? t.expiresAt : null;
        // Rebuild via buildHandshakeAuth so `caps` (and `version`) are ALWAYS
        // re-sent — omitting them here is exactly what silently dropped the
        // agent's Update capability after a relay restart.
        socket.auth = buildHandshakeAuth({
          token: t.accessToken,
          activityStoreId: this.opts.activityStoreId,
          tokenType: t.tokenType,
          botAppId: this.opts.botAppId,
          machineName: machineName ?? undefined,
        });
        // BUG-fix 2026-06-01: socket.io does NOT auto-retry a namespace-level
        // auth rejection (`io.use(...next(new Error('INVALID_TOKEN')))`) once
        // the underlying engine.io transport has settled — the manager's
        // reconnect loop only fires on transport-level disconnects. Without
        // an explicit .connect() here, the agent observes connect_error
        // INVALID_TOKEN, refreshes the token (silently — auth is updated on
        // the socket object), then sits idle forever because nothing kicks
        // the next attempt. Symptom: after a relay restart, both local agents
        // stayed offline until /api/reconnect was POSTed.
        if ((socket.io as { _reconnecting?: boolean } | undefined)?._reconnecting) {
          this.resetSocketBackoff(socket);
        }
        log.info('[relay] auth refreshed; forcing reconnect', {
          tokenLen: t.accessToken.length,
        });
        socket.connect();
      }
    } catch (err) {
      if (this.socket !== socket || this.intentionalShutdown || this.connected || this.stopIfRetryWindowExpired()) return;
      if (err instanceof InteractiveSignInRequired) {
        log.warn('[relay] sign-in required during reconnect; stopping', { reason: err.message });
        this.shutdown();
        this.emit('signin-required', err.message);
      } else {
        log.warn('[relay] refresh failed during reconnect; retrying', {
          err: err instanceof Error ? err.message : String(err),
        });
        retry = true;
      }
    } finally {
      if (this.refreshingSocket === socket) this.refreshingSocket = null;
      if (retry) this.scheduleAuthRefresh();
    }
  }

  shutdown(): void {
    log.info('[relay] shutdown() called', { wasConnected: this.connected, hadSocket: !!this.socket });
    this.intentionalShutdown = true;
    if (this.retryWindowTimer) clearTimeout(this.retryWindowTimer);
    this.retryWindowTimer = null;
    this.retryDeadline = null;
    if (this.authRetryTimer) clearTimeout(this.authRetryTimer);
    this.authRetryTimer = null;
    this.tokenExpiresAt = null;
    this.lastWakeAt = null;
    if (this.pingInterval) clearInterval(this.pingInterval);
    this.pingInterval = null;
    this.failMemberReads();
    this.hasConnectedOnce = false;
    this.awaitingCapabilities = false;
    this.relayCapabilities.clear();
    if (this.socket) {
      this.socket.removeAllListeners();
      this.socket.disconnect();
      this.socket = null;
    }
    this.connected = false;
    this.wakeReconnectWaiters();
  }

  async listPeers(conversationId: string, includePresence = false): Promise<PeerResult> {
    return this.peerAck('listPeers', { conversationId, includePresence } satisfies ListPeersRequest);
  }

  async getPeerNetworkEligibility(): Promise<PeerResult> {
    return this.peerAck('getPeerNetworkEligibility', {});
  }

  async sendPeerMessage(input: SendPeerMessageRequest): Promise<PeerResult> {
    return this.peerAck('sendPeerMessage', input);
  }

  async startPeerTask(input: StartPeerTaskRequest): Promise<PeerResult> {
    return this.peerAck('startPeerTask', input);
  }

  async getPeerTask(taskId: string, conversationId: string): Promise<PeerResult> {
    return this.peerAck('getPeerTask', { taskId, conversationId } satisfies GetPeerTaskRequest);
  }

  async listPeerTasks(input: ListPeerTasksRequest): Promise<PeerResult> {
    return this.peerAck('listPeerTasks', input);
  }

  async cancelPeerTask(taskId: string, conversationId: string): Promise<PeerResult> {
    return this.peerAck('cancelPeerTask', { taskId, conversationId } satisfies CancelPeerTaskRequest);
  }

  async updatePeerTask(input: PeerTaskUpdateRequest): Promise<PeerResult> {
    return this.peerAck('peerTaskUpdate', input);
  }

  private async peerAck(event: string, input: object): Promise<PeerResult> {
    if (!this.socket || !this.connected) {
      return { ok: false, error: { code: 'NOT_CONNECTED', message: 'Relay is disconnected' } };
    }
    try {
      return await this.socket.timeout(30_000).emitWithAck(event, input) as PeerResult;
    } catch {
      return { ok: false, error: { code: 'TIMEOUT', message: `${event} timed out` } };
    }
  }

  private failMemberReads(): void {
    for (const callback of this.pendingMemberReads.values()) {
      callback({ error: { code: 'NOT_CONNECTED', message: 'Relay disconnected during member read' } });
    }
    this.pendingMemberReads.clear();
  }

  private waitForWake(ms: number): Promise<void> {
    return new Promise<void>((resolve) => {
      let done = false;
      const finish = () => {
        if (done) return;
        done = true;
        clearTimeout(timer);
        this.reconnectWaiters.delete(finish);
        resolve();
      };
      const timer = setTimeout(finish, ms);
      this.reconnectWaiters.add(finish);
    });
  }

  private wakeReconnectWaiters(): void {
    const waiters = [...this.reconnectWaiters];
    this.reconnectWaiters.clear();
    for (const wake of waiters) wake();
  }

  private async waitForConnected(
    op: 'send' | 'update' | 'delete' | 'sendOwnerTargetedCard' | 'updateOwnerTargetedCard' | 'deleteOwnerTargetedCard' | 'capabilities',
    conv: string,
    requiredCaps?: readonly string[],
  ): Promise<boolean> {
    const caps = requiredCaps?.length ? requiredCaps : undefined;
    const capsSettled = () => !caps || !this.awaitingCapabilities || caps.every(c => this.relayCapabilities.has(c));
    if (this.socket && this.connected && capsSettled()) return true;
    if (!(this.socket && this.connected) && (!this.hasConnectedOnce || !this.isReconnecting())) return false;
    const startedAt = this.currentTime();
    const deadline = startedAt + RECONNECT_SEND_WAIT_MS;
    const wasConnected = !!(this.socket && this.connected);
    log.info(wasConnected ? `[relay] ${op} waiting for capabilities` : `[relay] ${op} waiting for reconnect`, {
      conv: shortConv(conv),
      waitMs: wasConnected ? CAPABILITIES_SETTLE_WAIT_MS : RECONNECT_SEND_WAIT_MS,
    });
    let capDeadline: number | null = null;
    while (true) {
      if (this.socket && this.connected) {
        if (capsSettled()) {
          log.info(wasConnected ? `[relay] ${op} resumed after capabilities` : `[relay] ${op} resumed after reconnect`, {
            conv: shortConv(conv),
            waitedMs: Math.max(0, this.currentTime() - startedAt),
          });
          return true;
        }
        capDeadline ??= Math.min(deadline, this.currentTime() + CAPABILITIES_SETTLE_WAIT_MS);
        const capRemaining = capDeadline - this.currentTime();
        if (capRemaining <= 0) return true;
        await this.waitForWake(capRemaining);
        continue;
      }
      capDeadline = null;
      if (!this.hasConnectedOnce || !this.isReconnecting()) return false;
      const remaining = deadline - this.currentTime();
      if (remaining <= 0) return false;
      await this.waitForWake(remaining);
    }
  }

  /**
   * Send an outbound activity (the agent's reply). Resolves with the
   * sendResult from the relay (success or error). Times out at 30s.
   */
  async send(opts: SendOpts): Promise<SendResult> {
    const act = opts.activity as { type?: string; text?: string } | undefined;
    const isTyping = act?.type === 'typing';
    const requiredCaps = opts.chatThread !== undefined ? ['chat-threads-v1'] : undefined;
    const ready = isTyping
      ? !!(this.socket && this.connected)
      : await this.waitForConnected('send', opts.conversationId, requiredCaps);
    if (!ready || !this.socket || !this.connected) {
      log.warn('[relay] send rejected — not connected', {
        conv: shortConv(opts.conversationId),
        hadSocket: !!this.socket,
        connected: this.connected,
      });
      return { error: { code: 'NOT_CONNECTED', message: 'relay not connected' } };
    }
    if (opts.chatThread !== undefined && !this.relayCapabilities.has('chat-threads-v1')) {
      return { error: {
        code: 'RELAY_UPGRADE_REQUIRED', message: 'Relay does not advertise chat-threads-v1; upgrade Relay before sending chat threads',
      } };
    }
    const requestId = randomUUID();
    const startedAt = Date.now();
    log.info('[relay] send', {
      requestId,
      conv: shortConv(opts.conversationId),
      activityType: act?.type,
      textLen: act?.text?.length ?? 0,
    });
    return new Promise<SendResult>((resolveSend) => {
      const t = setTimeout(() => {
        this.pendingSends.delete(requestId);
        log.warn('[relay] send timeout', { requestId, elapsedMs: Date.now() - startedAt });
        resolveSend({ error: { code: 'TIMEOUT', message: 'no sendResult within 30s' } });
      }, 30_000);
      this.pendingSends.set(requestId, (r) => {
        clearTimeout(t);
        log.info('[relay] send result', {
          requestId,
          elapsedMs: Date.now() - startedAt,
          messageId: r.messageId,
          errCode: r.error?.code,
          errMessage: r.error?.message,
        });
        resolveSend(r);
      });
      this.socket!.emit('sendActivity', {
        type: 'sendActivity',
        requestId,
        clientMessageId: opts.clientMessageId,
        ...(opts.peerReplyTo === undefined ? {} : { peerReplyTo: opts.peerReplyTo }),
        conversationId: opts.conversationId,
        serviceUrl: opts.serviceUrl,
        tenantId: opts.tenantId,
        recipient: opts.recipient,
        conversationName: opts.conversationName,
        ...(opts.chatThread === undefined ? {} : { chatThread: opts.chatThread }),
        activity: opts.activity,
      } satisfies SendActivityPayload);
    });
  }

  /** Update a previously-posted activity (Teams edit). */
  async update(opts: UpdateOpts): Promise<SendResult> {
    const requiredCaps = opts.chatThread !== undefined ? ['chat-threads-v1'] : undefined;
    const ready = await this.waitForConnected('update', opts.conversationId, requiredCaps);
    if (!ready || !this.socket || !this.connected) {
      log.warn('[relay] update rejected — not connected', {
        conv: shortConv(opts.conversationId),
        messageId: opts.messageId,
        hadSocket: !!this.socket,
        connected: this.connected,
      });
      return { error: { code: 'NOT_CONNECTED', message: 'relay not connected' } };
    }
    if (opts.chatThread !== undefined && !this.relayCapabilities.has('chat-threads-v1')) {
      return { error: {
        code: 'RELAY_UPGRADE_REQUIRED', message: 'Relay does not advertise chat-threads-v1; upgrade Relay before editing chat threads',
      } };
    }
    const requestId = randomUUID();
    const startedAt = Date.now();
    log.info('[relay] update', {
      requestId,
      conv: shortConv(opts.conversationId),
      messageId: opts.messageId,
    });
    return new Promise<SendResult>((resolveSend) => {
      const t = setTimeout(() => {
        this.pendingSends.delete(requestId);
        log.warn('[relay] update timeout', { requestId, elapsedMs: Date.now() - startedAt });
        resolveSend({ error: { code: 'TIMEOUT', message: 'no sendResult within 30s' } });
      }, 30_000);
      this.pendingSends.set(requestId, (r) => {
        clearTimeout(t);
        log.info('[relay] update result', {
          requestId,
          elapsedMs: Date.now() - startedAt,
          messageId: r.messageId,
          errCode: r.error?.code,
        });
        resolveSend(r);
      });
      this.socket!.emit('updateActivity', {
        type: 'updateActivity',
        requestId,
        conversationId: opts.conversationId,
        messageId: opts.messageId,
        serviceUrl: opts.serviceUrl,
        tenantId: opts.tenantId,
        conversationName: opts.conversationName,
        ...(opts.chatThread === undefined ? {} : { chatThread: opts.chatThread }),
        activity: opts.activity,
      } satisfies UpdateActivityPayload);
    });
  }

  /**
   * Delete a previously posted activity in Teams (the bot's own message).
   * Resolves with the (echoed) messageId on success, or an error. Times out
   * at 30s, mirroring send()/update().
   */
  async deleteActivity(opts: DeleteOpts): Promise<SendResult> {
    const requiredCaps = opts.chatThread !== undefined ? ['chat-threads-v1'] : undefined;
    const ready = await this.waitForConnected('delete', opts.conversationId, requiredCaps);
    if (!ready || !this.socket || !this.connected) {
      log.warn('[relay] delete rejected — not connected', {
        conv: shortConv(opts.conversationId),
        messageId: opts.messageId,
        hadSocket: !!this.socket,
        connected: this.connected,
      });
      return { error: { code: 'NOT_CONNECTED', message: 'relay not connected' } };
    }
    if (opts.chatThread !== undefined && !this.relayCapabilities.has('chat-threads-v1')) {
      return { error: {
        code: 'RELAY_UPGRADE_REQUIRED', message: 'Relay does not advertise chat-threads-v1; upgrade Relay before deleting chat threads',
      } };
    }
    const requestId = randomUUID();
    const startedAt = Date.now();
    log.info('[relay] delete', {
      requestId,
      conv: shortConv(opts.conversationId),
      messageId: opts.messageId,
    });
    return new Promise<SendResult>((resolveSend) => {
      const t = setTimeout(() => {
        this.pendingSends.delete(requestId);
        log.warn('[relay] delete timeout', { requestId, elapsedMs: Date.now() - startedAt });
        resolveSend({ error: { code: 'TIMEOUT', message: 'no sendResult within 30s' } });
      }, 30_000);
      this.pendingSends.set(requestId, (r) => {
        clearTimeout(t);
        log.info('[relay] delete result', {
          requestId,
          elapsedMs: Date.now() - startedAt,
          messageId: r.messageId,
          errCode: r.error?.code,
        });
        resolveSend(r);
      });
      this.socket!.emit('deleteActivity', {
        type: 'deleteActivity',
        requestId,
        conversationId: opts.conversationId,
        messageId: opts.messageId,
        serviceUrl: opts.serviceUrl,
        tenantId: opts.tenantId,
        conversationName: opts.conversationName,
        ...(opts.chatThread === undefined ? {} : { chatThread: opts.chatThread }),
      } satisfies DeleteActivityPayload);
    });
  }

  /**
   * Add or remove an emoji reaction on a Teams activity (the reaction-ack
   * feature). Only the relay holds the bot's app-only identity, so it performs
   * the raw Bot Connector v3 reactions call; this just ships the instruction
   * ({conversationId, activityId, reactionType, op}) over the same socket the
   * send/update/delete ops use. Resolves with the (echoed) activityId on
   * success, or an error. Times out at 30s, mirroring send()/update()/delete().
   */
  react(opts: ReactOpts): Promise<SendResult> {
    if (!this.socket || !this.connected) {
      log.warn('[relay] react rejected — not connected', {
        conv: shortConv(opts.conversationId),
        activityId: opts.activityId,
        hadSocket: !!this.socket,
        connected: this.connected,
      });
      return Promise.resolve({ error: { code: 'NOT_CONNECTED', message: 'relay not connected' } });
    }
    const requestId = randomUUID();
    const startedAt = Date.now();
    const op = opts.op === 'remove' ? 'remove' : 'add';
    log.info('[relay] react', {
      requestId,
      conv: shortConv(opts.conversationId),
      activityId: opts.activityId,
      type: opts.reactionType,
      op,
    });
    return new Promise<SendResult>((resolveSend) => {
      const t = setTimeout(() => {
        this.pendingSends.delete(requestId);
        log.warn('[relay] react timeout', { requestId, elapsedMs: Date.now() - startedAt });
        resolveSend({ error: { code: 'TIMEOUT', message: 'no sendResult within 30s' } });
      }, 30_000);
      this.pendingSends.set(requestId, (r) => {
        clearTimeout(t);
        log.info('[relay] react result', {
          requestId,
          elapsedMs: Date.now() - startedAt,
          messageId: r.messageId,
          errCode: r.error?.code,
        });
        resolveSend(r);
      });
      this.socket!.emit('reactActivity', {
        type: 'reactActivity',
        requestId,
        conversationId: opts.conversationId,
        activityId: opts.activityId,
        reactionType: opts.reactionType,
        op,
        serviceUrl: opts.serviceUrl,
        tenantId: opts.tenantId,
        conversationName: opts.conversationName,
      } satisfies ReactActivityPayload);
    });
  }
}

/** Truncate a conversation id for tidy log lines without leaking PII. */
function shortConv(id: string | undefined): string {
  if (!id) return '<none>';
  return id.length > 30 ? id.slice(0, 28) + '..' : id;
}
