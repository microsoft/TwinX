// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Adapter that exposes twin-main's `RelayClient` API surface on top of
// `relay/client.ts` (the shared-agent's per-bot socket.io client).
//
// Why an adapter:
// - twin-main's business callers consume the narrow `MessageOutput` /
//   `ReactionOutput` seams (`sendActivity`, `updateActivity`, `deleteActivity`,
//   `sendTyping`, `reactActivity`), plus `onActivity(callback)` and
//   `start()/stop()` lifecycle.
// - The shared-relay client exposes `send/update/deleteActivity/react`
//   returning `SendOperationResult`, an EventEmitter `.on('activity', cb)`,
//   and `connect()/shutdown()`.
//
// The adapter acknowledges negotiated activities only after local admission.

import type { ActivityReceipts } from './repo/activity-receipts.js';
import type {
  DeleteActivityRequest,
  MessageOutput,
  MessageOutputResult,
  ReactActivityRequest,
  ReactionOutput,
  SendActivityRequest,
  SendTypingRequest,
  UpdateActivityRequest,
} from './message-output.js';
import type {
  ListPeerTasksRequest,
  PeerDeliveryAcceptedEvent,
  PeerDeliveryAcceptedItem,
  PeerDeliveryFailedEvent,
  PeerDeliveryFailureItem,
  PeerMessageEvent,
  PeerResult,
  PeerTaskEvent,
  PeerTaskUpdateRequest,
  PeerTransport,
  SendPeerMessageRequest,
  StartPeerTaskRequest,
} from './peer-transport.js';
export type {
  PeerDeliveryAcceptedEvent,
  PeerDeliveryAcceptedItem,
  PeerDeliveryFailedEvent,
  PeerDeliveryFailureItem,
  PeerTransport,
} from './peer-transport.js';
import {
  RelayClient as SharedRelayClient,
  type ActivityEvent,
  type BotProfileEvent,
  type CommandEvent,
  type OwnerTargetedCardOpts,
  type ReadMembersOpts,
  type MembersResult,
} from './relay/client.js';
export type { BotProfileEvent, OwnerTargetedCardOpts } from './relay/client.js';
import { type TokenSource } from './auth/az-cli-source.js';
import { isPersonalChatScopeId } from './repo/conversations.js';

function requireDeliveryConversation(id: string): void {
  if (isPersonalChatScopeId(id)) throw new Error('Chat settings are not a Teams delivery address; select a session.');
}

/** twin-main shape — keep names + types identical for the orchestrator. */
export interface ActivityPayload {
  workspaceWikiPublicSource?: true;
  type: 'activity';
  id: string;
  receivedAt: string;
  activity: {
    id?: string;
    type?: string;
    text?: string;
    serviceUrl?: string;
    channelId?: string;
    conversation?: { id?: string; tenantId?: string; conversationType?: string; name?: string };
    // `id` is the Teams conversation MRI (`29:…`); `aadObjectId` is the user's
    // real AAD object id — the one that matches `config.ownerOid`. Owner
    // recognition MUST key off aadObjectId, never the MRI.
    from?: { id?: string; name?: string; aadObjectId?: string };
    recipient?: { id?: string; name?: string };
    entities?: { type?: string; text?: string; mentioned?: { id?: string; name?: string; aadObjectId?: string } }[];
    membersAdded?: { id?: string; name?: string }[];
    replyToId?: string;
    reactionsAdded?: { type?: string }[];
    reactionsRemoved?: { type?: string }[];
    [k: string]: unknown;
  };
  /** Short-lived Bot Framework connector token the relay minted for downloading
   *  this message's image attachments. Present only when the message has
   *  downloadable images. Kept OUTSIDE `activity` and never persisted. (#54) */
  attachmentToken?: { token: string; expiresAt?: string };
}

export interface RelayClientOptions {
  activityReceipts?: ActivityReceipts;
  /** Underlying shared-agent RelayClient — already constructed with pkce/azcli. */
  inner: SharedRelayClient;
  /** Inbound activity from Teams (relayed by the relay). */
  onActivity?: (payload: ActivityPayload) => void | Promise<void>;
  /** Relay pushed a control command down to this agent (e.g. portal "Update"). */
  onCommand?: (payload: CommandEvent) => void | Promise<void>;
  /** Relay synced updated bot display name / color icon metadata. */
  onBotProfile?: (profile: BotProfileEvent) => void | Promise<void>;
  /** Relay kicked us (e.g. INVALID_TOKEN). */
  onKick?: (reason: string) => void;
  /** Sign-in required (refresh token expired). */
  onSignInRequired?: (reason: string) => void;
  /** Socket connected. Fires for every (re)connect, not just the first. */
  onConnected?: () => void;
  /** Relay advertised its capability list after (re)connect. */
  onRelayCapabilities?: (caps: string[]) => void;
  onPeerDeliveryAccepted?: (event: PeerDeliveryAcceptedEvent) => void | Promise<void>;
  onPeerDeliveryFailed?: (event: PeerDeliveryFailedEvent) => void | Promise<void>;
  onPeerMessage?: (message: PeerMessageEvent) => void | Promise<void>;
  onPeerTask?: (task: PeerTaskEvent) => void | Promise<void>;
  onPeerTaskCancel?: (
    taskId: string,
    conversationId: string,
  ) => Promise<{ stopped: boolean; reason?: string }>;
  hasPeerTask?: (taskId: string) => boolean;
  /** Socket disconnected. Fires every time the underlying socket drops. */
  onDisconnected?: (reason: string) => void;
  /** Transport/network connect or reconnect failure while Socket.IO retries. */
  onTransportError?: (reason: string) => void;
  log?: (line: string) => void;
}

/**
 * twin-main's RelayClient API, wired to a shared-agent inner client.
 *
 * Lifecycle: `start()` calls `inner.connect()` (which starts socket.io's
 * own reconnect loop), then waits for the first 'connected' event before
 * resolving. `stop()` calls `inner.shutdown()`.
 */
export class RelayClient implements MessageOutput, ReactionOutput, PeerTransport {
  private readonly inner: SharedRelayClient;
  private readonly log: (line: string) => void;
  private stopped = false;
  private connectedOnce = false;

  constructor(private readonly opts: RelayClientOptions) {
    this.inner = opts.inner;
    this.log = opts.log ?? ((line) => console.log(line));

    this.inner.on('connected', () => {
      this.connectedOnce = true;
      this.log('[relay] connected');
      try { this.opts.onConnected?.(); } catch (err) {
        this.log(`[relay] onConnected threw: ${(err as Error).message}`);
      }
    });

    this.inner.on('relayCapabilities', (caps: string[]) => {
      try { this.opts.onRelayCapabilities?.(caps); } catch (err) {
        this.log(`[relay] onRelayCapabilities threw: ${(err as Error).message}`);
      }
    });

    this.inner.on('disconnected', (reason: string) => {
      this.log(`[relay] disconnected reason=${reason}`);
      try { this.opts.onDisconnected?.(reason); } catch (err) {
        this.log(`[relay] onDisconnected threw: ${(err as Error).message}`);
      }
    });

    this.inner.on('transport-error', (reason: string) => {
      try { this.opts.onTransportError?.(reason); } catch (err) {
        this.log(`[relay] onTransportError threw: ${(err as Error).message}`);
      }
    });

    if (this.opts.onActivity) {
      this.inner.on('ownerTargetedCardAction', async (a: ActivityEvent) => {
        this.log(`[relay] private card action received id=${a.id}`);
        try {
          await this.opts.onActivity!({ type: 'activity', id: a.id, receivedAt: a.receivedAt,
            activity: a.activity as ActivityPayload['activity'] });
        } catch { this.log('[relay] private card action handler failed'); }
      });
      this.inner.on('activity', async (a: ActivityEvent, acknowledge) => {
        const payload: ActivityPayload = {
          type: 'activity',
          id: a.id,
          receivedAt: a.receivedAt,
          activity: a.activity as ActivityPayload['activity'],
          ...(a.workspaceWikiPublicSource === true ? { workspaceWikiPublicSource: true } : {}),
          // Carry the relay-minted connector token through to the handler so
          // image attachments can be downloaded. It rides OUTSIDE `activity`
          // (never persisted). Dropping it here silently disabled vision. (#54)
          ...(a.attachmentToken ? { attachmentToken: a.attachmentToken } : {}),
        };
        try {
          const handle = () => this.opts.onActivity!(payload);
          if (acknowledge) {
            if (!a.deliveryId || !this.opts.activityReceipts) throw new Error('Missing activity receipt context');
            await this.opts.activityReceipts.admit(a, handle);
          } else await handle();
        } catch (err) {
          this.log(`[relay] onActivity handler threw: ${(err as Error).message}`);
          acknowledge?.({ ok: false });
          return;
        }
        acknowledge?.({ ok: true });
      });
    }

    if (this.opts.onPeerMessage) {
      this.inner.on('peerMessage', (message, acknowledge) => {
        Promise.resolve(this.opts.onPeerMessage!(message))
          .then(() => acknowledge({ ok: true }))
          .catch((err) => {
            this.log(`[relay] onPeerMessage handler threw: ${(err as Error).message}`);
            acknowledge({ ok: false, error: (err as Error).message });
          });
      });
    }
    if (this.opts.onPeerDeliveryAccepted) {
      this.inner.on('peerDeliveryAccepted', (event) => {
        Promise.resolve(this.opts.onPeerDeliveryAccepted!(event)).catch((err) =>
          this.log(`[relay] onPeerDeliveryAccepted handler threw: ${(err as Error).message}`),
        );
      });
    }
    if (this.opts.onPeerDeliveryFailed) {
      this.inner.on('peerDeliveryFailed', (event) => {
        Promise.resolve(this.opts.onPeerDeliveryFailed!(event)).catch((err) =>
          this.log(`[relay] onPeerDeliveryFailed handler threw: ${(err as Error).message}`),
        );
      });
    }
    if (this.opts.onPeerTask) {
      this.inner.on('peerTask', (task, acknowledge) => {
        Promise.resolve(this.opts.onPeerTask!(task))
          .then(() => acknowledge({ ok: true }))
          .catch((err) => {
            this.log(`[relay] onPeerTask handler threw: ${(err as Error).message}`);
            acknowledge({ ok: false, error: (err as Error).message });
          });
      });
    }
    this.inner.on('peerTaskProbe', (input, acknowledge) => {
      const taskId = typeof input?.taskId === 'string' ? input.taskId : '';
      acknowledge({ known: !!taskId && (this.opts.hasPeerTask?.(taskId) ?? false) });
    });
    this.inner.on('peerTaskCancel', (input, acknowledge) => {
      const taskId = typeof input?.taskId === 'string' ? input.taskId : '';
      const conversationId = typeof input?.conversationId === 'string'
        ? input.conversationId
        : '';
      if (!taskId || !conversationId || !this.opts.onPeerTaskCancel) {
        acknowledge({ stopped: false, reason: 'invalid cancellation request' });
        return;
      }
      this.opts.onPeerTaskCancel(taskId, conversationId)
        .then(acknowledge)
        .catch((error) => acknowledge({
          stopped: false,
          reason: error instanceof Error ? error.message : String(error),
        }));
    });

    this.inner.on('kicked', (reason: string) => {
      this.log(`[relay] KICKED reason=${reason}`);
      this.opts.onKick?.(reason);
    });

    this.inner.on('signin-required', (reason: string) => {
      this.log(`[relay] sign-in required reason=${reason}`);
      this.opts.onSignInRequired?.(reason);
    });

    if (this.opts.onCommand) {
      this.inner.on('command', (c: CommandEvent) => {
        this.log(`[relay] command reqId=${c.requestId} command=${c.command}`);
        Promise.resolve(this.opts.onCommand!(c)).catch((err) =>
          this.log(`[relay] onCommand handler threw: ${(err as Error).message}`),
        );
      });
    }

    if (this.opts.onBotProfile) {
      this.inner.on('botProfile', (profile: BotProfileEvent) => {
        Promise.resolve(this.opts.onBotProfile!(profile)).catch((err) =>
          this.log(`[relay] onBotProfile handler threw: ${(err as Error).message}`),
        );
      });
    }
  }

  /**
   * Start the relay connection. Resolves once the first connect or
   * sign-in-required signal arrives (or 10s timeout, whichever first).
   * Reconnect afterwards is handled by socket.io's built-in backoff
   * inside the inner client.
   *
   * NOTE on the 10s timeout race: if the relay App Service is in cold-start
   * (no warm worker), the first WS connect can take 60-180s. start() will
   * return before that with `connectedOnce=false`, but the inner socket
   * keeps retrying via socket.io's reconnect loop. Callers MUST poll
   * `isConnected()` (or subscribe to onConnected) — DON'T treat start()'s
   * return as "we're online".
   */
  async start(): Promise<void> {
    if (this.stopped) return;
    const startedAt = Date.now();
    let winner = 'pre-connected';
    const firstSignal = new Promise<void>((resolve) => {
      const done = (reason: string) => { winner = reason; resolve(); };
      this.inner.once('connected', () => done('connected'));
      this.inner.once('signin-required', () => done('signin-required'));
      this.inner.once('kicked', () => done('kicked'));
      setTimeout(() => done('timeout-10s'), 10_000);
    });
    await this.inner.connect();
    if (!this.connectedOnce) await firstSignal;
    const elapsed = Date.now() - startedAt;
    const live = this.inner.isConnected();
    this.log(
      `[relay] start() returning winner=${winner} elapsedMs=${elapsed} ` +
      `connectedOnce=${this.connectedOnce} liveConnected=${live}`,
    );
  }

  stop(): void {
    this.stopped = true;
    this.inner.shutdown();
  }

  isConnected(): boolean {
    return this.inner.isConnected();
  }

  isReconnecting(): boolean {
    return !this.stopped && this.inner.isReconnecting();
  }

  onSystemWake(jumpMs?: number): void {
    if (!this.stopped) this.inner.handleSystemWake(jumpMs);
  }

  readMembers(request: ReadMembersOpts): Promise<MembersResult> {
    requireDeliveryConversation(request.conversationId);
    return this.inner.readMembers(request);
  }

  readChannelMetadata(conversationId: string) {
    return this.inner.readChannelMetadata(conversationId);
  }

  readHandbook(slug?: string) {
    return this.inner.readHandbook(slug);
  }

  listPeers(conversationId: string, includePresence = false): Promise<PeerResult> {
    requireDeliveryConversation(conversationId);
    return this.inner.listPeers(conversationId, includePresence);
  }

  getPeerNetworkEligibility(): Promise<PeerResult> {
    return this.inner.getPeerNetworkEligibility();
  }

  sendPeerMessage(input: SendPeerMessageRequest): Promise<PeerResult> {
    requireDeliveryConversation(input.conversationId);
    return this.inner.sendPeerMessage(input);
  }

  startPeerTask(input: StartPeerTaskRequest): Promise<PeerResult> {
    return this.inner.startPeerTask(input);
  }

  getPeerTask(taskId: string, conversationId: string): Promise<PeerResult> {
    requireDeliveryConversation(conversationId);
    return this.inner.getPeerTask(taskId, conversationId);
  }

  listPeerTasks(input: ListPeerTasksRequest): Promise<PeerResult> {
    requireDeliveryConversation(input.conversationId);
    return this.inner.listPeerTasks(input);
  }

  cancelPeerTask(taskId: string, conversationId: string): Promise<PeerResult> {
    requireDeliveryConversation(conversationId);
    return this.inner.cancelPeerTask(taskId, conversationId);
  }

  updatePeerTask(input: PeerTaskUpdateRequest): Promise<PeerResult> {
    return this.inner.updatePeerTask(input);
  }

  setBotState(topic: string, data: Record<string, unknown> | null): void {
    this.inner.setBotState(topic, data);
  }

  hasRelayCapability(cap: string): boolean {
    return this.inner.hasRelayCapability(cap);
  }

  waitForRelayCapabilities(requiredCaps: readonly string[], conversationId?: string): Promise<boolean> {
    return this.inner.waitForRelayCapabilities(requiredCaps, conversationId);
  }

  sendOwnerTargetedCard(req: OwnerTargetedCardOpts) {
    return this.inner.sendOwnerTargetedCard(req);
  }

  updateOwnerTargetedCard(req: OwnerTargetedCardOpts & { messageId: string }) {
    return this.inner.updateOwnerTargetedCard(req);
  }

  deleteOwnerTargetedCard(req: {
    conversationId: string;
    messageId: string;
    chatThread?: OwnerTargetedCardOpts['chatThread'];
  }) {
    return this.inner.deleteOwnerTargetedCard(req);
  }

  /** Post a message to Teams via the relay. */
  async sendActivity(req: SendActivityRequest): Promise<MessageOutputResult> {
    requireDeliveryConversation(req.conversationId);
    return this.inner.send(req);
  }

  /**
   * Send a Teams "typing" indicator (the cross-bar/ellipsis loading hint).
   *
   * Best-effort and fire-and-forget: typing activities are cosmetic, expire
   * after a few seconds, and return no messageId — so we swallow any error
   * (NOT_CONNECTED, timeout, etc.) rather than surfacing it to the caller.
   * The relay special-cases the missing messageId for `type:'typing'` so it
   * does NOT log a silent_fail.
   */
  async sendTyping(opts: SendTypingRequest): Promise<void> {
    requireDeliveryConversation(opts.conversationId);
    try {
      await this.inner.send({
        conversationId: opts.conversationId,
        serviceUrl: opts.serviceUrl,
        tenantId: opts.tenantId,
        conversationName: opts.conversationName,
        chatThread: opts.chatThread,
        activity: { type: 'typing' },
      });
    } catch {
      /* cosmetic — never let a typing send break a turn */
    }
  }

  /** Edit a previously posted activity. */
  async updateActivity(req: UpdateActivityRequest): Promise<MessageOutputResult> {
    requireDeliveryConversation(req.conversationId);
    return this.inner.update(req);
  }

  /** Delete a previously posted activity in Teams. */
  async deleteActivity(req: DeleteActivityRequest): Promise<MessageOutputResult> {
    requireDeliveryConversation(req.conversationId);
    return this.inner.deleteActivity(req);
  }

  /**
   * Add or remove an emoji reaction on a Teams activity (the reaction-ack
   * feature). The relay performs the raw Bot Connector v3 reactions call with
   * the bot's app-only identity; this just ships the instruction.
   */
  async reactActivity(req: ReactActivityRequest): Promise<MessageOutputResult> {
    requireDeliveryConversation(req.conversationId);
    return this.inner.react(req);
  }
}

/**
 * Construct the underlying shared-agent RelayClient + the adapter wrapper
 * in one call. Convenience for the bootstrap path.
 */
export function createRelayClient(opts: {
  activityReceipts?: ActivityReceipts;
  relayUrl: string;
  botAppId: string;
  pkce: TokenSource;
  onActivity?: (payload: ActivityPayload) => void | Promise<void>;
  onCommand?: (payload: CommandEvent) => void | Promise<void>;
  onBotProfile?: (profile: BotProfileEvent) => void | Promise<void>;
  onKick?: (reason: string) => void;
  onSignInRequired?: (reason: string) => void;
  onConnected?: () => void;
  onRelayCapabilities?: (caps: string[]) => void;
  onPeerDeliveryAccepted?: (event: PeerDeliveryAcceptedEvent) => void | Promise<void>;
  onPeerDeliveryFailed?: (event: PeerDeliveryFailedEvent) => void | Promise<void>;
  onPeerMessage?: (message: PeerMessageEvent) => void | Promise<void>;
  onPeerTask?: (task: PeerTaskEvent) => void | Promise<void>;
  onPeerTaskCancel?: (
    taskId: string,
    conversationId: string,
  ) => Promise<{ stopped: boolean; reason?: string }>;
  hasPeerTask?: (taskId: string) => boolean;
  onDisconnected?: (reason: string) => void;
  onTransportError?: (reason: string) => void;
  log?: (line: string) => void;
  onSocketReady?: (socket: import('socket.io-client').Socket) => void;
}): RelayClient {
  const inner = new SharedRelayClient({
    activityStoreId: opts.onActivity ? opts.activityReceipts?.storeId : undefined,
    relayUrl: opts.relayUrl,
    botAppId: opts.botAppId,
    pkce: opts.pkce,
    onSocketReady: opts.onSocketReady,
  });
  return new RelayClient({
    inner,
    activityReceipts: opts.activityReceipts,
    onActivity: opts.onActivity,
    onCommand: opts.onCommand,
    onBotProfile: opts.onBotProfile,
    onKick: opts.onKick,
    onSignInRequired: opts.onSignInRequired,
    onConnected: opts.onConnected,
    onRelayCapabilities: opts.onRelayCapabilities,
    onPeerDeliveryAccepted: opts.onPeerDeliveryAccepted,
    onPeerDeliveryFailed: opts.onPeerDeliveryFailed,
    onPeerMessage: opts.onPeerMessage,
    onPeerTask: opts.onPeerTask,
    onPeerTaskCancel: opts.onPeerTaskCancel,
    hasPeerTask: opts.hasPeerTask,
    onDisconnected: opts.onDisconnected,
    onTransportError: opts.onTransportError,
    log: opts.log,
  });
}
