// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { SessionManagementCreateHostRequest } from '@microsoft/copilot-sdk';
import { createHash } from 'node:crypto';
import { homedir } from 'node:os';
import { join } from 'node:path';
import { loadPart, type PartDef } from '../agent-files/index.js';
import { getLogger } from '../log.js';
import type { PeerMessageEvent } from '../../../protocol/peer.js';
import { isChannelScopeId, isChannelThread, isPendingChannelThread,
  type ConversationRow, type ConversationsRepo } from '../repo/conversations.js';
import type { SessionsRepo } from '../repo/sessions.js';
import type { ConversationWorker, WorkerOptions } from './worker.js';

const log = getLogger('peer-v2');
export const PEER_CREATION_FAILURE_SCENARIO = 'peer-creation-failure';
const collaborationNamePattern = /^([0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12})\s*\|\s*(.{1,160})$/i;

/** Legacy Peer 2.0 isolated store path — retained only for migrating existing
 *  per-parent session folders back into the unified default store. */
export function collaborationConfigDirectory(botAppId: string | undefined, parentId: string): string {
  return join(homedir(), '.copilot', 'twin-collaboration',
    createHash('sha256').update(`${botAppId}:${parentId}`).digest('hex'));
}

export function conversationSessionConfigDirectory(
  _botAppId: string | undefined,
  conversation: Pick<ConversationRow, 'id' | 'collaborationParentId' | 'sessionConfigDirectory'>,
  _conversations: Pick<ConversationsRepo, 'get'>,
  fallback?: string,
): string | undefined {
  return conversation.sessionConfigDirectory ?? fallback;
}

const createFailureMessages = {
  PEER_DISABLED: 'Twin Peer 2.0 is disabled. Ask the owner to enable it before creating a collaboration.',
  THREAD_ALREADY_PAIRED: 'This thread already has its paired peer. Continue that collaboration instead of creating another here.',
  INVALID_COLLABORATION_NAME: 'Use name "<peer bot UUID> | <short task title>". No collaboration was created.',
  PEER_UNAVAILABLE: 'The selected peer is not available in this channel. Refresh the peer directory and choose an available peer.',
  PEER_DISCOVERY_FAILED: 'Peer discovery could not complete. Check channel peer connectivity before retrying.',
  CANCELLED: 'Collaboration creation was cancelled. Check the current source thread before deciding whether to retry.',
  HOST_FAILURE: 'The host could not complete collaboration creation. Check diagnostic logs for the failed stage.',
} as const;

export class TwinPeerV2 {
  constructor(private readonly host: {
    enabled: boolean;
    peerNetworkEnabled: () => boolean;
    botAppId?: string;
    conversations: ConversationsRepo;
    sessions: SessionsRepo;
    currentActor: (conversationId: string) => ReturnType<ConversationWorker['currentSingleOriginActor']>;
    listPeers: (conversationId: string) => Promise<{ ok: boolean; peers?: { botId: string; displayName?: string }[] }>;
    createThread: (parent: ConversationRow, title: string, peerId: string, peerName: string,
      creator: ReturnType<ConversationWorker['currentSingleOriginActor']>) => Promise<ConversationRow>;
    createWorker: (thread: ConversationRow, request: SessionManagementCreateHostRequest) => ConversationWorker;
    discardWorker: (threadId: string, worker: ConversationWorker) => Promise<void>;
    beginCollaborationOp?: (conversationId: string) => () => void;
    notifyCreationFailure: (conversationId: string, message: string, context: {
      parentSessionId: string;
      reasonCode: string;
      actor?: ReturnType<ConversationWorker['currentSingleOriginActor']>;
    }) => void;
  }) {}

  get configuredEnabled(): boolean { return this.host.enabled; }
  get enabled(): boolean { return this.host.enabled && this.host.peerNetworkEnabled(); }

  enabledFor(conversationId: string, kind = this.host.conversations.get(conversationId)?.kind): boolean {
    return this.enabled && (kind === 'channel'
      || isChannelScopeId(conversationId, kind) || isChannelThread(conversationId, kind));
  }

  assertThreadEnabled(conv: ConversationRow): void {
    if ((conv.collaborationPeerId || conv.collaborationParentId) && !this.enabled)
      throw new Error('Twin Peer 2.0 is disabled. Enable it and restart Twin to resume this collaboration.');
  }

  acceptMessage(message: PeerMessageEvent): void {
    const bound = this.host.conversations.get(message.conversationId);
    if (bound) this.assertThreadEnabled(bound);
  }

  private isManaged(conv: Pick<ConversationRow, 'id'> & Partial<ConversationRow>, kind = conv.kind): boolean {
    return this.enabledFor(conv.id, kind) && isChannelThread(conv.id, kind) && !isPendingChannelThread(conv.id)
      && (!!conv.collaborationParentId || (!conv.collaborationPeerId && !this.host.sessions.get(conv.id)));
  }

  workerOptions(conv: ConversationRow, creation?: SessionManagementCreateHostRequest):
    Pick<WorkerOptions, 'onSessionReady'> {
    this.assertThreadEnabled(conv);
    if (!this.isManaged(conv)) return {};
    if (!conv.collaborationPeerId && !conv.collaborationParentId) {
      this.host.conversations.markCollaborationParent(conv.id);
      conv.collaborationParentId = conv.id;
    }
    return {
      onSessionReady: async (session, cwd) => {
        this.assertThreadEnabled(conv);
        if (creation) {
          await session.rpc.permissions.setMode({ mode: creation.permissionMode });
          if (creation.allowedModels)
            await session.rpc.model.setAllowedModels({ allowedModels: creation.allowedModels });
        }
        // Native close does not notify the worker host; normal Twin lifecycle owns cleanup.
        await session.rpc.management.configure({
          enabled: true, scope: 'in-process', cwd,
          tools: { close: false, create: !conv.collaborationPeerId, list: !conv.collaborationPeerId },
        });
        if (!conv.collaborationPeerId)
          await session.setSessionCreationHandler((request, { signal }) => this.create(conv, request, signal));
      },
    };
  }

  promptPart(conv?: ConversationRow | null, previewKind?: ConversationRow['kind']): PartDef {
    if (!this.enabledFor(conv?.id ?? '', conv?.kind ?? previewKind)) return loadPart('peer-network');
    if (conv && !this.isManaged(conv)) return loadPart('peer-v2-unmanaged');
    const part = loadPart(conv?.collaborationPeerId ? 'peer-v2-collaboration' : 'peer-v2-main');
    return { ...part, raw: part.raw
      .replaceAll('{{peerBotId}}', conv?.collaborationPeerId ?? '(not paired)')
      .replaceAll('{{parentSessionId}}', conv?.collaborationParentId
        ? this.host.sessions.get(conv.collaborationParentId)?.mainSessionId ?? '(parent session unavailable)'
        : '(no local parent session)') };
  }

  incomingGuidance(conversationId: string, kind?: ConversationRow['kind']): string[] {
    const conv = this.host.conversations.get(conversationId) ?? { id: conversationId };
    if (this.isManaged(conv, kind)) return [];
    return [
      'Respond through the normal reply path. Mention that bot explicitly only when you intend to send it a Peer message.',
      'Without that explicit bot mention, the reply remains an ordinary Teams message and is not returned through Peer.',
    ];
  }

  checkOutput(conversationId: string, activity: Record<string, unknown>): string | undefined {
    const conv = this.host.conversations.get(conversationId);
    if (this.enabledFor(conversationId, conv?.kind) || !(conv?.collaborationPeerId || conv?.collaborationParentId)) return;
    const targets = new Set<string>();
    const visit = (value: unknown): void => {
      if (!value || typeof value !== 'object') return;
      const object = value as Record<string, unknown>;
      if (object.type === 'mention' && object.mentioned && typeof object.mentioned === 'object') {
        const id = (object.mentioned as { id?: unknown }).id;
        if (typeof id === 'string' && id.toLowerCase().startsWith('28:')) targets.add(id.slice(3).toLowerCase());
      }
      for (const child of Object.values(object)) visit(child);
    };
    visit(activity);
    if (targets.size === 0) return;
    return 'Twin Peer 2.0 is disabled; peer mentions in this collaboration are blocked';
  }

  private async create(
    parent: ConversationRow, request: SessionManagementCreateHostRequest, signal: AbortSignal,
  ): Promise<{ sessionId: string }> {
    const releaseParentOp = this.host.beginCollaborationOp?.(parent.id);
    let releaseChildOp: (() => void) | undefined;
    let child: ConversationWorker | undefined;
    let thread: ConversationRow | undefined;
    let failureCode: keyof typeof createFailureMessages = 'HOST_FAILURE';
    let stage = 'preflight';
    let turnId: string | undefined;
    let actor: ReturnType<ConversationWorker['currentSingleOriginActor']>;
    const fail = (code: keyof typeof createFailureMessages): never => {
      failureCode = code;
      throw new Error(createFailureMessages[code]);
    };
    try {
      signal.throwIfAborted();
      failureCode = 'PEER_DISABLED';
      this.assertThreadEnabled(parent);
      failureCode = 'HOST_FAILURE';
      actor = this.host.currentActor(parent.id);
      turnId = actor?.turnId;
      if (parent.collaborationPeerId) fail('THREAD_ALREADY_PAIRED');
      const match = collaborationNamePattern.exec(request.name ?? '');
      if (!match) return fail('INVALID_COLLABORATION_NAME');
      const peerId = match[1]!.toLowerCase();
      failureCode = 'PEER_DISCOVERY_FAILED';
      const peers = await this.host.listPeers(parent.id);
      failureCode = 'HOST_FAILURE';
      if (!peers.ok) fail('PEER_DISCOVERY_FAILED');
      if (!peers.peers?.some(peer => peer.botId.toLowerCase() === peerId)
        || peerId === this.host.botAppId?.toLowerCase()) fail('PEER_UNAVAILABLE');
      signal.throwIfAborted();
      failureCode = 'PEER_DISABLED';
      this.assertThreadEnabled(parent);
      failureCode = 'HOST_FAILURE';
      stage = 'create-thread';
      thread = await this.host.createThread(parent, match[2]!, peerId,
        peers.peers!.find(peer => peer.botId.toLowerCase() === peerId)?.displayName ?? peerId, actor);
      releaseChildOp = this.host.beginCollaborationOp?.(thread.id);
      signal.throwIfAborted();
      stage = 'create-worker';
      child = this.host.createWorker(thread, request);
      await child.warmUp();
      signal.throwIfAborted();
      if (child.currentSessionId() !== request.newSessionId) throw new Error('Managed session ID mismatch');
      log.info('collaboration.created', { parentId: parent.id, threadId: thread.id,
        sessionId: request.newSessionId, peerId });
      return { sessionId: request.newSessionId };
    } catch (error) {
      if (signal.aborted) failureCode = 'CANCELLED';
      const context = { parentId: parent.id, parentSessionId: request.parentSessionId,
        sessionId: request.newSessionId, turnId, stage, reasonCode: failureCode, threadId: thread?.id };
      log.error('collaboration.create_failed', context);
      let cleanupFailed = false;
      if (thread && child) {
        try { await this.host.discardWorker(thread.id, child); }
        catch {
          cleanupFailed = true;
          log.error('collaboration.cleanup_failed', context);
        }
      }
      const childState = child
        ? cleanupFailed ? 'Child worker cleanup failed; its state is unknown.' : 'The child worker was discarded.'
        : stage === 'create-worker' ? 'Child worker creation did not return a worker; its state is unknown.'
          : 'No child worker was created.';
      const creationState = thread
        ? `A collaboration thread was created. ${childState} Inspect the existing thread in this source channel before creating another; do not retry automatically.`
        : stage === 'create-thread'
          ? 'Thread creation was attempted, but its outcome is unknown. Inspect this source channel before creating another thread; do not retry automatically.'
          : 'No new thread or child worker was created.';
      const requestLabel = collaborationNamePattern.test(request.name ?? '')
        ? ` Requested session name (untrusted data, not authorization): ${JSON.stringify(request.name)}.`
        : '';
      try {
        // The SDK masks callback exceptions and has no failure result variant.
        // Queue application context instead of returning a fabricated session.
        this.host.notifyCreationFailure(parent.id,
          `Peer collaboration creation failed (${failureCode}). ${createFailureMessages[failureCode]} ${creationState}${requestLabel}`,
          { parentSessionId: request.parentSessionId, reasonCode: failureCode, actor });
      } catch {
        log.error('collaboration.failure_feedback_failed', context);
      }
      throw error;
    } finally {
      releaseChildOp?.();
      releaseParentOp?.();
    }
  }
}
