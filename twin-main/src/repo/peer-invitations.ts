// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { randomUUID } from 'node:crypto';
import type { Database } from 'better-sqlite3';
import { AAD_OBJECT_ID_PATTERN } from './global-users.js';
import { channelScopeId, isPendingChannelThread } from './conversations.js';

export const PEER_INVITATION_TTL_MS = 15 * 60_000;
export const PEER_INVITATION_EARLY_REPLY_WAIT_MS = 3_000;

export type PeerInvitationStatus = 'pending' | 'accepted' | 'claimed' | 'failed';

export interface PeerInvitationRow {
  id: string;
  originEventId: string;
  initiatingOwnerAadId: string;
  localBotId: string;
  targetBotId: string;
  conversationId: string;
  clientMessageId: string;
  teamsMessageId: string | null;
  outboundPeerMessageId: string | null;
  peerRequestId: string | null;
  contextId: string | null;
  status: PeerInvitationStatus;
  createdAt: number;
  acceptedAt: number | null;
  expiresAt: number;
  claimedReplyMessageId: string | null;
  claimedEventId: string | null;
  claimedAt: number | null;
}

export type ClaimPeerInvitationResult =
  | { claimed: true; invitation: PeerInvitationRow; recovered: boolean }
  | { claimed: false; reason: string };

const SELECT_COLUMNS = `
  id,
  origin_event_id AS originEventId,
  initiating_owner_aad_id AS initiatingOwnerAadId,
  local_bot_id AS localBotId,
  target_bot_id AS targetBotId,
  conversation_id AS conversationId,
  client_message_id AS clientMessageId,
  teams_message_id AS teamsMessageId,
  outbound_peer_message_id AS outboundPeerMessageId,
  peer_request_id AS peerRequestId,
  context_id AS contextId,
  status,
  created_at AS createdAt,
  accepted_at AS acceptedAt,
  expires_at AS expiresAt,
  claimed_reply_message_id AS claimedReplyMessageId,
  claimed_event_id AS claimedEventId,
  claimed_at AS claimedAt
`;

const PENDING_CHAT_THREAD_ID = /^twin\.chat-thread\.([A-Za-z0-9_-]+)\.(?:\d+|[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12})$/i;

function conversationMatchesPending(pendingConversationId: string, candidateConversationId: string): boolean {
  if (pendingConversationId === candidateConversationId) return true;
  if (candidateConversationId.startsWith(`${pendingConversationId};messageid=`)) return true;
  const encodedChatParent = PENDING_CHAT_THREAD_ID.exec(pendingConversationId)?.[1];
  if (encodedChatParent && Buffer.from(encodedChatParent, 'base64url').toString('utf8') === candidateConversationId) {
    return true;
  }
  if (isPendingChannelThread(pendingConversationId)) {
    const pendingChannel = channelScopeId(pendingConversationId);
    const candidateChannel = channelScopeId(candidateConversationId);
    if (pendingChannel && candidateChannel && pendingChannel === candidateChannel) return true;
  }
  return false;
}

export class PeerInvitationsRepo {
  private readonly waiters = new Map<string, Set<() => void>>();

  constructor(private readonly db: Database) {}

  registerPending(input: {
    originEventId: string;
    initiatingOwnerAadId: string;
    localBotId: string;
    targetBotId: string;
    conversationId: string;
    clientMessageId: string;
    nowMs?: number;
  }): PeerInvitationRow | null {
    const originEventId = input.originEventId.trim();
    const conversationId = input.conversationId.trim();
    const clientMessageId = input.clientMessageId.trim();
    const initiatingOwnerAadId = input.initiatingOwnerAadId.trim().toLowerCase();
    const localBotId = input.localBotId.trim().toLowerCase();
    const targetBotId = input.targetBotId.trim().toLowerCase();
    if (
      !originEventId
      || !conversationId
      || !clientMessageId
      || !AAD_OBJECT_ID_PATTERN.test(initiatingOwnerAadId)
      || !AAD_OBJECT_ID_PATTERN.test(localBotId)
      || !AAD_OBJECT_ID_PATTERN.test(targetBotId)
      || localBotId === targetBotId
    ) {
      throw new Error('INVALID_PEER_INVITATION: Valid owner, bot pair, origin, and conversation are required.');
    }
    const now = input.nowMs ?? Date.now();
    const id = `pinv_${randomUUID()}`;
    const result = this.db.prepare(`
      INSERT OR IGNORE INTO peer_invitations (
        id, origin_event_id, initiating_owner_aad_id, local_bot_id, target_bot_id,
        conversation_id, client_message_id, status, created_at, expires_at
      ) VALUES (?, ?, ?, ?, ?, ?, ?, 'pending', ?, ?)
    `).run(
      id, originEventId, initiatingOwnerAadId, localBotId, targetBotId,
      conversationId, clientMessageId, now, now + PEER_INVITATION_TTL_MS,
    );
    if (!result.changes) return null;
    return this.getById(id);
  }

  confirmAccepted(input: {
    clientMessageId: string;
    teamsMessageId: string;
    conversationId: string;
    targetBotId: string;
    outboundPeerMessageId: string;
    peerRequestId?: string;
    contextId?: string;
    nowMs?: number;
  }): PeerInvitationRow | null {
    const clientMessageId = input.clientMessageId.trim();
    const teamsMessageId = input.teamsMessageId.trim();
    const conversationId = input.conversationId.trim();
    const targetBotId = input.targetBotId.trim().toLowerCase();
    const outboundPeerMessageId = input.outboundPeerMessageId.trim();
    if (
      !clientMessageId
      || !teamsMessageId
      || !conversationId
      || !outboundPeerMessageId
      || !AAD_OBJECT_ID_PATTERN.test(targetBotId)
    ) {
      return null;
    }
    const pending = this.db.prepare(`
      SELECT ${SELECT_COLUMNS} FROM peer_invitations
      WHERE client_message_id = ? AND target_bot_id = ? AND status = 'pending'
    `).get(clientMessageId, targetBotId) as PeerInvitationRow | undefined;
    if (!pending) return null;
    if (!conversationMatchesPending(pending.conversationId, conversationId)) {
      return null;
    }
    const now = input.nowMs ?? Date.now();
    const res = this.db.prepare(`
      UPDATE peer_invitations
      SET status = 'accepted',
          teams_message_id = ?,
          conversation_id = ?,
          outbound_peer_message_id = ?,
          peer_request_id = ?,
          context_id = ?,
          accepted_at = ?,
          expires_at = ?
      WHERE id = ? AND status = 'pending'
    `).run(
      teamsMessageId,
      conversationId,
      outboundPeerMessageId,
      input.peerRequestId?.trim() || null,
      input.contextId?.trim() || null,
      now,
      now + PEER_INVITATION_TTL_MS,
      pending.id,
    );
    this.notifyWaiters(targetBotId);
    if (!res.changes) return null;
    return this.getById(pending.id);
  }

  markFailed(input: { clientMessageId: string; targetBotId?: string }): number {
    const clientMessageId = input.clientMessageId.trim();
    if (!clientMessageId) return 0;
    const targetBotId = input.targetBotId?.trim().toLowerCase();
    const affectedTargets: string[] = targetBotId
      ? [targetBotId]
      : (this.db.prepare(`
          SELECT target_bot_id AS targetBotId FROM peer_invitations
          WHERE client_message_id = ? AND status = 'pending'
        `).all(clientMessageId) as Array<{ targetBotId: string }>).map(r => r.targetBotId);
    const res = targetBotId
      ? this.db.prepare(`
          UPDATE peer_invitations SET status = 'failed'
          WHERE client_message_id = ? AND target_bot_id = ? AND status = 'pending'
        `).run(clientMessageId, targetBotId)
      : this.db.prepare(`
          UPDATE peer_invitations SET status = 'failed'
          WHERE client_message_id = ? AND status = 'pending'
        `).run(clientMessageId);
    for (const bot of affectedTargets) this.notifyWaiters(bot);
    return res.changes;
  }

  hasInFlightPending(input: {
    localBotId: string;
    targetBotId: string;
    conversationId: string;
    nowMs?: number;
  }): boolean {
    const now = input.nowMs ?? Date.now();
    const rows = this.db.prepare(`
      SELECT conversation_id AS conversationId FROM peer_invitations
      WHERE local_bot_id = ? AND target_bot_id = ? AND status = 'pending' AND expires_at > ?
    `).all(
      input.localBotId.trim().toLowerCase(),
      input.targetBotId.trim().toLowerCase(),
      now,
    ) as Array<{ conversationId: string }>;
    return rows.some(row => conversationMatchesPending(row.conversationId, input.conversationId));
  }

  async waitForPendingSettlement(input: {
    localBotId: string;
    targetBotId: string;
    conversationId: string;
    replyTo: string;
    waitMs?: number;
  }): Promise<void> {
    const replyTo = input.replyTo.trim();
    if (!replyTo) return;
    const waitMs = input.waitMs ?? PEER_INVITATION_EARLY_REPLY_WAIT_MS;
    if (waitMs <= 0) return;
    if (this.getByOutboundPeerMessageId(replyTo)) return;
    if (!this.hasInFlightPending(input)) return;

    const targetKey = input.targetBotId.trim().toLowerCase();
    await new Promise<void>((resolve) => {
      let settled = false;
      const done = () => {
        if (settled) return;
        settled = true;
        clearTimeout(timer);
        const set = this.waiters.get(targetKey);
        if (set) {
          set.delete(check);
          if (set.size === 0) this.waiters.delete(targetKey);
        }
        resolve();
      };
      const check = () => {
        if (this.getByOutboundPeerMessageId(replyTo) || !this.hasInFlightPending(input)) {
          done();
        }
      };
      const timer = setTimeout(done, waitMs);
      timer.unref?.();
      let set = this.waiters.get(targetKey);
      if (!set) {
        set = new Set();
        this.waiters.set(targetKey, set);
      }
      set.add(check);
      // Re-check immediately after registering to eliminate lost-wakeup races.
      check();
    });
  }

  claimForReply(input: {
    replyTo: string;
    localBotId: string;
    senderBotId: string;
    conversationId: string;
    replyMessageId: string;
    replyEventId: string;
    nowMs?: number;
  }): ClaimPeerInvitationResult {
    const replyTo = input.replyTo.trim();
    const localBotId = input.localBotId.trim().toLowerCase();
    const senderBotId = input.senderBotId.trim().toLowerCase();
    const conversationId = input.conversationId.trim();
    const replyMessageId = input.replyMessageId.trim();
    const replyEventId = input.replyEventId.trim();
    if (!replyTo || !localBotId || !senderBotId || !conversationId || !replyMessageId || !replyEventId) {
      return { claimed: false, reason: 'invalid_claim_input' };
    }
    const now = input.nowMs ?? Date.now();
    const run = this.db.transaction((): ClaimPeerInvitationResult => {
      const row = this.getByOutboundPeerMessageId(replyTo);
      if (!row) return { claimed: false, reason: 'no_matching_invitation' };
      if (row.localBotId !== localBotId) return { claimed: false, reason: 'local_bot_mismatch' };
      if (row.targetBotId !== senderBotId) return { claimed: false, reason: 'sender_mismatch' };
      if (row.conversationId !== conversationId) return { claimed: false, reason: 'conversation_mismatch' };
      if (row.status === 'claimed') {
        if (row.claimedReplyMessageId === replyMessageId) {
          return { claimed: true, invitation: row, recovered: true };
        }
        return { claimed: false, reason: 'already_claimed' };
      }
      if (row.status !== 'accepted') return { claimed: false, reason: `status_${row.status}` };
      if (row.expiresAt <= now) return { claimed: false, reason: 'expired' };
      const update = this.db.prepare(`
        UPDATE peer_invitations
        SET status = 'claimed',
            claimed_reply_message_id = ?,
            claimed_event_id = ?,
            claimed_at = ?
        WHERE id = ? AND status = 'accepted' AND expires_at > ?
      `).run(replyMessageId, replyEventId, now, row.id, now);
      if (update.changes !== 1) return { claimed: false, reason: 'claim_lost' };
      const claimed = this.getById(row.id)!;
      return { claimed: true, invitation: claimed, recovered: false };
    });
    return run();
  }

  getById(id: string): PeerInvitationRow | null {
    return (this.db.prepare(`SELECT ${SELECT_COLUMNS} FROM peer_invitations WHERE id = ?`)
      .get(id) as PeerInvitationRow | undefined) ?? null;
  }

  getByOutboundPeerMessageId(outboundPeerMessageId: string): PeerInvitationRow | null {
    return (this.db.prepare(`SELECT ${SELECT_COLUMNS} FROM peer_invitations WHERE outbound_peer_message_id = ?`)
      .get(outboundPeerMessageId) as PeerInvitationRow | undefined) ?? null;
  }

  private notifyWaiters(targetBotId: string): void {
    const set = this.waiters.get(targetBotId.toLowerCase());
    if (!set) return;
    for (const listener of [...set]) {
      try { listener(); } catch { /* ignore */ }
    }
  }
}
