// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { createHash } from 'node:crypto';
import { z } from 'zod';
import { channelScopeId, type ConversationRow } from '../repo/conversations.js';
import type { EventRow, EventsRepo } from '../repo/events.js';

const id = z.string().min(1);
const peerMessage = z.object({
  messageId: id, conversationId: id, senderBotId: id, targetBotId: id,
  contextId: id, replyTo: id.optional(), text: z.string(),
});
const inputDelivery = z.object({ sessionId: id, messageId: id, sourceSha256: id });
const receiptBinding = z.object({
  parentSessionId: id, childConversationId: id, childSessionId: id, peerBotId: id,
  targetBotId: id, notificationId: id, forwardedBodySha256: id,
});
const receipt = receiptBinding.extend({ inputs: z.array(z.object({ eventId: id, peerBotId: id })) });
// Legacy snapshots bound every input to the single peer named on the receipt.
const legacyReceipt = receiptBinding.extend({ inputEventIds: z.array(id) }).strict()
  .transform(({ inputEventIds, ...binding }) => ({
    ...binding, inputs: inputEventIds.map(eventId => ({ eventId, peerBotId: binding.peerBotId })),
  }));
const storedReceipt = z.union([receipt.strict(), legacyReceipt]);
const hash = (text: string): string => createHash('sha256').update(text).digest('hex');
const sameBot = (left: string, right: string): boolean => left.toLowerCase() === right.toLowerCase();

export interface PeerReplyReceipt {
  receiptEventId: string;
  parentSessionId: string;
  childConversationId: string;
  childSessionId: string;
  childInputMessageId: string;
  notificationId: string;
  peerBotId: string;
  peerMessageId: string;
  contextId: string;
  replyTo?: string;
  receivedAt: number;
  text: string;
}

function verifiedInput(row: EventRow, conversationId: string, targetBotId: string) {
  const raw = JSON.parse(row.rawJson);
  const peer = peerMessage.parse(raw.peer);
  if (row.kind !== 'message' || row.source !== 'system' || row.actorKind !== 'bot' || row.id !== peer.messageId
    || row.conversationId !== conversationId || peer.conversationId !== conversationId
    || !row.actorId || !sameBot(row.actorId, peer.senderBotId)
    || !sameBot(peer.targetBotId, targetBotId)) throw new Error('PEER_RECEIPT_SOURCE_MISMATCH');
  return { raw, peer };
}

/** Only the validated Peer ingress writes raw.peer; an SDK ACK binds its actual receiving session. */
export function bindPeerInputDelivery(
  events: EventsRepo, conversation: ConversationRow, sessionId: string, messageId: string,
  eventId: string, targetBotId: string,
): void {
  if (!conversation.collaborationPeerId) return;
  const row = events.get(eventId);
  if (!row) throw new Error('PEER_RECEIPT_SOURCE_UNAVAILABLE');
  if (!JSON.parse(row.rawJson).peer) return;
  const { raw, peer } = verifiedInput(row, conversation.id, targetBotId);
  const binding = inputDelivery.parse({ sessionId, messageId, sourceSha256: hash(JSON.stringify(peer)) });
  if (raw.peerInputDelivery && JSON.stringify(inputDelivery.parse(raw.peerInputDelivery)) !== JSON.stringify(binding)) {
    throw new Error('PEER_RECEIPT_INPUT_ALREADY_BOUND');
  }
  events.updateRaw(row.id, { ...raw, peerInputDelivery: binding });
}

export function recordPeerSessionReceipt(events: EventsRepo, context: {
  parent: ConversationRow; parentSessionId: string; child: ConversationRow; childSessionId: string;
  notificationId: string; forwardedText: string; targetBotId: string;
}): EventRow {
  const { parent, child } = context;
  if (!child.collaborationPeerId || child.id === parent.id || context.childSessionId === context.parentSessionId
    || child.collaborationParentId !== parent.id
    || !channelScopeId(parent.id) || channelScopeId(child.id) !== channelScopeId(parent.id)) {
    throw new Error('PEER_RECEIPT_RELATIONSHIP_MISMATCH');
  }
  const eventId = `peer-receipt:${hash(JSON.stringify([parent.id, context.parentSessionId, context.notificationId]))}`;
  const existing = events.get(eventId);
  const binding = {
    parentSessionId: context.parentSessionId, childConversationId: child.id,
    childSessionId: context.childSessionId, peerBotId: child.collaborationPeerId.toLowerCase(),
    targetBotId: context.targetBotId.toLowerCase(), notificationId: context.notificationId,
    forwardedBodySha256: hash(context.forwardedText),
  };
  if (existing) {
    const { inputs: _inputs, ...stored } = storedReceipt.parse(JSON.parse(existing.rawJson).peerReceipt);
    if (existing.conversationId !== parent.id || existing.kind !== 'peerReceipt'
      || existing.source !== 'system' || existing.actorKind !== 'system'
      || JSON.stringify(stored) !== JSON.stringify(binding)) {
      throw new Error('PEER_RECEIPT_NOTIFICATION_CONFLICT');
    }
    return existing;
  }
  const inputs = events.peerSessionEvents(child.id, context.childSessionId, 'input').map(row => {
    const { raw, peer } = verifiedInput(row, child.id, context.targetBotId);
    const delivered = inputDelivery.parse(raw.peerInputDelivery);
    if (delivered.sessionId !== context.childSessionId || delivered.sourceSha256 !== hash(JSON.stringify(peer))) {
      throw new Error('PEER_RECEIPT_INPUT_MISMATCH');
    }
    return { eventId: row.id, peerBotId: peer.senderBotId };
  });
  return events.append({
    id: eventId, conversationId: parent.id, source: 'system', actorKind: 'system',
    kind: 'peerReceipt', fedToModel: 0,
    raw: { peerReceipt: receipt.parse({ ...binding, inputs }) },
  });
}

export function reviewPeerReplyReceipts(events: EventsRepo, conversationId: string, sessionId: string): PeerReplyReceipt[] {
  const result = new Map<string, PeerReplyReceipt>();
  for (const row of events.peerSessionEvents(conversationId, sessionId, 'receipt')) {
    const bound = storedReceipt.parse(JSON.parse(row.rawJson).peerReceipt);
    if (row.kind !== 'peerReceipt' || row.source !== 'system' || row.actorKind !== 'system'
      || bound.parentSessionId !== sessionId) throw new Error('PEER_RECEIPT_PARENT_MISMATCH');
    for (const { eventId, peerBotId } of bound.inputs) {
      const input = events.get(eventId);
      if (!input) throw new Error('PEER_RECEIPT_INPUT_UNAVAILABLE');
      const { raw, peer } = verifiedInput(input, bound.childConversationId, bound.targetBotId);
      if (!sameBot(peer.senderBotId, peerBotId)) throw new Error('PEER_RECEIPT_SOURCE_MISMATCH');
      const delivered = inputDelivery.parse(raw.peerInputDelivery);
      if (delivered.sessionId !== bound.childSessionId || delivered.sourceSha256 !== hash(JSON.stringify(peer))) {
        throw new Error('PEER_RECEIPT_INPUT_MISMATCH');
      }
      result.set(eventId, {
        receiptEventId: row.id, parentSessionId: sessionId, childConversationId: bound.childConversationId,
        childSessionId: bound.childSessionId, childInputMessageId: delivered.messageId,
        notificationId: bound.notificationId, peerBotId: peer.senderBotId,
        peerMessageId: peer.messageId, contextId: peer.contextId, ...(peer.replyTo ? { replyTo: peer.replyTo } : {}),
        receivedAt: input.ts, text: peer.text,
      });
    }
  }
  return [...result.values()];
}
