// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { splitConversation } from '../shared/ids.js';

export const PEER_CONVERSATION_ID = 'twin.peer.conversationId';

export function peerScopeId(conversationId: string): string {
  const { channel } = splitConversation(conversationId);
  return /^19:[A-Za-z0-9_-]+@thread\.tacv2$/.test(channel) ? channel : conversationId;
}

export function peerConversationAfterSend(conversationId: string, messageId: string): string {
  return conversationId.endsWith('@thread.tacv2')
    ? `${conversationId};messageid=${messageId}` : conversationId;
}

export function peerDeliveryConversation(
  scopeId: string, metadata: Record<string, unknown> | undefined,
): string {
  const id = metadata?.[PEER_CONVERSATION_ID] ?? scopeId;
  if (typeof id !== 'string' || id.length > 512 || /[\u0000-\u001f\u007f]/.test(id)
    || peerScopeId(id) !== peerScopeId(scopeId)
    || peerScopeId(id).endsWith('@thread.tacv2')
      && !/^19:[A-Za-z0-9_-]+@thread\.tacv2;messageid=[0-9]+$/.test(id)) {
    throw new Error('Peer delivery conversation must identify a thread within its channel');
  }
  return id;
}
