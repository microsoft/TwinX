// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Main-owned narrow Peer transport interface.
// Peer business callers depend on this contract instead of concrete RelayClient.

import type {
  ListPeerTasksRequest,
  PeerResult,
  PeerTaskUpdateRequest,
  SendPeerMessageRequest,
  StartPeerTaskRequest,
} from '../../protocol/peer.js';

export type {
  CancelPeerTaskRequest,
  GetPeerTaskRequest,
  ListPeersRequest,
  ListPeerTasksRequest,
  PeerCapabilityCard,
  PeerDeliveryAcceptedEvent,
  PeerDeliveryAcceptedItem,
  PeerDeliveryFailedEvent,
  PeerDeliveryFailureItem,
  PeerDirectoryEntry,
  PeerMessageEvent,
  PeerResult,
  PeerSendStatus,
  PeerTaskEvent,
  PeerTaskSnapshot,
  PeerTaskUpdateRequest,
  PeerTaskUpdateState,
  SendPeerMessageRequest,
  StartPeerTaskRequest,
} from '../../protocol/peer.js';

export interface PeerTransport {
  isConnected(): boolean;
  listPeers(conversationId: string, includePresence?: boolean): Promise<PeerResult>;
  getPeerNetworkEligibility(): Promise<PeerResult>;
  sendPeerMessage(input: SendPeerMessageRequest): Promise<PeerResult>;
  startPeerTask(input: StartPeerTaskRequest): Promise<PeerResult>;
  getPeerTask(taskId: string, conversationId: string): Promise<PeerResult>;
  listPeerTasks(input: ListPeerTasksRequest): Promise<PeerResult>;
  cancelPeerTask(taskId: string, conversationId: string): Promise<PeerResult>;
  updatePeerTask(input: PeerTaskUpdateRequest): Promise<PeerResult>;
}
