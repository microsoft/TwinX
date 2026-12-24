// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Shared Twin Peer wire contracts exchanged over the `/twin` Socket.IO namespace
// between twin-main (laptop agent) and twin-relay (shared Relay).
//
// Type-only declarations: zero runtime imports and no `@a2a-js/sdk` dependency
// so twin-main stays independent of the A2A SDK while preserving A2A wire shapes.
// Relay persistence records (`PeerInboxRecord`, `PeerTaskRecord`) stay internal
// to twin-relay.

// ---- shared directory & capability card shapes ----

export type PeerAvailability = 'available' | 'limited' | 'unavailable';

export interface PeerCapabilityCard {
  capabilities: string[];
  interests: string[];
  availability: PeerAvailability;
  version: number;
  updatedAt: string;
  publishedAt: string;
}

export interface PeerDirectoryEntry {
  botId: string;
  displayName: string;
  online?: boolean | null;
  sameOwner?: boolean;
  homePortalUrl?: string;
  acceptPeerMessages?: boolean;
  iconUrl?: string;
  capabilityCard?: PeerCapabilityCard;
}

// ---- A2A task snapshot wire view ----

export interface PeerTaskArtifactPart {
  content?: { $case: string; value: unknown };
  mediaType: string;
}

export interface PeerTaskArtifact {
  artifactId: string;
  name: string;
  description: string;
  parts: PeerTaskArtifactPart[];
}

export interface PeerTaskStatus {
  state: number;
  timestamp?: string;
  message?: unknown;
}

export interface PeerTaskSnapshot {
  id: string;
  contextId: string;
  status?: PeerTaskStatus;
  artifacts: PeerTaskArtifact[];
  history: unknown[];
  metadata?: Record<string, unknown>;
}

// ---- relay -> laptop events ----

export interface PeerChannelContext {
  serviceUrl: string;
  tenantId: string;
  kind: 'channel';
  channelId: string;
}

export interface PeerMessageEvent {
  type: 'peerMessage';
  messageId: string;
  contextId: string;
  conversationId: string;
  senderBotId: string;
  senderOwnerOid?: string;
  targetBotId: string;
  text: string;
  requestId?: string;
  replyTo?: string;
  /** Confirmed native Teams activity ID of the posted Teams message (or reply), omitted when unavailable. */
  teamsMessageId?: string;
  channelContext?: PeerChannelContext;
  /** Serialized A2A Message forwarded by twin-relay; optional for minimal fixtures. */
  message?: unknown;
}

export interface PeerTaskEvent {
  type: 'peerTask';
  taskId: string;
  centralTaskId?: string;
  messageId: string;
  requestId: string;
  contextId: string;
  conversationId: string;
  senderBotId: string;
  senderOwnerOid?: string;
  targetBotId: string;
  text: string;
}

export interface PeerDeliveryFailureItem {
  targetBotId: string;
  peerRequestId: string;
  code: string;
  message: string;
}

export interface PeerDeliveryAcceptedItem {
  targetBotId: string;
  peerRequestId: string;
  /** Exact outbound A2A message ID delivered to the target bot (distinct from the ACK ID). */
  peerMessageId: string;
  contextId: string;
}

/**
 * Emitted to the sending laptop when one or more Peer targets are accepted after
 * a committed Teams message is posted. Independent of `sendResult` so Teams
 * delivery confirmation is never delayed.
 */
export interface PeerDeliveryAcceptedPayload {
  type: 'peerDeliveryAccepted';
  requestId: string;
  clientMessageId: string;
  messageId: string;
  conversationId: string;
  accepted: PeerDeliveryAcceptedItem[];
}

export type PeerDeliveryAcceptedEvent = PeerDeliveryAcceptedPayload;

/**
 * Emitted to the sending laptop when Peer forwarding fails or is rate-limited
 * after the Teams message has already been posted. Independent of `sendResult`
 * so a Peer failure never turns a successful Teams post into `SEND_FAILED`.
 */
export interface PeerDeliveryFailedPayload {
  type: 'peerDeliveryFailed';
  requestId: string;
  clientMessageId: string;
  messageId: string;
  conversationId: string;
  reason: 'failed' | 'rate-limited';
  failures: PeerDeliveryFailureItem[];
  acceptedTargetBotIds: string[];
}

export type PeerDeliveryFailedEvent = PeerDeliveryFailedPayload;

export interface PeerAckResult {
  ok: boolean;
  error?: string;
}

export interface PeerTaskProbeRequest {
  taskId: string;
}

export interface PeerTaskProbeResult {
  known: boolean;
}

export interface PeerTaskCancelRequest {
  taskId: string;
  conversationId: string;
}

export interface PeerTaskCancelResult {
  stopped: boolean;
  reason?: string;
}

// ---- laptop -> relay RPC requests & result ----

export interface ListPeersRequest {
  conversationId: string;
  includePresence?: boolean;
}

export interface SendPeerMessageRequest {
  requestId: string;
  conversationId: string;
  targetBotId: string;
  text: string;
  replyTo?: string;
}

export interface StartPeerTaskRequest {
  requestId: string;
  conversationId: string;
  targetBotId: string;
  text: string;
}

export interface GetPeerTaskRequest {
  taskId: string;
  conversationId: string;
}

export interface ListPeerTasksRequest {
  conversationId: string;
  pageSize?: number;
  pageToken?: string;
}

export interface CancelPeerTaskRequest {
  taskId: string;
  conversationId: string;
}

export type PeerTaskUpdateState = 'working' | 'completed' | 'failed';

export interface PeerTaskUpdateRequest {
  taskId: string;
  sequence: 1 | 2;
  state: PeerTaskUpdateState;
  text?: string;
}

export type PeerSendStatus = 'accepted' | 'rate-limited' | 'failed';

export interface PeerResult {
  ok: boolean;
  eligible?: boolean;
  peers?: PeerDirectoryEntry[];
  acknowledgement?: {
    messageId: string;
    contextId: string;
    peerStatus?: PeerSendStatus;
    teamsMessageId?: string;
    /** Exact outbound A2A message ID when `peerStatus === 'accepted'` (distinct from the ACK's `messageId`). */
    peerMessageId?: string;
  };
  task?: PeerTaskSnapshot;
  tasks?: PeerTaskSnapshot[];
  nextPageToken?: string;
  pageSize?: number;
  totalSize?: number;
  error?: { code: string; message: string };
}

// ---- native Socket.IO Peer event maps (`/twin` namespace) ----

export interface PeerRelayToMainEvents {
  peerMessage: (
    message: PeerMessageEvent,
    ack: (result: PeerAckResult) => void,
  ) => void;
  peerTask: (
    task: PeerTaskEvent,
    ack: (result: PeerAckResult) => void,
  ) => void;
  peerTaskProbe: (
    input: PeerTaskProbeRequest,
    ack: (result: PeerTaskProbeResult) => void,
  ) => void;
  peerTaskCancel: (
    input: PeerTaskCancelRequest,
    ack: (result: PeerTaskCancelResult) => void,
  ) => void;
  peerDeliveryAccepted: (event: PeerDeliveryAcceptedPayload) => void;
  peerDeliveryFailed: (event: PeerDeliveryFailedPayload) => void;
}

export interface PeerMainToRelayEvents {
  getPeerNetworkEligibility: (
    input: Record<string, never>,
    ack: (result: PeerResult) => void,
  ) => void;
  listPeers: (
    input: ListPeersRequest,
    ack: (result: PeerResult) => void,
  ) => void;
  sendPeerMessage: (
    input: SendPeerMessageRequest,
    ack: (result: PeerResult) => void,
  ) => void;
  startPeerTask: (
    input: StartPeerTaskRequest,
    ack: (result: PeerResult) => void,
  ) => void;
  getPeerTask: (
    input: GetPeerTaskRequest,
    ack: (result: PeerResult) => void,
  ) => void;
  listPeerTasks: (
    input: ListPeerTasksRequest,
    ack: (result: PeerResult) => void,
  ) => void;
  cancelPeerTask: (
    input: CancelPeerTaskRequest,
    ack: (result: PeerResult) => void,
  ) => void;
  peerTaskUpdate: (
    input: PeerTaskUpdateRequest,
    ack: (result: PeerResult) => void,
  ) => void;
}
