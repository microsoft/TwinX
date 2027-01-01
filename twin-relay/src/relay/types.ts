// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// WS protocol payloads exchanged over the /twin Socket.IO namespace.
//
// Core wire declarations live in `protocol/relay.d.ts` and are re-exported
// here so existing twin-relay imports remain unchanged. Relay-internal types
// (BufferedActivity) stay local to this file.

export type {
  ActivityPayload,
  AttachmentToken,
  BotProfileSyncPayload,
  BotStatePayload,
  ChannelMetadata,
  ChannelMetadataResult,
  ChannelNameStatus,
  ChatThreadTarget,
  CommandPayload,
  CommandQuickAction,
  CommandResultPayload,
  ConversationMember,
  CoreMainToRelayEvents,
  CoreRelayToMainEvents,
  DeleteActivityPayload,
  HandshakeAuth,
  KickPayload,
  KickReason,
  MemberPageSummary,
  MemberScope,
  MembersResultError,
  MembersResultPayload,
  PeerReplyToTarget,
  PingPayload,
  PongPayload,
  ReactActivityPayload,
  ReadChannelMetadataPayload,
  ReadMembersPayload,
  RelayCapabilitiesPayload,
  RelayRecipient,
  RelaySendErrorCode,
  ReportTunnelPayload,
  SendActivityPayload,
  SendOperationResult,
  SendResultError,
  SendResultPayload,
  TeamsCommandAttachment,
  TeamsCommandReply,
  TeamsCommandRequest,
  UpdateActivityPayload,
} from '../../../protocol/relay.js';

export type {
  PeerDeliveryAcceptedItem,
  PeerDeliveryAcceptedPayload,
  PeerDeliveryFailedPayload,
  PeerDeliveryFailureItem,
  PeerMainToRelayEvents,
  PeerMessageEvent,
  PeerRelayToMainEvents,
  PeerResult,
  PeerSendStatus,
  PeerTaskCancelRequest,
  PeerTaskCancelResult,
  PeerTaskEvent,
  PeerTaskProbeRequest,
  PeerTaskProbeResult,
} from '../../../protocol/peer.js';

// ---- internal: in-memory buffer item ----

export interface BufferedActivity {
  ownerOid?: string;
  /** Once attempted, replay only to the same receipt store, never a legacy client. */
  storeId?: string;
  socketId?: string;
  notifyOffline?: boolean;
  /** True when buffered while offline or retained un-ACKed across a disconnect. */
  offlineBuffered?: boolean;
  workspaceWikiPublicSource?: true;
  id: string;
  activity: unknown;
  receivedAt: number;
  expiresAt: number;
  /** See ActivityPayload.attachmentToken. Carried so a buffered image message
   *  flushed after a (re)connect still ships the download token. (#54) */
  attachmentToken?: { token: string; expiresAt?: string };
}

// (Conversation references are cached via the SDK's
// `activity.getConversationReference()` and stored as the SDK's
// `ConversationReference` type directly — no internal wrapper needed.)
