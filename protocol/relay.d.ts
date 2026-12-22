// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Shared core wire contracts exchanged over the `/twin` Socket.IO namespace
// between twin-main (laptop agent) and twin-relay (shared Relay).
//
// Type-only declarations: zero runtime imports or transport dependencies.
// Peer contracts live separately (tracked in #1594). Optional/internal
// subsystems (DevTunnel/HTTP proxy, Wiki proposals, Memory approval cards,
// Terminus, Super Session, Dream) remain intact in their owning modules and are
// intentionally outside this core protocol refactor; Relay internal state
// (e.g. BufferedActivity) stays local to twin-relay.

// ---- shared value types ----

/** Short-lived Bot Framework connector token carried outside `activity`. */
export interface AttachmentToken {
  token: string;
  expiresAt?: string;
}

/** Explicit physical chat address; `conversationId` stays the authenticated parent ref. */
export interface ChatThreadTarget {
  chatId: string;
  rootMessageId?: string;
}

export interface RelayRecipient {
  id: string;
  name?: string;
}

// ---- handshake ----

/**
 * Socket.IO handshake `auth` payload sent by twin-main on `/twin`.
 *
 * `tokenType` note: the current Relay namespace accepts an omitted discriminator
 * (standard AAD access token) or `'wam-session'`; explicit `'oidc'` is currently
 * rejected with `INVALID_TOKEN`.
 */
export interface HandshakeAuth {
  token: string;
  tokenType?: 'oidc' | 'wam-session';
  botAppId: string;
  /** Client software version (informational, not protocol-version negotiation). */
  version: string;
  /** Advertised capability tokens the portal/relay feature-detects (e.g. `update`). */
  caps: string[];
  /** Opaque local receipt-store identity for activity-ack-v1; never an authorization claim. */
  activityStoreId?: string;
  machineName?: string;
  tunnelUrl?: string;
}

/** Optional capabilities advertised by the Relay on connect (`relayCapabilities`). */
export type RelayCapabilitiesPayload = string[];

// ---- relay -> laptop ----

export interface ActivityPayload<TActivity = unknown> {
  /** Stable across retries, including non-message events that reuse Teams IDs. */
  deliveryId?: string;
  workspaceWikiPublicSource?: true;
  type: 'activity';
  /** Bot Framework activity.id (or synthetic id if missing). Idempotency key. */
  id: string;
  /** ISO timestamp captured when relay received the activity. */
  receivedAt: string;
  /** Serialized Bot Framework activity JSON forwarded by the relay. */
  activity: TActivity;
  /** Short-lived Bot Framework connector token, present ONLY when the activity
   *  carries downloadable image attachment(s). Kept OUTSIDE `activity` so it is
   *  never persisted to the laptop's durable inbound-payload log. (#54) */
  attachmentToken?: AttachmentToken;
}

export type KickReason =
  | 'NEW_CONNECTION'
  | 'INVALID_TOKEN'
  | 'NOT_OWNER'
  | 'SHUTDOWN'
  | 'BOT_DISABLED'
  | 'ADMIN_KICK'
  | 'DEPROVISIONED'
  | 'AUTH_POLICY_CHANGED';

export interface KickPayload {
  type: 'kick';
  reason: KickReason;
}

export interface PongPayload {
  type: 'pong';
  /** Echoed from the corresponding ping. */
  ts: number;
  /** Relay's wall-clock when it answered. */
  serverTs: number;
}

/** Out-of-band control command pushed from the Relay to a connected agent. */
export interface CommandPayload {
  type: 'command';
  /** Correlates with the agent's best-effort `commandResult` ack. */
  requestId: string;
  /** The control verb. Only `update` today; feature-detected via `auth.caps`. */
  command: 'update';
}

/** Wire payload emitted on `botProfile` to synchronize display name and icon. */
export interface BotProfileSyncPayload {
  displayName: string;
  iconColorBase64?: string;
  teamsAppVersion?: string;
  teamsAppUpdateReason?: 'branding' | 'manifest';
  updatedAt: number;
}

export type RelaySendErrorCode =
  | 'MISSING_SERVICE_URL'
  | 'BAD_REQUEST'
  | 'SEND_FAILED'
  | 'NO_CONVERSATION_REF';

export interface SendResultError<Code extends string = string> {
  code: Code;
  message: string;
  connectorCode?: string;
  httpStatus?: number;
  retryAfterMs?: number;
}

export interface SendResultPayload {
  type: 'sendResult';
  requestId: string;
  /** Teams resource id of the posted/updated/deleted/reacted message, on success. */
  messageId?: string;
  upstreamStatus?: number;
  error?: SendResultError<RelaySendErrorCode>;
}

/**
 * Local operation outcome consumed by twin-main callers.
 * Accepts Relay-returned `SendResultPayload` fields as well as client-local
 * errors such as `NOT_CONNECTED`, `TIMEOUT`, and `RELAY_UPGRADE_REQUIRED`.
 */
export interface SendOperationResult {
  messageId?: string;
  upstreamStatus?: number;
  error?: SendResultError;
}

// ---- laptop -> relay ----

export interface PeerReplyToTarget {
  targetBotId: string;
  messageId: string;
}

export interface SendActivityPayload {
  type: 'sendActivity';
  /** Correlates with `sendResult`. */
  requestId: string;
  /** Stable laptop message identity. Reused only when retrying the same committed
   *  reply; Peer routing derives per-target idempotency keys from it. */
  clientMessageId?: string;
  /** Optional Peer reply correlation attached only to the matching mentioned bot. */
  peerReplyTo?: PeerReplyToTarget;
  /** Bot Framework conversation.id; relay looks up cached ConversationReference first. */
  conversationId: string;
  /** Bot Framework service URL captured by the laptop from the original activity. */
  serviceUrl: string;
  /** AAD tenantId of the conversation, if applicable. */
  tenantId?: string;
  /** Teams user receiving the reply, supplied by the laptop for cold-start fallback. */
  recipient?: RelayRecipient;
  /** Owner-friendly conversation label pushed into ref.conversation.name. */
  conversationName?: string;
  /** Physical chat address; `conversationId` identifies the authenticated parent ref. */
  chatThread?: ChatThreadTarget;
  /** Partial activity to post; relay passes it to ctx.sendActivity(). */
  activity: Record<string, unknown>;
}

export interface UpdateActivityPayload {
  type: 'updateActivity';
  /** Correlates with `sendResult`. */
  requestId: string;
  conversationId: string;
  /** Teams resource id of the message to update (from a prior `sendResult`). */
  messageId: string;
  serviceUrl: string;
  tenantId?: string;
  conversationName?: string;
  chatThread?: ChatThreadTarget;
  activity: Record<string, unknown>;
}

export interface DeleteActivityPayload {
  type: 'deleteActivity';
  /** Correlates with `sendResult`. */
  requestId: string;
  conversationId: string;
  /** Teams resource id of the message to delete (from a prior `sendResult`). */
  messageId: string;
  serviceUrl: string;
  tenantId?: string;
  conversationName?: string;
  chatThread?: ChatThreadTarget;
}

export interface ReactActivityPayload {
  type: 'reactActivity';
  /** Correlates with `sendResult`. */
  requestId: string;
  conversationId: string;
  /** Teams activity id of the message to react to. */
  activityId: string;
  /** Connector reaction-type string sent verbatim by the relay. */
  reactionType: string;
  /** `add` -> PUT, `remove` -> DELETE. Default `add`. */
  op?: 'add' | 'remove';
  serviceUrl: string;
  tenantId?: string;
  conversationName?: string;
}

export interface PingPayload {
  type: 'ping';
  ts: number;
}

export interface ReadMembersPayload {
  type: 'readMembers';
  requestId: string;
  conversationId: string;
  /** Raw rows considered, default 200; allowed range 50..500. Chats are nonpaged. */
  pageSize?: number;
  /** Opaque relay cursor, bound to this bot/conversation/page size. */
  continuationToken?: string;
}

export type MemberScope = 'chat' | 'team' | 'channel';

export interface ConversationMember {
  mri: string;
  displayName: string;
  aadOid?: string;
}

export interface MemberPageSummary {
  received: number;
  considered: number;
  skipped: number;
  bots: number;
}

export interface MembersResultError {
  code: string;
  message: string;
  retryAfterMs?: number;
}

export interface MembersResultPayload {
  type: 'membersResult';
  requestId: string;
  scope?: MemberScope;
  members?: ConversationMember[];
  /** Present on decoded pages; absent on older relays and whole-response failures. */
  memberPage?: MemberPageSummary;
  continuationToken?: string;
  error?: MembersResultError;
}

export interface ReadChannelMetadataPayload {
  conversationId: string;
}

export type ChannelNameStatus = 'available' | 'default' | 'missing';

export interface ChannelMetadata {
  teamId: string;
  teamName: string | null;
  channelId: string;
  channelName: string | null;
  channelNameStatus: ChannelNameStatus;
}

export interface ChannelMetadataResult {
  metadata?: ChannelMetadata;
  error?: { code: string; message: string };
}

/** Image attachment metadata forwarded with owner `/diagnose` Teams commands. */
export interface TeamsCommandAttachment {
  contentType: string;
  contentUrl?: string;
  name?: string;
}

/**
 * Relay -> Main callback RPC for native Teams slash / mention commands
 * (`teamsCommand`). Gated on Main's `teams-commands` capability (plus
 * `teams-command-images` for image attachments and `chat-threads-v1` for native
 * chat thread addressing).
 */
export interface TeamsCommandRequest {
  botAppId: string;
  tenantId: string;
  actorOid: string;
  conversationId: string;
  activityId: string;
  command: string;
  /** Absolute epoch-ms deadline computed by Relay (currently +120s). */
  deadline: number;
  ownerManualSetting?: true;
  attachments?: TeamsCommandAttachment[];
  attachmentToken?: AttachmentToken;
  chatId?: string;
  chatRootMessageId?: string;
}

/** Quick action button offered on a private command card or Console command output. */
export interface CommandQuickAction {
  label: string;
  command?: string;
  url?: string;
  group?: string;
  style?: 'default' | 'positive' | 'destructive';
  disabled?: boolean;
  cancel?: boolean;
}

/**
 * Callback payload returned by twin-main for `teamsCommand`.
 * Relay validates and renders `ok`, `text`, `markdown`, `preformatted`, and
 * optional Adaptive Card attachments (`card` / `actionCard`); optional local
 * metadata fields (`confirmationRequired`, `nativeCommandId`, `quickActions`,
 * `shareable`, `shared`) support Console and card-action continuity.
 */
export interface TeamsCommandReply {
  ok: boolean;
  text: string;
  markdown?: boolean;
  preformatted?: boolean;
  confirmationRequired?: boolean;
  nativeCommandId?: string;
  quickActions?: CommandQuickAction[];
  shareable?: boolean;
  shared?: { messageId?: string; at: number };
  card?: Record<string, unknown>;
  actionCard?: Record<string, unknown>;
  suggestedActions?: { to?: string[]; actions: Record<string, unknown>[] };
}

/**
 * Best-effort acceptance ack emitted back to the relay on `commandResult`.
 * Confirms receipt/start, not completion of an update or restart.
 */
export interface CommandResultPayload {
  type: 'commandResult';
  requestId: string;
  ok: boolean;
  error?: { code: string; message: string };
}

/**
 * Dev-tunnel URL report emitted on `reportTunnel` (null/empty clears).
 * Retained for compatibility with existing internal deployments; DevTunnel and
 * HTTP proxy tunneling are outside the core external protocol scope.
 */
export interface ReportTunnelPayload {
  tunnelId?: string | null;
  type?: 'reportTunnel';
  url: string | null;
}

/**
 * Generic ephemeral bot runtime state update emitted on `botState`.
 * Relay stores the latest sanitized JSON object per `(botAppId, topic)` in
 * memory and fans it out to owner-authenticated `/portal/api/events` SSE
 * streams without coupling Relay to client-specific schema fields.
 */
export interface BotStatePayload {
  type?: 'botState';
  topic: string;
  data: Record<string, unknown> | null;
}

// ---- native Socket.IO core event maps (`/twin` namespace) ----

/** Core Relay -> Main events over `/twin` (excludes Peer and optional internal extensions). */
export interface CoreRelayToMainEvents {
  activity: (payload: ActivityPayload, acknowledge?: (result: { ok: boolean }) => void) => void;
  sendResult: (payload: SendResultPayload) => void;
  membersResult: (payload: MembersResultPayload) => void;
  kick: (payload: KickPayload) => void;
  pong: (payload: PongPayload) => void;
  command: (payload: CommandPayload) => void;
  relayCapabilities: (caps: RelayCapabilitiesPayload) => void;
  botProfile: (payload: BotProfileSyncPayload) => void;
  teamsCommand: (
    request: TeamsCommandRequest,
    ack: (reply: TeamsCommandReply) => void,
  ) => void;
}

/** Core Main -> Relay events over `/twin` (excludes Peer and optional internal extensions). */
export interface CoreMainToRelayEvents {
  sendActivity: (payload: SendActivityPayload) => void;
  updateActivity: (payload: UpdateActivityPayload) => void;
  deleteActivity: (payload: DeleteActivityPayload) => void;
  reactActivity: (payload: ReactActivityPayload) => void;
  readMembers: (payload: ReadMembersPayload) => void;
  readChannelMetadata: (
    payload: ReadChannelMetadataPayload,
    ack: (result: ChannelMetadataResult) => void,
  ) => void;
  ping: (payload: PingPayload) => void;
  commandResult: (payload: CommandResultPayload) => void;
}
