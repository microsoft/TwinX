// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// conversations table — registry of Teams chats Twin has seen, plus the
// Agent binding (since v2). One conversation is bound to exactly one Agent
// at a time; rebinding archives the prior SDK session id.

import type { Database } from 'better-sqlite3';
import { getLogger } from '../log.js';
import { z } from 'zod';
import { AAD_OBJECT_ID_PATTERN } from './global-users.js';
import { createHash, randomUUID } from 'node:crypto';
import { channelScopeId, isChannelScopeId, isChannelThread } from '../teams-channel-id.js';
import type { ContextTierLevel, ReasoningEffortLevel } from '../agent-files/index.js';
import type { ProgressVisibility } from '../config.js';
export { channelScopeId, isChannelScopeId, isChannelThread } from '../teams-channel-id.js';

const conversationLog = getLogger('conversations');

export function isPersonalChatScopeId(id: string): boolean {
  return id.startsWith('twin.personal.');
}

const PERSONAL_TASK_THREAD_PREFIX = 'twin.personal-task.';

export function personalTaskConversationId(handoffEventId: string): string {
  return `${PERSONAL_TASK_THREAD_PREFIX}${encodeURIComponent(handoffEventId)}`;
}

export function isPersonalTaskConversationId(id: string): boolean {
  return id.startsWith(PERSONAL_TASK_THREAD_PREFIX);
}

export interface PersonalChatIdentity {
  tenantId: string;
  botAppId: string;
  appId?: string;
  userId: string;
}

export function personalChatKey(identity: PersonalChatIdentity): string {
  const ids = [identity.tenantId, identity.botAppId, identity.userId];
  if (ids.some(value => !AAD_OBJECT_ID_PATTERN.test(value))) {
    throw new Error('Personal chat identity requires tenant, bot and user AAD IDs.');
  }
  return JSON.stringify(ids.map(value => value.toLowerCase()));
}

function normalizedPersonalChatKey(key: string): string {
  const ids = z.array(z.string().regex(AAD_OBJECT_ID_PATTERN)).parse(JSON.parse(key));
  if (ids.length !== 3 && ids.length !== 4) throw new Error('Invalid stored personal chat identity');
  return personalChatKey({ tenantId: ids[0], botAppId: ids[1], userId: ids.at(-1)! });
}

export class PersonalChatIdentityConflict extends Error {}

const SHARED_CONFIG_COLUMNS = [
  'enabled', 'enable_initialized', 'agent_id', 'context_prompt', 'model', 'reasoning_effort', 'context_tier',
  'agent_mode',
  'allowed_sub_agents_json',
  'enabled_builtin_mcp_json', 'enabled_builtin_mcp_tools_json', 'enabled_plugins_json', 'copilot_connectors_enabled', 'subagent_tracker_enabled',
  'main_agent_tracker_enabled', 'main_agent_tracker_visibility',
  'message_processing_mode', 'steering_profile', 'channel_workspace_enabled', 'channel_workspace_override', 'channel_memory_enabled', 'channel_memory_override',
  'owner_personal_setup_state', 'owner_personal_setup_card_json',
] as const;

export const CONVERSATION_AGENT_MODES = ['interactive', 'autopilot'] as const;
export type ConversationAgentMode = (typeof CONVERSATION_AGENT_MODES)[number];

export function isConversationAgentMode(value: unknown): value is ConversationAgentMode {
  return value === 'interactive' || value === 'autopilot';
}

export const channelMetadataSchema = z.object({
  teamId: z.string().regex(AAD_OBJECT_ID_PATTERN),
  teamName: z.string().trim().min(1).max(1024).nullable(),
  channelId: z.string().min(1).max(2048),
  channelName: z.string().trim().min(1).max(1024).nullable(),
  channelNameStatus: z.enum(['available', 'default', 'missing']),
  fetchedAt: z.number().int().nonnegative(),
}).refine(m => (m.channelNameStatus === 'available') === (m.channelName !== null));
export type ChannelMetadata = z.infer<typeof channelMetadataSchema>;

export type MessageProcessingMode = 'sequential' | 'steering';
export type SteeringProfile = 'open' | 'guarded';
export type GuardrailReviewState = 'pending' | 'applied' | 'ignored' | 'not_required';
export type OwnerPersonalSetupState = 'pending' | 'applied' | 'ignored' | 'not_required';

// ── Channel scope helpers ────────────────────────────────────────────────────
// A Teams CHANNEL thread has a conversation id like
// `19:<channel>@thread.<tacv2|skype>;messageid=<root>` — one id per thread. The bare
// channel ID (no `;messageid=`) is the CHANNEL-SCOPE id: a
// single config-holder row per channel. Per-chat config (allowlist, tracker,
// context, MCP, enable, agent) is controlled at the channel scope and
// inherited by every thread; threads carry conversation/session, not config.
// Owner 1:1 message threads use a Twin-owned logical suffix on the opaque
// Bot Framework conversation id. The suffix is never accepted from Teams as
// identity proof; it is derived from the validated reply-chain root.

const PERSONAL_MESSAGE_THREAD = /^(a:.+);messageid=(\d+)$/;

export function personalMessageThreadConversationId(parentId: string, rootMessageId: string): string | undefined {
  if (!parentId.startsWith('a:') || parentId.includes(';messageid=') || !/^\d+$/.test(rootMessageId)) {
    return undefined;
  }
  return `${parentId};messageid=${rootMessageId}`;
}

export function personalMessageThreadParentId(id: string): string | null {
  return PERSONAL_MESSAGE_THREAD.exec(id)?.[1] ?? null;
}

const CHAT_THREAD_ID = /^twin\.chat-thread\.([A-Za-z0-9_-]+)\.(\d+)$/;

/** Deterministic conversation ID for a Teams chat message thread rooted at `rootMessageId`. */
export function chatThreadConversationId(
  parentId: string,
  parentKind: 'personal' | 'groupChat',
  rootMessageId: string,
): string | undefined {
  if (!parentId || !/^\d+$/.test(rootMessageId)) return undefined;
  if (parentKind === 'personal') {
    return personalMessageThreadConversationId(parentId, rootMessageId)
      ?? `twin.chat-thread.${Buffer.from(parentId).toString('base64url')}.${rootMessageId}`;
  }
  return `twin.chat-thread.${Buffer.from(parentId).toString('base64url')}.${rootMessageId}`;
}

export function chatThreadParentId(id: string): string | null {
  const encoded = CHAT_THREAD_ID.exec(id)?.[1];
  if (!encoded) return null;
  const decoded = Buffer.from(encoded, 'base64url').toString('utf8');
  return decoded || null;
}

/** Teams conversation scope used for Peer directory reads and cached mention targets. */
export function peerDirectoryConversationId(id: string, chatParentId?: string | null): string {
  if (chatParentId) return chatParentId;
  const chatParent = /^twin\.chat-thread\.([A-Za-z0-9_-]+)\./.exec(id)?.[1];
  if (chatParent) return Buffer.from(chatParent, 'base64url').toString('utf8');
  const personalParent = personalMessageThreadParentId(id);
  if (personalParent) return personalParent;
  const scope = channelScopeId(id);
  if (scope && (scope.endsWith('@thread.tacv2') || isPendingChannelThread(id))) return scope;
  return id;
}

/** Local roster owner, including before an inbound conversation row exists. */
export function memberConversationId(id: string): string {
  const chatParent = /^twin\.chat-thread\.([A-Za-z0-9_-]+)\./.exec(id)?.[1];
  if (chatParent) return Buffer.from(chatParent, 'base64url').toString('utf8');
  const personalParent = personalMessageThreadParentId(id);
  if (personalParent) return personalParent;
  const scope = channelScopeId(id);
  return scope && isChannelScopeId(scope) ? scope : id;
}

const PENDING_THREAD_PREFIX = 'twin.pending.';

/** Stable logical thread id used before Teams returns the real root message id. */
export function pendingChannelThreadId(channelId: string, occurrenceId: string): string {
  return `${channelId};messageid=${PENDING_THREAD_PREFIX}${encodeURIComponent(occurrenceId)}`;
}

/** The occurrence encoded in a provisional thread id, or null for real threads. */
export function pendingThreadOccurrenceId(id: string, kind?: string): string | null {
  const scope = channelScopeId(id, kind);
  if (!scope) return null;
  const suffix = id.slice(scope.length + ';messageid='.length);
  if (!suffix.startsWith(PENDING_THREAD_PREFIX)) return null;
  try {
    return decodeURIComponent(suffix.slice(PENDING_THREAD_PREFIX.length));
  } catch {
    return null;
  }
}

export function isPendingChannelThread(id: string, kind?: string): boolean {
  return pendingThreadOccurrenceId(id, kind) !== null;
}

/** A short, single-line topic label for a channel THREAD, derived from its
 *  opening message body — Teams gives threads no title, so the first post is
 *  the closest thing to one. Strips `<at>…</at>` mention pills + collapses
 *  whitespace; truncated to 60 chars. Returns undefined for empty /
 *  whitespace-only input so callers can fall back to the channel name. */
export function threadTopicSnippet(text: string | null | undefined): string | undefined {
  if (!text) return undefined;
  const oneLine = text
    .replace(/<at\b[^>]*>.*?<\/at>/gi, ' ')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&(amp|lt|gt|quot|#39);/g, (entity) => ({
      '&amp;': '&',
      '&lt;': '<',
      '&gt;': '>',
      '&quot;': '"',
      '&#39;': "'",
    })[entity] ?? ' ')
    .replace(/\s+/g, ' ')
    .trim();
  if (!oneLine) return undefined;
  const characters = Array.from(oneLine);
  return characters.length > 60 ? `${characters.slice(0, 59).join('')}\u2026` : oneLine;
}

export interface ConversationRow {
  id: string;
  chatParentId?: string | null;
  teamsChatId?: string | null;
  /** Child delivery root, or an observed personal main's native chain for command reconciliation. */
  chatRootMessageId?: string | null;
  collaborationPeerId?: string | null;
  collaborationParentId?: string | null;
  /** Physical native store, independent of lineage and retained across new-session. */
  sessionConfigDirectory?: string | null;
  personalScopeId?: string | null;
  displayName: string | null;
  /** Owner-set Twin Portal tab label. Never sent to Teams or the relay. */
  portalDisplayName: string | null;
  kind: 'personal' | 'groupChat' | 'channel' | 'unknown';
  serviceUrl: string;
  tenantId: string | null;
  teamsTeamId: string | null;
  channelMetadata: ChannelMetadata | null;
  threadTitle: string | null;
  threadTitleSource: 'subject' | 'root-message' | null;
  firstSeenAt: number;
  lastEventAt: number | null;
  /** Last successful roster refresh; getEffective() inherits the channel root's marker. */
  membersFetchedAt: number | null;
  enabled: 0 | 1;
  /** Bound agent id; null only for legacy rows before migration v2 backfill. */
  agentId: string | null;
  /** Owner-set notes about this specific chat, mixed into the composed prompt. */
  contextPrompt: string | null;
  /** Working directory override; null inherits the bot's main-agent default. */
  workspaceDir: string | null;
  /** Per-chat/channel model override; null inherits the bot's main-agent default. */
  model: string | null;
  /** Per-chat/channel reasoning effort override; null inherits the bot's main-agent default. */
  reasoningEffort: ReasoningEffortLevel | null;
  /** Per-chat/channel context tier override; null inherits the bot's main-agent default. */
  contextTier: ContextTierLevel | null;
  /** Per-chat/channel persistent agentMode override (since v119); null inherits the bot default. */
  agentMode: ConversationAgentMode | null;
  /** Pre-defined Copilot agent for this chat; channel null uses its local default, then the SDK default. */
  agentName: string | null;
  /** Channel thread only: null inherits the channel, '' selects no custom agent. */
  sessionAgentName: string | null;
  /** Per-chat sub-agent allowlist (since v7). An explicit empty array `[]`
   *  means "no sub-agents allowed" and is the default for net-new chats
   *  (opt-in model — see upsertOnActivity). null = "use all currently
   *  enabled sub-agents", an explicit opt-in the owner turns on via the
   *  chat detail page's Sub-agents tab. The orchestrator and
   *  TestChatRegistry resolve this against `listSubAgents()` at worker
   *  spawn time. */
  allowedSubAgents: string[] | null;
  /** Per-chat opt-in (since v21, default false): when true, a LOCAL sub-agent
   *  dispatch in this chat posts a standalone code-driven Teams card that tracks
   *  the sub-agent's Copilot session. See ConversationsRepo.setSubagentTrackerEnabled. */
  subagentTrackerEnabled: boolean;
  /** Effective per-chat/channel/thread main-agent task card enabled override (since v112).
   *  null = inherit the bot default. Thread overrides take precedence over channel/chat. */
  mainAgentTrackerEnabled: boolean | null;
  /** Effective per-chat/channel/thread main-agent task card visibility override (since v112).
   *  null = inherit the bot default. Thread overrides take precedence over channel/chat. */
  mainAgentTrackerVisibility: ProgressVisibility | null;
  /** Own row's stored main-agent task card enabled override (null = inherit parent/bot). */
  mainAgentTrackerOwnEnabled?: boolean | null;
  /** Own row's stored main-agent task card visibility override (null = inherit parent/bot). */
  mainAgentTrackerOwnVisibility?: ProgressVisibility | null;
  /** Parent channel/chat override inherited by a thread (null when top-level or parent inherits bot). */
  mainAgentTrackerInheritedEnabled?: boolean | null;
  /** Parent channel/chat visibility override inherited by a thread. */
  mainAgentTrackerInheritedVisibility?: ProgressVisibility | null;
  /** Per-channel opt-in (default false): when true, this channel's agent gets
   *  the workspace file tools for the channel's own SharePoint shared folder.
   *  See ConversationsRepo.setChannelWorkspaceEnabled. */
  channelWorkspaceEnabled: boolean;
  workspaceMasterEnabled?: boolean;
  channelWorkspaceOverride: boolean | null;
  channelMemoryEnabled: boolean;
  channelMemoryOverride: boolean | null;
  /** Per-chat built-in MCP toggle (since v16). NULL = none enabled.
   *  New conversations snapshot the bot default. A JSON array (e.g. `["workiq"]`) lists
   *  the built-in MCP servers this chat enables. Resolved against the registry
   *  (`config/builtin-mcp-servers.json`) + the user's global MCP config at
   *  worker spawn. See ConversationsRepo.setEnabledBuiltinMcp. */
  enabledBuiltinMcp: string[] | null;
  enabledBuiltinMcpTools: Record<string, string[]> | null;
  enabledPlugins: string[] | null;
  /** Per-conversation override for GitHub Copilot Connectors (since v117).
   *  NULL = default off across all conversations (including Owner 1:1); true = on; false = off. */
  copilotConnectorsEnabled: boolean | null;
  /** Real AAD object id of whoever added the bot to this chat (since v18),
   *  captured from `conversationUpdate.from`. Compared to cfg.ownerOid to pick
   *  the initial `enabled` default. NULL until the relay resolves it (pre
   *  relay-deploy) — treated as non-owner / fail-closed. See markBotAdded. */
  addedByOid: string | null;
  /** Display name of whoever added the bot (since v18), for the console
   *  "Added by" column. NULL renders as a muted dash. */
  addedByName: string | null;
  /** Per-conversation message admission policy (since v39). Channel threads
   *  inherit this from the bare channel scope through getEffective().
   *  Supported creation paths explicitly default new rows to guarded steering;
   *  the legacy schema defaults remain unchanged for existing databases. */
  messageProcessingMode: MessageProcessingMode;
  outboundRaiEnabled: boolean;
  /** Steering behavior (since v42). Channel threads inherit this from the bare
   *  channel scope through getEffective(). */
  steeringProfile: SteeringProfile;
  /** First-mention guardrail setup review state (since v110). Inherited from
   *  the channel / chat scope through getEffective(). */
  guardrailReviewState: GuardrailReviewState;
  guardrailReviewCardJson: string | null;
  /** One-time Owner 1:1 opt-in setup card state (since v118). Inherited from
   *  the personal scope through getEffective(). */
  ownerPersonalSetupState: OwnerPersonalSetupState;
  ownerPersonalSetupCardJson: string | null;
  /** True when this conversation owns a persisted Copilot SDK session. */
  hasSession: boolean;
}

export interface ConversationUpsertInput {
  personalIdentity?: PersonalChatIdentity;
  /** True when the caller has already verified this personal 1:1 belongs to the bot owner
   *  (e.g. conversationUpdate before personalIdentity is available). */
  isOwnerPersonal?: boolean;
  teamsTeamId?: string;
  id: string;
  kind: ConversationRow['kind'];
  serviceUrl: string;
  tenantId?: string;
  /** Hint for first-seen rows; existing rows keep their stored displayName. */
  displayNameHint?: string;
  /** For a channel THREAD, the channel-scope (root) row's display name — the
   *  Teams channel name — kept separate from `displayNameHint` (the thread's
   *  own topic) so the scope row is never named after one thread's post.
   *  Ignored for non-channel conversations. */
  channelScopeNameHint?: string;
  /** Agent to bind first-seen rows to. Existing rows keep their binding. */
  defaultAgentId?: string;
}

interface RawConversationRow {
  chatParentId: string | null;
  teamsChatId: string | null;
  chatRootMessageId: string | null;
  collaborationPeerId: string | null;
  collaborationParentId: string | null;
  sessionConfigDirectory: string | null;
  personalScopeId: string | null;
  channelMetadataJson: string | null;
  threadTitle: string | null;
  threadTitleSource: ConversationRow['threadTitleSource'];
  teamsTeamId: string | null;
  id: string;
  displayName: string | null;
  portalDisplayName: string | null;
  kind: ConversationRow['kind'];
  serviceUrl: string;
  tenantId: string | null;
  firstSeenAt: number;
  lastEventAt: number | null;
  membersFetchedAt: number | null;
  enabled: 0 | 1;
  agentId: string | null;
  contextPrompt: string | null;
  workspaceDir: string | null;
  model: string | null;
  reasoningEffort: ReasoningEffortLevel | null;
  contextTier: ContextTierLevel | null;
  agentMode: string | null;
  agentName: string | null;
  sessionAgentName: string | null;
  allowedSubAgentsJson: string | null;
  subagentTrackerEnabled: number;
  mainAgentTrackerEnabled: number | null;
  mainAgentTrackerVisibility: string | null;
  channelWorkspaceEnabled: number;
  channelWorkspaceOverride: number | null;
  channelMemoryEnabled: number;
  channelMemoryOverride: number | null;
  enabledBuiltinMcpJson: string | null;
  enabledBuiltinMcpToolsJson: string | null;
  enabledPluginsJson: string | null;
  copilotConnectorsEnabled: number | null;
  addedByOid: string | null;
  addedByName: string | null;
  messageProcessingMode: MessageProcessingMode;
  outboundRaiEnabled: number;
  steeringProfile: SteeringProfile;
  guardrailReviewState: GuardrailReviewState;
  guardrailReviewCardJson: string | null;
  ownerPersonalSetupState: OwnerPersonalSetupState;
  ownerPersonalSetupCardJson: string | null;
  hasSession: number;
}

function hydrateConversation(row: RawConversationRow): ConversationRow {
  let allowedSubAgents: string[] | null = null;
  if (row.allowedSubAgentsJson) {
    try {
      const parsed = JSON.parse(row.allowedSubAgentsJson);
      if (Array.isArray(parsed) && parsed.every((x) => typeof x === 'string')) {
        allowedSubAgents = parsed as string[];
      }
    } catch {
      allowedSubAgents = null;
    }
  }
  let enabledBuiltinMcp: string[] | null = null;
  if (row.enabledBuiltinMcpJson) {
    try {
      const parsed = JSON.parse(row.enabledBuiltinMcpJson);
      if (Array.isArray(parsed) && parsed.every((x) => typeof x === 'string')) {
        enabledBuiltinMcp = parsed as string[];
      }
    } catch {
      enabledBuiltinMcp = null;
    }
  }
  let enabledBuiltinMcpTools: Record<string, string[]> | null = null;
  if (row.enabledBuiltinMcpToolsJson != null) {
    try {
      enabledBuiltinMcpTools = z.record(z.string(), z.array(z.string())).parse(JSON.parse(row.enabledBuiltinMcpToolsJson));
    } catch {
      conversationLog.error('invalid MCP tool settings; disabling built-ins', { conversationId: row.id });
      enabledBuiltinMcp = [];
    }
  }
  return {
    id: row.id,
    chatParentId: row.chatParentId,
    teamsChatId: row.teamsChatId,
    chatRootMessageId: row.chatRootMessageId,
    collaborationPeerId: row.collaborationPeerId,
    collaborationParentId: row.collaborationParentId,
    sessionConfigDirectory: row.sessionConfigDirectory,
    personalScopeId: row.personalScopeId,
    displayName: row.displayName,
    portalDisplayName: row.portalDisplayName,
    kind: row.kind,
    serviceUrl: row.serviceUrl,
    tenantId: row.tenantId,
    teamsTeamId: row.teamsTeamId,
    channelMetadata: row.channelMetadataJson ? channelMetadataSchema.parse(JSON.parse(row.channelMetadataJson)) : null,
    threadTitle: row.threadTitle,
    threadTitleSource: row.threadTitleSource,
    firstSeenAt: row.firstSeenAt,
    lastEventAt: row.lastEventAt,
    membersFetchedAt: row.membersFetchedAt,
    enabled: row.enabled,
    agentId: row.agentId,
    contextPrompt: row.contextPrompt,
    workspaceDir: row.workspaceDir,
    model: row.model,
    reasoningEffort: row.reasoningEffort,
    contextTier: row.contextTier,
    agentMode: isConversationAgentMode(row.agentMode) ? row.agentMode : null,
    agentName: row.agentName,
    sessionAgentName: row.sessionAgentName,
    allowedSubAgents,
    subagentTrackerEnabled: Number(row.subagentTrackerEnabled) === 1,
    mainAgentTrackerEnabled: row.mainAgentTrackerEnabled === null ? null : Number(row.mainAgentTrackerEnabled) === 1,
    mainAgentTrackerVisibility: row.mainAgentTrackerVisibility === 'owner' || row.mainAgentTrackerVisibility === 'public'
      ? row.mainAgentTrackerVisibility : null,
    channelWorkspaceEnabled: Number(row.channelWorkspaceEnabled) === 1,
    channelWorkspaceOverride: row.channelWorkspaceOverride === null ? null : row.channelWorkspaceOverride === 1,
    channelMemoryEnabled: Number(row.channelMemoryEnabled) === 1,
    channelMemoryOverride: row.channelMemoryOverride === null ? null : row.channelMemoryOverride === 1,
    enabledBuiltinMcp,
    enabledBuiltinMcpTools,
    enabledPlugins: z.array(z.string()).nullable().parse(JSON.parse(row.enabledPluginsJson ?? 'null')),
    copilotConnectorsEnabled: row.copilotConnectorsEnabled === null ? null : Number(row.copilotConnectorsEnabled) !== 0,
    addedByOid: row.addedByOid,
    addedByName: row.addedByName,
    messageProcessingMode: row.messageProcessingMode,
    outboundRaiEnabled: Number(row.outboundRaiEnabled) === 1,
    steeringProfile: row.steeringProfile,
    guardrailReviewState: row.guardrailReviewState ?? 'not_required',
    guardrailReviewCardJson: row.guardrailReviewCardJson ?? null,
    ownerPersonalSetupState: row.ownerPersonalSetupState ?? 'not_required',
    ownerPersonalSetupCardJson: row.ownerPersonalSetupCardJson ?? null,
    hasSession: Number(row.hasSession) === 1,
  };
}

const SELECT_COLUMNS = `id, chat_parent_id as chatParentId, teams_chat_id as teamsChatId,
       chat_root_message_id as chatRootMessageId,
       personal_scope_id as personalScopeId, display_name as displayName, portal_display_name as portalDisplayName,
       kind, service_url as serviceUrl,
       tenant_id as tenantId, first_seen_at as firstSeenAt,
       teams_team_id as teamsTeamId,
       channel_metadata_json as channelMetadataJson, thread_title as threadTitle, thread_title_source as threadTitleSource,
       last_event_at as lastEventAt, members_fetched_at as membersFetchedAt, enabled, agent_id as agentId,
       context_prompt as contextPrompt,
       workspace_dir as workspaceDir,
       model,
       reasoning_effort as reasoningEffort,
       context_tier as contextTier,
       agent_mode as agentMode,
       agent_name as agentName,
       session_agent_name as sessionAgentName,
       collaboration_peer_id as collaborationPeerId,
       collaboration_parent_id as collaborationParentId,
       session_config_directory as sessionConfigDirectory,
       allowed_sub_agents_json as allowedSubAgentsJson,
       subagent_tracker_enabled as subagentTrackerEnabled,
       main_agent_tracker_enabled as mainAgentTrackerEnabled,
       main_agent_tracker_visibility as mainAgentTrackerVisibility,
       channel_workspace_enabled as channelWorkspaceEnabled,
       channel_workspace_override as channelWorkspaceOverride,
       channel_memory_enabled as channelMemoryEnabled,
       channel_memory_override as channelMemoryOverride,
       enabled_builtin_mcp_json as enabledBuiltinMcpJson,
       enabled_builtin_mcp_tools_json as enabledBuiltinMcpToolsJson,
       enabled_plugins_json as enabledPluginsJson,
       copilot_connectors_enabled as copilotConnectorsEnabled,
       added_by_oid as addedByOid,
       added_by_name as addedByName,
       message_processing_mode as messageProcessingMode,
       outbound_rai_enabled as outboundRaiEnabled,
       steering_profile as steeringProfile,
       guardrail_review_state as guardrailReviewState,
       guardrail_review_card_json as guardrailReviewCardJson,
       owner_personal_setup_state as ownerPersonalSetupState,
       owner_personal_setup_card_json as ownerPersonalSetupCardJson,
       EXISTS (
         SELECT 1 FROM conversation_sessions
          WHERE conversation_sessions.conversation_id = conversations.id
       ) as hasSession`;

export class ConversationsRepo {
  onKnowledgeChanged?: () => void;
  private unresolvedPersonalIds: ReadonlySet<string> = new Set();
  private personalKeysNormalized = false;
  private channelAgentDefaults: Record<string, string> = {};
  private autoEnabledBuiltinMcp: string[] = [];
  private ownerOid: string | null = null;
  private autoMemoryEnabled = false;
  private channelWorkspaceDefault = false;
  private workspaceEnabled = true;
  constructor(private readonly db: Database, defaults: unknown = {}) {
    this.setChannelAgentDefaults(defaults);
  }

  setChannelAgentDefaults(defaults: unknown): void {
    if (typeof defaults !== 'object' || defaults === null || Array.isArray(defaults)) {
      throw new Error('local-overrides channelAgentDefaults must be a map of channel IDs to agent names');
    }
    const next: Record<string, string> = {};
    for (const [id, name] of Object.entries(defaults)) {
      if (!isChannelScopeId(id) || typeof name !== 'string' || !name.trim()) {
        throw new Error(`Invalid channelAgentDefaults entry for ${id}`);
      }
      next[id] = name.trim();
    }
    this.channelAgentDefaults = next;
  }

  getChannelAgentDefaults(): Record<string, string> {
    return { ...this.channelAgentDefaults };
  }

  getAutoEnabledBuiltinMcp(): string[] {
    return [...this.autoEnabledBuiltinMcp];
  }

  setAutoEnabledBuiltinMcp(ids: string[]): void {
    this.autoEnabledBuiltinMcp = [...ids];
  }

  setOwnerOid(ownerOid: string | null): void {
    this.ownerOid = ownerOid ? ownerOid.toLowerCase() : null;
    if (this.ownerOid) this.backfillUnconfiguredOwnerPersonalWorkiq();
  }

  private isOwnerPersonalKey(key: string | null): boolean {
    if (!this.ownerOid || !key) return false;
    try {
      const ids = JSON.parse(key);
      return Array.isArray(ids) && typeof ids.at(-1) === 'string' && ids.at(-1).toLowerCase() === this.ownerOid;
    } catch {
      return false;
    }
  }

  /** True when the given conversation/scope belongs to the bot owner's 1:1
   *  personal chat, using persisted personal identity keys or `added_by_oid`. */
  isOwnerPersonalScope(id: string): boolean {
    if (!this.ownerOid) return false;
    const scopeId = this.configScopeId(id);
    const row = this.db.prepare(
      `SELECT id, kind, personal_chat_key as personalChatKey, added_by_oid as addedByOid
         FROM conversations
        WHERE id = ?`,
    ).get(scopeId) as {
      id: string;
      kind: string;
      personalChatKey: string | null;
      addedByOid: string | null;
    } | undefined;
    if (!row || row.kind !== 'personal') return false;
    if (this.isOwnerPersonalKey(row.personalChatKey)) return true;
    if (row.addedByOid && row.addedByOid.toLowerCase() === this.ownerOid) return true;
    if (isPersonalChatScopeId(scopeId)) {
      const children = this.db.prepare(
        `SELECT personal_chat_key as personalChatKey, added_by_oid as addedByOid
           FROM conversations
          WHERE personal_scope_id = ?`,
      ).all(scopeId) as Array<{ personalChatKey: string | null; addedByOid: string | null }>;
      return children.some((c) => this.isOwnerPersonalKey(c.personalChatKey)
        || (!!c.addedByOid && c.addedByOid.toLowerCase() === this.ownerOid));
    }
    return false;
  }

  /** Enable WorkIQ by default for existing Owner 1:1 conversations that have never
   *  explicitly configured MCP (`enabled_builtin_mcp_json IS NULL`). Explicit opt-outs
   *  (`[]`), custom lists, and all non-Owner-1:1 conversations are never modified. */
  private backfillUnconfiguredOwnerPersonalWorkiq(): void {
    if (!this.ownerOid) return;
    const defaultJson = this.newConversationMcpJson(true);
    if (!defaultJson) return;
    this.db.transaction(() => {
      const rows = this.db.prepare(
        `SELECT id, personal_scope_id as personalScopeId, personal_chat_key as personalChatKey,
                added_by_oid as addedByOid, enabled_builtin_mcp_json as enabledBuiltinMcpJson
           FROM conversations
          WHERE kind = 'personal'`,
      ).all() as Array<{
        id: string;
        personalScopeId: string | null;
        personalChatKey: string | null;
        addedByOid: string | null;
        enabledBuiltinMcpJson: string | null;
      }>;
      const targetIds = new Set<string>();
      for (const row of rows) {
        const isOwner = this.isOwnerPersonalKey(row.personalChatKey)
          || (!!row.addedByOid && row.addedByOid.toLowerCase() === this.ownerOid);
        if (!isOwner) continue;
        if (row.personalScopeId) targetIds.add(row.personalScopeId);
        if (!isPersonalChatScopeId(row.id) && row.enabledBuiltinMcpJson === null) {
          targetIds.add(row.id);
        }
      }
      const updateNull = this.db.prepare(
        `UPDATE conversations SET enabled_builtin_mcp_json = ? WHERE id = ? AND enabled_builtin_mcp_json IS NULL`,
      );
      for (const id of targetIds) updateNull.run(defaultJson, id);
    })();
  }

  setAutoMemoryEnabled(enabled: boolean): void {
    this.autoMemoryEnabled = enabled;
    this.onKnowledgeChanged?.();
  }

  getAutoMemoryEnabled(): boolean { return this.autoMemoryEnabled; }

  getWorkspaceEnabled(): boolean { return this.workspaceEnabled; }

  setWorkspaceEnabled(enabled: boolean): void {
    this.workspaceEnabled = enabled;
    this.channelWorkspaceDefault = true;
    if (!enabled) this.db.prepare(`UPDATE wiki_capture_jobs SET payload=NULL,due_at=NULL,epoch=epoch+1,
      last_error='WORKSPACE_DISABLED' WHERE payload IS NOT NULL`).run();
    this.onKnowledgeChanged?.();
  }

  setChannelWorkspaceDefault(enabled: boolean): void {
    this.channelWorkspaceDefault = enabled;
    if (!enabled) this.db.prepare(`UPDATE wiki_capture_jobs SET payload=NULL,due_at=NULL,epoch=epoch+1,
      last_error='CAPTURE_DISABLED' WHERE payload IS NOT NULL AND EXISTS (
        SELECT 1 FROM conversations c WHERE c.id=json_extract(wiki_capture_jobs.payload,'$.channelId')
          AND c.channel_workspace_override IS NULL)`).run();
    this.onKnowledgeChanged?.();
  }

  private isOwnerPersonalInput(input: ConversationUpsertInput): boolean {
    if (input.kind !== 'personal') return false;
    if (input.isOwnerPersonal === true) return true;
    return !!this.ownerOid
      && !!input.personalIdentity?.userId
      && input.personalIdentity.userId.toLowerCase() === this.ownerOid;
  }

  private newConversationMcpJson(_ownerPersonal = false): string | null {
    return this.autoEnabledBuiltinMcp.length ? JSON.stringify(this.autoEnabledBuiltinMcp) : null;
  }

  effectiveAgentName(conv: ConversationRow): string | null {
    return conv.sessionAgentName === null ? conv.agentName : conv.sessionAgentName || null;
  }

  configScopeId(id: string): string {
    const conv = this.get(id);
    if (conv?.chatParentId) return this.configScopeId(conv.chatParentId);
    return conv?.personalScopeId ?? channelScopeId(id, conv?.kind) ?? id;
  }

  recordChatAddress(id: string, chatId: string, rootMessageId?: string): void {
    if (!/^19:[^;\s]+@(?:thread\.v2|unq\.gbl\.spaces)$/.test(chatId)
      || rootMessageId !== undefined && !/^\d+$/.test(rootMessageId)) throw new Error('Invalid Teams chat address');
    const conv = this.get(id);
    if (!conv || !['personal', 'groupChat'].includes(conv.kind) || conv.chatParentId
      || conv.teamsChatId && conv.teamsChatId !== chatId) throw new Error('Chat address conflicts with this conversation');
    this.db.prepare(`UPDATE conversations SET teams_chat_id = ?,
      chat_root_message_id = CASE WHEN kind = 'personal' AND ? IS NOT NULL THEN ? ELSE chat_root_message_id END
      WHERE id = ?`).run(chatId, rootMessageId ?? null, rootMessageId ?? null, id);
  }

  chatThreadByAddress(chatId: string, rootMessageId: string): ConversationRow | null {
    const row = this.db.prepare(`SELECT ${SELECT_COLUMNS} FROM conversations
      WHERE chat_parent_id IS NOT NULL AND teams_chat_id = ? AND chat_root_message_id = ?`)
      .get(chatId, rootMessageId) as RawConversationRow | undefined;
    return row ? hydrateConversation(row) : null;
  }

  createChatThread(parentId: string, chatId: string, rootMessageId: string | null, title: string): ConversationRow {
    const parent = this.getEffective(parentId);
    if (!parent || parent.chatParentId || (parent.kind !== 'personal' && parent.kind !== 'groupChat')
      || parent.teamsChatId !== chatId || rootMessageId !== null && !/^\d+$/.test(rootMessageId)) {
      throw new Error('Thread requires its observed main chat and a valid root');
    }
    const existing = rootMessageId && this.chatThreadByAddress(chatId, rootMessageId);
    if (existing) {
      if (existing.chatParentId !== parentId) throw new Error('Thread already belongs to another main conversation');
      return this.getEffective(existing.id)!;
    }
    const id = rootMessageId
      ? chatThreadConversationId(parentId, parent.kind, rootMessageId)
      : `twin.chat-thread.${Buffer.from(parentId).toString('base64url')}.${randomUUID()}`;
    if (!id) throw new Error('Invalid chat thread address');
    this.upsertOnActivity({ id, kind: parent.kind, serviceUrl: parent.serviceUrl,
      tenantId: parent.tenantId ?? undefined, displayNameHint: title.slice(0, 120) || 'Thread' });
    this.db.prepare(`UPDATE conversations SET chat_parent_id = ?, teams_chat_id = ?, chat_root_message_id = ?,
      personal_scope_id = ?, owner_personal_setup_state = 'not_required' WHERE id = ?`)
      .run(parentId, chatId, rootMessageId, parent.personalScopeId ?? null, id);
    return this.getEffective(id)!;
  }

  bindChatThreadRoot(id: string, rootMessageId: string): void {
    const child = this.get(id);
    if (!child?.chatParentId || !/^\d+$/.test(rootMessageId)
      || child.chatRootMessageId && child.chatRootMessageId !== rootMessageId) throw new Error('Invalid chat-thread root binding');
    this.db.prepare('UPDATE conversations SET chat_root_message_id = ? WHERE id = ?').run(rootMessageId, id);
  }

  discardPendingChatThread(id: string): void {
    const child = this.get(id);
    if (!child?.chatParentId || child.chatRootMessageId) throw new Error('Only an unbound chat thread can be discarded');
    this.db.transaction(() => {
      this.db.prepare('DELETE FROM conversation_sessions WHERE conversation_id = ?').run(id);
      this.db.prepare('DELETE FROM conversations WHERE id = ?').run(id);
    })();
  }

  private chatConfigOwnerId(id: string): string {
    const conv = this.get(id);
    if (conv?.chatParentId) return this.chatConfigOwnerId(conv.chatParentId);
    return conv?.personalScopeId ?? id;
  }

  /** Only authenticated personal activity may establish the grouping identity. */
  recordPersonalIdentity(id: string, identity: PersonalChatIdentity): void {
    const key = personalChatKey(identity);
    const existing = this.db.prepare('SELECT kind, tenant_id AS tenantId, personal_chat_key AS key FROM conversations WHERE id = ?')
      .get(id) as { kind: string; tenantId: string | null; key: string | null } | undefined;
    if (!existing || existing.kind !== 'personal' || isPersonalChatScopeId(id)) {
      throw new Error(`Not a personal session: ${id}`);
    }
    if ((existing.tenantId && existing.tenantId.toLowerCase() !== identity.tenantId.toLowerCase())
      || (existing.key && normalizedPersonalChatKey(existing.key) !== key)) {
      conversationLog.error('personal chat identity conflict', {
        conversationId: id, existingTenantId: existing.tenantId, existingKey: existing.key, incomingKey: key,
      });
      throw new PersonalChatIdentityConflict(`Conflicting personal chat identity: ${id}`);
    }
    this.db.prepare('UPDATE conversations SET personal_chat_key = ? WHERE id = ?').run(key, id);
  }

  restorePersonalIdentities(id: string, identities: PersonalChatIdentity[]): boolean {
    try {
      this.db.transaction(() => {
        for (const identity of identities) this.recordPersonalIdentity(id, identity);
      })();
      return true;
    } catch (error) {
      if (!(error instanceof PersonalChatIdentityConflict)) throw error;
      conversationLog.warn('ambiguous archived personal chat left ungrouped', { conversationId: id });
      return false;
    }
  }

  /** Copy the latest existing settings once; only explicit membership changes after that. */
  initializePersonalScopes(excluded: ReadonlySet<string> = this.unresolvedPersonalIds): void {
    this.unresolvedPersonalIds = excluded;
    this.db.transaction(() => {
      if (!this.personalKeysNormalized) {
        const recorded = this.db.prepare(`SELECT id, personal_chat_key AS key FROM conversations
          WHERE personal_chat_key IS NOT NULL`).all() as { id: string; key: string }[];
        for (const row of recorded) {
          const key = normalizedPersonalChatKey(row.key);
          if (key !== row.key) {
            this.db.prepare('UPDATE conversations SET personal_chat_key = ? WHERE id = ?').run(key, row.id);
            conversationLog.info('personal chat identity normalized', { conversationId: row.id });
          }
        }
      }
      const keys = this.db.prepare(`SELECT DISTINCT personal_chat_key AS key FROM conversations
        WHERE personal_chat_key IS NOT NULL AND personal_scope_id IS NULL AND id NOT LIKE 'twin.personal.%'`)
        .all() as { key: string }[];
      for (const { key } of keys) {
        const members = (this.db.prepare(`SELECT id, personal_scope_id AS scopeId FROM conversations
          WHERE personal_chat_key = ? AND id NOT LIKE 'twin.personal.%'
          ORDER BY COALESCE(last_event_at, first_seen_at) DESC, first_seen_at DESC, id ASC`)
          .all(key) as { id: string; scopeId: string | null }[]).filter(row => !excluded.has(row.id));
        if (!members.length) continue;
        // Keep already-edited parents and their permissions, rather than recopying stale leaf settings.
        const parents = [...new Set(members.flatMap(row => row.scopeId ? [row.scopeId] : []))];
        if (parents.length > 1) {
          conversationLog.warn('multiple existing personal settings parents; preserving separate settings', { key, parents });
          continue;
        }
        const scopeId = parents[0] ?? `twin.personal.${createHash('sha256').update(key).digest('hex')}`;
        if (!this.get(scopeId)) {
          const source = members[0];
          const columns = SHARED_CONFIG_COLUMNS.join(', ');
          const fallbackName = this.get(source.id)?.displayName?.split(' (1:1)')[0] || 'Personal chat';
          this.db.prepare(`INSERT INTO conversations
            (id, kind, display_name, service_url, tenant_id, first_seen_at, last_event_at, personal_config_source_id, ${columns})
            SELECT ?, 'personal', COALESCE(added_by_name,
              (SELECT actor_name FROM events WHERE conversation_id = conversations.id
               AND source = 'user' AND actor_kind = 'user' ORDER BY ts DESC LIMIT 1),
              ?) || ' (1:1)', '', tenant_id, ?, NULL, id, ${columns}
            FROM conversations WHERE id = ?`).run(scopeId, fallbackName, Date.now(), source.id);
          conversationLog.info('personal chat settings initialized', { scopeId, sourceConversationId: source.id });
        }
        const attach = this.db.prepare(`UPDATE conversations SET personal_scope_id = ?
          WHERE id = ? AND personal_scope_id IS NULL`);
        for (const member of members) attach.run(scopeId, member.id);
      }
    })();
    this.personalKeysNormalized = true;
  }

  listPersonalSessions(scopeId: string): ConversationRow[] {
    return (this.db.prepare(`SELECT ${SELECT_COLUMNS} FROM conversations WHERE personal_scope_id = ?
      AND id NOT LIKE 'twin.personal-task.%'
      ORDER BY last_event_at DESC, first_seen_at DESC, id ASC`).all(scopeId) as RawConversationRow[])
      .map(hydrateConversation);
  }

  createPersonalTaskThread(
    parentConversationId: string,
    handoffEventId: string,
    handoffId: string,
    task: string,
  ): ConversationRow {
    const parent = this.get(parentConversationId);
    if (!parent || parent.kind !== 'personal' || isPersonalTaskConversationId(parent.id)) {
      throw new Error(`Not a personal handoff target: ${parentConversationId}`);
    }
    const id = personalTaskConversationId(handoffEventId);
    const now = Date.now();
    this.db.prepare(`
      INSERT INTO conversations (
        id, personal_scope_id, display_name, portal_display_name, kind,
        service_url, tenant_id, first_seen_at, last_event_at, enabled,
        enable_initialized, agent_id, allowed_sub_agents_json,
        message_processing_mode, steering_profile, owner_personal_setup_state
      ) VALUES (?, ?, ?, ?, 'personal', ?, ?, ?, ?, 1, 1, 'agent.default', '[]', 'steering', 'guarded', 'not_required')
      ON CONFLICT(id) DO NOTHING
    `).run(
      id,
      parent.personalScopeId ?? parent.id,
      `Task #${handoffId.toUpperCase()}`,
      task.trim().slice(0, 120) || `Task #${handoffId.toUpperCase()}`,
      parent.serviceUrl,
      parent.tenantId,
      now,
      now,
    );
    return this.getEffective(id)!;
  }

  latestPersonalSession(identity: PersonalChatIdentity): ConversationRow | undefined {
    const row = this.db.prepare(`SELECT ${SELECT_COLUMNS} FROM conversations
      WHERE kind = 'personal'
        AND personal_chat_key = ?
        AND id NOT LIKE 'twin.personal.%'
        AND id NOT LIKE 'a:%;messageid=%'
      ORDER BY COALESCE(last_event_at, first_seen_at) DESC, first_seen_at DESC, id ASC
      LIMIT 1`).get(personalChatKey(identity)) as RawConversationRow | undefined;
    return row ? hydrateConversation(row) : undefined;
  }

  /** Identity proof need not be grouped, but quarantined observations never qualify. */
  hasPersonalIdentity(identity: PersonalChatIdentity, id?: string): boolean {
    const key = personalChatKey(identity);
    if (id !== undefined) {
      if (this.unresolvedPersonalIds.has(id)) return false;
      const row = this.db.prepare(`SELECT c.tenant_id AS tenantId, c.chat_parent_id AS chatParentId,
          c.teams_chat_id AS teamsChatId, c.personal_chat_key AS key,
          p.id AS parentId, p.tenant_id AS parentTenantId, p.teams_chat_id AS parentTeamsChatId,
          p.personal_chat_key AS parentKey
        FROM conversations c
        LEFT JOIN conversations p
          ON p.id = c.chat_parent_id AND p.kind = 'personal' AND p.chat_parent_id IS NULL
            AND p.id NOT LIKE 'twin.personal.%'
        WHERE c.id = ? AND c.kind = 'personal' AND c.id NOT LIKE 'twin.personal.%'`)
        .get(id) as {
          tenantId: string | null; chatParentId: string | null;
          teamsChatId: string | null; key: string | null;
          parentId: string | null; parentTenantId: string | null;
          parentTeamsChatId: string | null; parentKey: string | null;
        } | undefined;
      if (!row) return false;
      if (row.key !== null) return row.key === key;
      return !!row.chatParentId && !!row.parentId
        && !this.unresolvedPersonalIds.has(row.parentId)
        && row.parentKey === key
        && !!row.tenantId && row.parentTenantId?.toLowerCase() === row.tenantId.toLowerCase()
        && !!row.teamsChatId && row.parentTeamsChatId?.toLowerCase() === row.teamsChatId.toLowerCase();
    }
    const rows = this.db.prepare(`SELECT id FROM conversations
      WHERE kind = 'personal' AND personal_chat_key = ?
        AND id NOT LIKE 'twin.personal.%'`)
      .all(key) as { id: string }[];
    return rows.some(row => !this.unresolvedPersonalIds.has(row.id));
  }

  /** True when `id` is the bot owner's 1:1 personal chat, one of its threads,
   *  or its shared personal Chat settings row (`twin.personal.*`).
   *  Used for Owner 1:1 Task progress visibility (owner-only by definition;
   *  fail-closed for privacy). Does NOT replace strict `hasPersonalIdentity`
   *  for security-elevated exemptions. */
  isOwnerPersonalChat(
    id: string,
    owner: { tenantId?: string | null; botAppId?: string | null; ownerAadId?: string | null },
  ): boolean {
    if (!owner.ownerAadId) return false;
    const conv = this.get(id);
    if (!conv || conv.kind !== 'personal') return false;
    const tenantId = conv.tenantId ?? owner.tenantId ?? undefined;
    if (
      tenantId && owner.botAppId
      && AAD_OBJECT_ID_PATTERN.test(tenantId)
      && AAD_OBJECT_ID_PATTERN.test(owner.botAppId)
      && AAD_OBJECT_ID_PATTERN.test(owner.ownerAadId)
    ) {
      const identity: PersonalChatIdentity = {
        tenantId, botAppId: owner.botAppId, userId: owner.ownerAadId,
      };
      if (this.hasPersonalIdentity(identity, conv.id)) return true;
      if (isPersonalChatScopeId(conv.id)) {
        const ownerSession = this.latestPersonalSession(identity);
        return !!ownerSession && this.configScopeId(ownerSession.id) === conv.id;
      }
    }
    if (isPersonalChatScopeId(conv.id) || this.unresolvedPersonalIds.has(conv.id)) return false;
    const row = this.db.prepare(
      `SELECT c.personal_chat_key AS key, p.personal_chat_key AS parentKey, p.added_by_oid AS parentAddedByOid
         FROM conversations c
         LEFT JOIN conversations p ON p.id = c.chat_parent_id
        WHERE c.id = ?`,
    ).get(conv.id) as { key: string | null; parentKey: string | null; parentAddedByOid: string | null } | undefined;
    if (!row || row.key !== null || row.parentKey !== null) return false;
    const addedBy = conv.addedByOid ?? row.parentAddedByOid;
    return !!addedBy && addedBy.toLowerCase() === owner.ownerAadId.toLowerCase();
  }

  personalCrossPermissions(legacy: Record<string, string[]>): Record<string, string[]> {
    const rows = this.db.prepare(`SELECT id, personal_config_source_id AS source,
      personal_cross_permissions_json AS permissions FROM conversations WHERE personal_config_source_id IS NOT NULL`)
      .all() as { id: string; source: string; permissions: string | null }[];
    return Object.fromEntries(rows.map(row => {
      const permissions = row.permissions === null ? legacy[row.id] ?? legacy[row.source] ?? []
        : z.array(z.string()).parse(JSON.parse(row.permissions));
      if (row.permissions === null) {
        this.db.prepare('UPDATE conversations SET personal_cross_permissions_json = ? WHERE id = ?')
          .run(JSON.stringify(permissions), row.id);
      }
      return [row.id, permissions];
    }));
  }

  setPersonalCrossPermissions(scopeId: string, permissions: string[]): void {
    if (!isPersonalChatScopeId(scopeId) || !this.get(scopeId)) throw new Error('Unknown Chat settings');
    this.db.prepare('UPDATE conversations SET personal_cross_permissions_json = ? WHERE id = ?')
      .run(JSON.stringify(permissions), scopeId);
  }

  initializeUnknown(
    conversationId: string,
    serviceUrl: string,
    tenantId: string,
  ): ConversationRow {
    const now = Date.now();
    this.db
      .prepare(
        `INSERT INTO conversations (
           id, kind, service_url, tenant_id, first_seen_at, last_event_at,
           enabled, enable_initialized, agent_id, allowed_sub_agents_json,
           message_processing_mode, steering_profile, enabled_builtin_mcp_json,
           owner_personal_setup_state
         ) VALUES (?, 'unknown', ?, ?, ?, NULL, 1, 1, 'agent.default', '[]', 'steering', 'guarded', ?, 'not_required')
         ON CONFLICT(id) DO NOTHING`,
      )
      .run(conversationId, serviceUrl, tenantId, now, this.newConversationMcpJson());
    return this.get(conversationId)!;
  }

  upsertOnActivity(input: ConversationUpsertInput): void {
    let observed = input;
    this.db.transaction(() => {
      observed = this.normalizeObservedChannelThread(input);
      if (observed.personalIdentity && observed.kind === 'personal') {
        this.db.prepare("UPDATE conversations SET kind = 'personal' WHERE id = ? AND kind = 'unknown'")
          .run(observed.id);
      }
      if (observed.personalIdentity && this.get(observed.id)) {
        this.recordPersonalIdentity(observed.id, observed.personalIdentity);
      }
      // Resolve the old configuration before this activity updates recency or
      // creates a new default-valued session.
      if (observed.personalIdentity) this.initializePersonalScopes();
      this.upsertConversation(observed);
      if (observed.personalIdentity) {
        this.recordPersonalIdentity(observed.id, observed.personalIdentity);
        this.initializePersonalScopes();
      }
      if (this.isOwnerPersonalInput(observed)) {
        const ownerConfigId = this.chatConfigOwnerId(observed.id);
        this.db.prepare(
          `UPDATE conversations SET enabled_builtin_mcp_json = ? WHERE id = ? AND enabled_builtin_mcp_json IS NULL`,
        ).run(this.newConversationMcpJson(true), ownerConfigId);
      }
    })();
    if (observed.teamsTeamId) this.fillTeamsTeamId(observed.id, observed.teamsTeamId);
  }

  private normalizeObservedChannelThread(input: ConversationUpsertInput): ConversationUpsertInput {
    if (input.kind !== 'unknown') return input;
    const scopeId = channelScopeId(input.id, input.kind);
    if (!scopeId) return input;
    const existing = this.get(input.id);
    if (existing?.kind === 'channel') return input;
    if (existing && existing.kind !== 'unknown') return input;
    const parent = this.get(scopeId);
    if (!parent || parent.kind !== 'channel' || !parent.tenantId || !input.tenantId
      || parent.tenantId.toLowerCase() !== input.tenantId.toLowerCase()
      || !parent.serviceUrl || parent.serviceUrl !== input.serviceUrl) return input;
    conversationLog.info('channel thread kind normalized from verified parent', {
      conversationId: input.id,
      channelScopeId: scopeId,
    });
    return { ...input, kind: 'channel' };
  }

  setChannelMetadata(conversationId: string, value: ChannelMetadata): void {
    const metadata = channelMetadataSchema.parse(value);
    const scopeId = channelScopeId(conversationId) ?? conversationId;
    const row = this.get(scopeId);
    if (!row || row.kind !== 'channel' || metadata.channelId !== scopeId
      || row.teamsTeamId && row.teamsTeamId.toLowerCase() !== metadata.teamId.toLowerCase()) {
      throw new Error('Channel metadata does not match the existing conversation');
    }
    this.db.prepare(`UPDATE conversations SET channel_metadata_json = ?, teams_team_id = ? WHERE id = ?`)
      .run(JSON.stringify(metadata), metadata.teamId, scopeId);
  }

  observeThreadTitle(conversationId: string, activityId: string | undefined, text: string, subject?: string): void {
    const scope = channelScopeId(conversationId);
    if (!scope || !activityId) return;
    const rootId = conversationId.slice(scope.length + ';messageid='.length);
    if (rootId !== activityId) {
      if (!this.get(conversationId)?.threadTitle) this.refreshObservedThreadTitle(conversationId);
      return;
    }
    const title = subject?.trim().slice(0, 1024) || threadTopicSnippet(text);
    if (!title) return;
    this.db.prepare(`UPDATE conversations SET thread_title = ?, thread_title_source = ? WHERE id = ? AND kind = 'channel'`)
      .run(title, subject?.trim() ? 'subject' : 'root-message', conversationId);
  }

  refreshObservedThreadTitle(conversationId: string): void {
    const scope = channelScopeId(conversationId);
    if (!scope) return;
    const rootId = conversationId.slice(scope.length + ';messageid='.length);
    const root = this.db.prepare(`SELECT text, json_extract(raw_json, '$.event.threadSubject') AS subject
      FROM events WHERE conversation_id = ? AND source = 'user'
        AND json_extract(raw_json, '$.event.provenanceSource') = 'teams'
        AND json_extract(raw_json, '$.event.activityId') = ? ORDER BY ts DESC LIMIT 1`)
      .get(conversationId, rootId) as { text: string | null; subject: unknown } | undefined;
    if (root) this.observeThreadTitle(conversationId, rootId, root.text ?? '', typeof root.subject === 'string' ? root.subject : undefined);
  }

  fillTeamsTeamId(conversationId: string, teamId: string): void {
    const scopeId = channelScopeId(conversationId) ?? conversationId;
    if (!isChannelScopeId(scopeId) || !AAD_OBJECT_ID_PATTERN.test(teamId)) {
      throw new Error('Teams team metadata requires a channel conversation and a valid AAD group ID.');
    }
    const existing = this.get(scopeId);
    if (!existing) throw new Error(`Unknown channel scope: ${scopeId}`);
    if (existing.teamsTeamId && existing.teamsTeamId.toLowerCase() !== teamId.toLowerCase()) {
      conversationLog.warn('conflicting team metadata ignored', { conversationId, existingTeamId: existing.teamsTeamId, incomingTeamId: teamId });
      return;
    }
    this.db.prepare('UPDATE conversations SET teams_team_id = ? WHERE id = ? AND teams_team_id IS NULL')
      .run(teamId, scopeId);
  }

  private upsertConversation(input: ConversationUpsertInput): void {
    const now = Date.now();
    // A channel THREAD inherits config from its channel-scope row — ensure that
    // holder exists first, so the thread (and the UI/resolver) always has a
    // parent to read config from. The scope row is itself a `kind=channel`
    // conversation at the bare `…@thread.tacv2` id (no `;messageid=`). Created
    // enabled by default; the owner sets config on the channel node.
    const scopeId = channelScopeId(input.id, input.kind);
    if (scopeId && scopeId !== input.id) {
      const scope = this.get(scopeId);
      if (!scope) {
        this.db
          .prepare(
            `INSERT INTO conversations (id, display_name, kind, service_url, tenant_id,
                                         first_seen_at, last_event_at, enabled, agent_id,
                                         allowed_sub_agents_json, message_processing_mode,
                                         steering_profile, enabled_builtin_mcp_json,
                                         owner_personal_setup_state)
             VALUES (?, ?, 'channel', ?, ?, ?, ?, 1, ?, '[]', 'steering', 'guarded', ?, 'not_required')`,
          )
          .run(
            scopeId,
            input.channelScopeNameHint ?? input.displayNameHint ?? null,
            input.serviceUrl,
            input.tenantId ?? null,
            now,
            now,
            input.defaultAgentId ?? 'agent.default',
            this.newConversationMcpJson(),
          );
      } else if (scope.kind === 'unknown') {
        this.db
          .prepare(
            `UPDATE conversations
                SET kind = 'channel', service_url = ?, tenant_id = COALESCE(?, tenant_id), last_event_at = ?
              WHERE id = ?`,
          )
          .run(input.serviceUrl, input.tenantId ?? null, now, scopeId);
      }
    }

    const existing = this.get(input.id);
    if (!existing) {
      const initialGuardrailState: GuardrailReviewState =
        input.kind === 'groupChat' || input.kind === 'channel' ? 'pending' : 'not_required';
      const initialPersonalSetupState: OwnerPersonalSetupState =
        input.kind === 'personal' && !isPersonalTaskConversationId(input.id) && !isPersonalChatScopeId(input.id)
          ? 'pending'
          : 'not_required';
      this.db
        .prepare(
          `INSERT INTO conversations (id, display_name, kind, service_url, tenant_id,
                                       first_seen_at, last_event_at, enabled, agent_id,
                                       allowed_sub_agents_json, message_processing_mode,
                                       steering_profile, enabled_builtin_mcp_json,
                                       guardrail_review_state, owner_personal_setup_state)
           VALUES (?, ?, ?, ?, ?, ?, ?, 1, ?, '[]', 'steering', 'guarded', ?, ?, ?)`,
        )
        .run(
          input.id,
          input.displayNameHint ?? null,
          input.kind,
          input.serviceUrl,
          input.tenantId ?? null,
          now,
          now,
          input.defaultAgentId ?? 'agent.default',
          this.newConversationMcpJson(this.isOwnerPersonalInput(input)),
          initialGuardrailState,
          initialPersonalSetupState,
        );
      return;
    }
    this.db
      .prepare(
        `UPDATE conversations
            SET service_url = ?, tenant_id = COALESCE(?, tenant_id), last_event_at = ?,
                display_name = COALESCE(NULLIF(display_name, ''), ?),
                kind = CASE WHEN kind = 'unknown' THEN ? ELSE kind END
          WHERE id = ?`,
      )
      .run(input.serviceUrl, input.tenantId ?? null, now, input.displayNameHint ?? null, input.kind, input.id);
  }

  /**
   * Adopt a provisional new-post conversation under the real Teams thread id.
   * The SDK session is moved, not copied, so exactly one conversation owns it.
   */
  promotePendingThread(pendingId: string, threadId: string): boolean {
    if (!isPendingChannelThread(pendingId)) {
      throw new Error(`not a provisional thread: ${pendingId}`);
    }
    const pendingScope = channelScopeId(pendingId);
    const threadScope = channelScopeId(threadId);
    if (!pendingScope || !threadScope || pendingScope !== threadScope) {
      throw new Error(`cannot promote across channel scopes: ${pendingId} -> ${threadId}`);
    }
    const run = this.db.transaction(() => {
      const pending = this.get(pendingId);
      const thread = this.get(threadId);
      if (!pending || !thread) return { adopted: false, movedRows: 0 };
      if (this.db.prepare('SELECT 1 FROM conversation_sessions WHERE conversation_id = ?').get(threadId)) {
        throw new Error(`cannot promote ${pendingId}: ${threadId} already owns a Copilot session`);
      }

      this.db.prepare(
        `UPDATE conversations
            SET last_event_at = MAX(COALESCE(last_event_at, 0), COALESCE(?, 0)),
                session_agent_name = COALESCE(session_agent_name, ?),
                main_agent_tracker_enabled = COALESCE(main_agent_tracker_enabled, ?),
                main_agent_tracker_visibility = COALESCE(main_agent_tracker_visibility, ?),
                collaboration_peer_id = COALESCE(collaboration_peer_id, ?),
                collaboration_parent_id = COALESCE(collaboration_parent_id, ?),
                session_config_directory = COALESCE(?, session_config_directory)
          WHERE id = ?`,
      ).run(pending.lastEventAt, pending.sessionAgentName,
        pending.mainAgentTrackerEnabled === null ? null : Number(pending.mainAgentTrackerEnabled),
        pending.mainAgentTrackerVisibility,
        pending.collaborationPeerId,
        pending.collaborationParentId === pendingId ? threadId : pending.collaborationParentId,
        pending.sessionConfigDirectory, threadId);

      const tables = [
        'conversation_configs',
        'conversation_sessions',
        'threads',
        'events',
        'pending_events',
        'schedules',
        'chat_facts',
        'audit',
        'subagent_calls',
        'bot_messages',
        'bot_message_deliveries',
        'reply_results',
        'subagent_tracker_cards',
        'user_telemetry',
      ];
      let movedRows = 0;
      for (const table of tables) {
        movedRows += this.db.prepare(`UPDATE ${table} SET conversation_id = ? WHERE conversation_id = ?`)
          .run(threadId, pendingId).changes;
      }
      movedRows += this.db.prepare(`UPDATE test_chats SET base_conversation_id = ? WHERE base_conversation_id = ?`)
        .run(threadId, pendingId).changes;
      this.db.prepare('DELETE FROM conversations WHERE id = ?').run(pendingId);
      return { adopted: true, movedRows };
    });
    try {
      const result = run();
      if (result.adopted) {
        conversationLog.info('channel_thread.atomic_adoption_completed', {
          pendingConversationId: pendingId,
          threadId,
          movedRows: result.movedRows,
        });
      } else {
        conversationLog.warn('channel_thread.atomic_adoption_skipped', {
          pendingConversationId: pendingId,
          threadId,
          reason: 'conversation_missing',
        });
      }
      return result.adopted;
    } catch (err) {
      conversationLog.error('channel_thread.atomic_adoption_rolled_back', {
        pendingConversationId: pendingId,
        threadId,
        err: (err as Error).stack ?? String(err),
      });
      throw err;
    }
  }

  bindCollaboration(id: string, peerId: string, parentId?: string): void {
    if (!isChannelThread(id) || !/^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i.test(peerId))
      throw new Error('Invalid collaboration thread or peer');
    const current = this.get(id);
    if (!current) throw new Error('Collaboration thread does not exist');
    if (current.collaborationPeerId && current.collaborationPeerId !== peerId.toLowerCase())
      throw new Error('Collaboration thread is already bound to another peer');
    this.db.prepare(`UPDATE conversations SET collaboration_peer_id = ?,
      collaboration_parent_id = COALESCE(collaboration_parent_id, ?) WHERE id = ?`)
      .run(peerId.toLowerCase(), parentId ?? null, id);
  }

  markCollaborationParent(id: string): void {
    this.db.prepare('UPDATE conversations SET collaboration_parent_id = id WHERE id = ? AND collaboration_peer_id IS NULL')
      .run(id);
  }

  hasCollaborationChildren(parentId: string): boolean {
    const row = this.db.prepare(
      'SELECT 1 FROM conversations WHERE collaboration_parent_id = ? AND collaboration_peer_id IS NOT NULL LIMIT 1',
    ).get(parentId);
    return row !== undefined;
  }

  listCollaborationChildIds(parentId: string): string[] {
    const rows = this.db.prepare(
      'SELECT id FROM conversations WHERE collaboration_parent_id = ? AND collaboration_peer_id IS NOT NULL',
    ).all(parentId) as Array<{ id: string }>;
    return rows.map(row => row.id);
  }

  setSessionConfigDirectory(id: string, directory: string | null): void {
    this.db.prepare('UPDATE conversations SET session_config_directory = ? WHERE id = ?').run(directory, id);
  }

  get(id: string): ConversationRow | null {
    const row = this.db
      .prepare(`SELECT ${SELECT_COLUMNS} FROM conversations WHERE id = ?`)
      .get(id) as RawConversationRow | undefined;
    return row ? hydrateConversation(row) : null;
  }

  list(): ConversationRow[] {
    const rows = this.db
      .prepare(
        `SELECT ${SELECT_COLUMNS}
           FROM conversations
          ORDER BY last_event_at DESC NULLS LAST, first_seen_at DESC`,
      )
      .all() as RawConversationRow[];
    return rows.map(hydrateConversation).filter((row) => !isPendingChannelThread(row.id, row.kind));
  }

  /** Most recent lastEventAt (ms epoch) across all conversations, or null when
   *  none have any events. Backs the workload/idle-restart probe's idleMs
   *  (now - maxLastEventAt) with a single cheap aggregate. */
  maxLastEventAt(): number | null {
    const row = this.db
      .prepare(`SELECT MAX(last_event_at) as m FROM conversations`)
      .get() as { m: number | null };
    return row?.m ?? null;
  }

  /**
   * Config-effective view of a conversation. A channel THREAD inherits its
   * config from the channel-scope row (the bare `…@thread.tacv2`): identity
   * fields (id, serviceUrl, tenantId, kind, displayName) stay the THREAD's so
   * replies/sessions target the right thread, while every CONFIG field (enabled,
   * agentId, contextPrompt, workspaceDir, agentName, allowedSubAgents, subagentTrackerEnabled,
   * enabledBuiltinMcp, messageProcessingMode, steeringProfile)
   * comes from the channel scope. sessionAgentName remains on the thread. Non-thread
   * conversations (1:1 / group / channel root) are returned unchanged. Mirrors
   * how a test chat inherits its base conversation's config.
   */
  getEffective(id: string): ConversationRow | null {
    const conv = this.get(id);
    if (!conv) return null;
    if (conv.kind === 'channel') {
      conv.channelWorkspaceEnabled = this.workspaceEnabled && (conv.channelWorkspaceOverride ?? this.channelWorkspaceDefault);
    }
    conv.workspaceMasterEnabled = this.workspaceEnabled;
    conv.channelMemoryEnabled = this.autoMemoryEnabled
      && (conv.kind !== 'channel' || conv.channelMemoryOverride !== false);
    const scopeId = conv.chatParentId ?? conv.personalScopeId ?? channelScopeId(id, conv.kind);
    if (!scopeId || scopeId === id) {
      return {
        ...conv,
        ...(conv.kind === 'channel' && isChannelScopeId(id, conv.kind) && conv.agentName === null
          ? { agentName: this.channelAgentDefaults[id] ?? null } : {}),
        mainAgentTrackerOwnEnabled: conv.mainAgentTrackerEnabled,
        mainAgentTrackerOwnVisibility: conv.mainAgentTrackerVisibility,
        mainAgentTrackerInheritedEnabled: null,
        mainAgentTrackerInheritedVisibility: null,
      };
    }
    const scope = conv.chatParentId ? this.getEffective(scopeId) : this.get(scopeId);
    if (!scope) {
      if (conv.personalScopeId) throw new Error(`Missing Chat settings: ${conv.personalScopeId}`);
      return {
        ...conv,
        mainAgentTrackerOwnEnabled: conv.mainAgentTrackerEnabled,
        mainAgentTrackerOwnVisibility: conv.mainAgentTrackerVisibility,
        mainAgentTrackerInheritedEnabled: null,
        mainAgentTrackerInheritedVisibility: null,
      };
    }
    return {
      ...conv,
      membersFetchedAt: memberConversationId(id) === scopeId ? scope.membersFetchedAt : conv.membersFetchedAt,
      enabled: scope.enabled,
      agentId: scope.agentId,
      contextPrompt: scope.contextPrompt,
      workspaceDir: scope.workspaceDir,
      model: scope.model,
      reasoningEffort: scope.reasoningEffort,
      contextTier: scope.contextTier,
      agentMode: scope.agentMode,
      agentName: isChannelScopeId(scopeId, scope.kind) && scope.agentName === null
        ? this.channelAgentDefaults[scopeId] ?? null : scope.agentName,
      allowedSubAgents: scope.allowedSubAgents,
      subagentTrackerEnabled: scope.subagentTrackerEnabled,
      mainAgentTrackerEnabled: conv.mainAgentTrackerEnabled ?? scope.mainAgentTrackerEnabled,
      mainAgentTrackerVisibility: conv.mainAgentTrackerVisibility ?? scope.mainAgentTrackerVisibility,
      mainAgentTrackerOwnEnabled: conv.mainAgentTrackerEnabled,
      mainAgentTrackerOwnVisibility: conv.mainAgentTrackerVisibility,
      mainAgentTrackerInheritedEnabled: scope.mainAgentTrackerEnabled,
      mainAgentTrackerInheritedVisibility: scope.mainAgentTrackerVisibility,
      channelWorkspaceEnabled: this.workspaceEnabled && scope.kind === 'channel'
        && (scope.channelWorkspaceOverride ?? this.channelWorkspaceDefault),
      channelWorkspaceOverride: scope.channelWorkspaceOverride,
      channelMemoryEnabled: this.autoMemoryEnabled
        && (scope.kind !== 'channel' || scope.channelMemoryOverride !== false),
      channelMemoryOverride: scope.channelMemoryOverride,
      enabledBuiltinMcp: scope.enabledBuiltinMcp,
      enabledBuiltinMcpTools: scope.enabledBuiltinMcpTools,
      enabledPlugins: scope.enabledPlugins,
      copilotConnectorsEnabled: scope.copilotConnectorsEnabled,
      tenantId: conv.tenantId ?? scope.tenantId,
      teamsTeamId: scope.teamsTeamId ?? conv.teamsTeamId,
      channelMetadata: scope.channelMetadata,
      messageProcessingMode: scope.messageProcessingMode,
      outboundRaiEnabled: scope.outboundRaiEnabled,
      steeringProfile: scope.steeringProfile,
      guardrailReviewState: scope.guardrailReviewState,
      guardrailReviewCardJson: scope.guardrailReviewCardJson,
      ownerPersonalSetupState: scope.ownerPersonalSetupState,
      ownerPersonalSetupCardJson: scope.ownerPersonalSetupCardJson,
    };
  }

  /** Top-level conversations for the console list: 1:1, group chats, and channel
   *  ROOTS — channel THREADS (`;messageid=`) are hidden (they surface inside the
   *  channel detail page). Same ordering as list(). */
  listTopLevel(): ConversationRow[] {
    return this.list().filter((c) => !isChannelThread(c.id, c.kind) && !c.personalScopeId && !c.chatParentId);
  }

  setOutboundRaiEnabled(id: string, enabled: boolean): void {
    this.db.prepare('UPDATE conversations SET outbound_rai_enabled = ? WHERE id = ?')
      .run(enabled ? 1 : 0, this.configScopeId(id));
  }

  setGuardrailReviewState(id: string, state: GuardrailReviewState, cardJson?: string | null): void {
    const scopeId = this.configScopeId(id);
    if (cardJson === undefined) {
      this.db.prepare('UPDATE conversations SET guardrail_review_state = ? WHERE id = ?')
        .run(state, scopeId);
    } else {
      this.db.prepare('UPDATE conversations SET guardrail_review_state = ?, guardrail_review_card_json = ? WHERE id = ?')
        .run(state, cardJson, scopeId);
    }
  }

  updateGuardrailReviewCard(id: string, cardJson: string | null): void {
    this.db.prepare('UPDATE conversations SET guardrail_review_card_json = ? WHERE id = ?')
      .run(cardJson, this.configScopeId(id));
  }

  setOwnerPersonalSetupState(id: string, state: OwnerPersonalSetupState, cardJson?: string | null): void {
    const scopeId = this.configScopeId(id);
    if (cardJson === undefined) {
      this.db.prepare('UPDATE conversations SET owner_personal_setup_state = ? WHERE id = ?')
        .run(state, scopeId);
    } else {
      this.db.prepare('UPDATE conversations SET owner_personal_setup_state = ?, owner_personal_setup_card_json = ? WHERE id = ?')
        .run(state, cardJson, scopeId);
    }
  }

  updateOwnerPersonalSetupCard(id: string, cardJson: string | null): void {
    this.db.prepare('UPDATE conversations SET owner_personal_setup_card_json = ? WHERE id = ?')
      .run(cardJson, this.configScopeId(id));
  }

  /** All channel THREAD rows under a channel-scope id, newest activity first. */
  listThreads(channelScopeIdValue: string): ConversationRow[] {
    const rows = this.db
      .prepare(
        `SELECT ${SELECT_COLUMNS}
           FROM conversations
          WHERE id LIKE ? ESCAPE '\\' OR chat_parent_id = ?
          ORDER BY last_event_at DESC NULLS LAST, first_seen_at DESC`,
      )
      .all(`${channelScopeIdValue.replace(/[\\%_]/g, '\\$&')};messageid=%`, channelScopeIdValue) as RawConversationRow[];
    return rows.map(hydrateConversation).filter((row) => !isPendingChannelThread(row.id, row.kind));
  }

  /** Hints only: the relay must still authorize each stored Teams thread. */
  metadataThreadContexts(scopeId: string): string[] {
    const scope = this.get(scopeId);
    if (!scope || scope.kind !== 'channel') return [];
    const observed = this.db.prepare(`SELECT 1 FROM events WHERE conversation_id = ?
      AND source = 'user' AND json_extract(raw_json, '$.event.provenanceSource') = 'teams' LIMIT 1`);
    return this.listThreads(scopeId)
      .filter(thread => thread.tenantId === scope.tenantId && observed.get(thread.id))
      .slice(0, 5).map(thread => thread.id);
  }

  /**
   * Bind a conversation to a new agent. Only updates the binding column;
   * any session reset on agent change is the caller's responsibility.
   */
  setAgent(conversationId: string, agentId: string): void {
    this.db
      .prepare(`UPDATE conversations SET agent_id = ? WHERE id = ?`)
      .run(agentId, this.chatConfigOwnerId(conversationId));
  }

  setDisplayName(conversationId: string, displayName: string | null): void {
    this.db
      .prepare(`UPDATE conversations SET display_name = ? WHERE id = ?`)
      .run(displayName, conversationId);
  }

  setPortalDisplayName(conversationId: string, displayName: string | null): void {
    this.db
      .prepare(`UPDATE conversations SET portal_display_name = ? WHERE id = ?`)
      .run(displayName, conversationId);
  }

  setContextPrompt(conversationId: string, contextPrompt: string | null): void {
    const value = contextPrompt && contextPrompt.trim().length > 0 ? contextPrompt : null;
    this.db
      .prepare(`UPDATE conversations SET context_prompt = ? WHERE id = ?`)
      .run(value, this.chatConfigOwnerId(conversationId));
  }

  setWorkspaceDir(conversationId: string, workspaceDir: string | null): void {
    this.db.prepare('UPDATE conversations SET workspace_dir = ? WHERE id = ?')
      .run(workspaceDir, this.configScopeId(conversationId));
  }

  setModelConfig(
    conversationId: string,
    patch: {
      model?: string | null;
      reasoningEffort?: ReasoningEffortLevel | null;
      contextTier?: ContextTierLevel | null;
    },
  ): void {
    const sets: string[] = [];
    const params: unknown[] = [];
    if (patch.model !== undefined) {
      sets.push('model = ?');
      params.push(patch.model);
    }
    if (patch.reasoningEffort !== undefined) {
      sets.push('reasoning_effort = ?');
      params.push(patch.reasoningEffort);
    }
    if (patch.contextTier !== undefined) {
      sets.push('context_tier = ?');
      params.push(patch.contextTier);
    }
    if (sets.length === 0) return;
    params.push(this.configScopeId(conversationId));
    this.db.prepare(`UPDATE conversations SET ${sets.join(', ')} WHERE id = ?`).run(...params);
  }

  setAgentMode(conversationId: string, mode: ConversationAgentMode | null): void {
    if (mode !== null && !isConversationAgentMode(mode)) {
      throw new Error('Invalid agent mode');
    }
    this.db.prepare('UPDATE conversations SET agent_mode = ? WHERE id = ?')
      .run(mode, this.configScopeId(conversationId));
  }

  setAgentName(conversationId: string, agentName: string | null): void {
    this.db.prepare('UPDATE conversations SET agent_name = ? WHERE id = ?')
      .run(agentName, this.configScopeId(conversationId));
  }

  setSessionAgentName(conversationId: string, agentName: string | null): void {
    const conv = this.get(conversationId);
    if (!conv?.chatParentId && (!isChannelThread(conversationId) || conv?.kind !== 'channel')) {
      throw new Error(`Not a conversation thread: ${conversationId}`);
    }
    this.db.prepare('UPDATE conversations SET session_agent_name = ? WHERE id = ?')
      .run(agentName, conversationId);
  }

  /** Set the effective message-admission policy. Channel threads never own an
   *  override: writes are canonicalized to their bare channel-scope row. */
  setMessageProcessingMode(
    conversationId: string,
    mode: MessageProcessingMode,
  ): void {
    const configOwnerId = this.configScopeId(conversationId);
    this.db
      .prepare(`UPDATE conversations SET message_processing_mode = ? WHERE id = ?`)
      .run(mode, configOwnerId);
  }

  /** Set the effective steering behavior. Channel threads never own an
   *  override: writes are canonicalized to their bare channel-scope row. */
  setSteeringProfile(conversationId: string, profile: SteeringProfile): void {
    const configOwnerId = this.configScopeId(conversationId);
    this.db
      .prepare(`UPDATE conversations SET steering_profile = ? WHERE id = ?`)
      .run(profile, configOwnerId);
  }

  /** Set the per-chat sub-agent allowlist. An explicit `[]` means "no
   *  sub-agents" (the default). `null` opts the chat into "use all
   *  currently enabled subs" (set via the Sub-agents tab's "Use all"
   *  toggle). */
  setAllowedSubAgents(conversationId: string, slugs: string[] | null): void {
    const value = slugs === null ? null : JSON.stringify(slugs);
    this.db
      .prepare(`UPDATE conversations SET allowed_sub_agents_json = ? WHERE id = ?`)
      .run(value, this.chatConfigOwnerId(conversationId));
  }

  /** Set the per-chat built-in MCP toggle (since v16). `null` (or `[]`) means
   *  "no built-in MCP servers"; a JSON array of registry ids enables those
   *  built-in servers. Resolved against the registry + the user's global MCP
   *  config at worker spawn. Takes effect on the next worker (re)start. */
  setConversationWorkiqEnabled(conversationId: string, enabled: boolean): string[] {
    const scopeId = this.configScopeId(conversationId);
    const existing = this.get(scopeId);
    const current = existing?.enabledBuiltinMcp ?? [];
    const next = enabled
      ? [...new Set([...current, 'workiq'])]
      : current.filter((id) => id !== 'workiq');
    this.setEnabledBuiltinMcp(scopeId, next);
    return next;
  }

  snapshotTopLevelBuiltinMcp(): Array<{ id: string; rawJson: string | null }> {
    return this.db.prepare(
      `SELECT id, enabled_builtin_mcp_json as rawJson FROM conversations`,
    ).all() as Array<{ id: string; rawJson: string | null }>;
  }

  restoreTopLevelBuiltinMcp(snapshot: ReadonlyArray<{ id: string; rawJson: string | null }>): void {
    this.db.transaction(() => {
      const stmt = this.db.prepare(`UPDATE conversations SET enabled_builtin_mcp_json = ? WHERE id = ?`);
      for (const entry of snapshot) {
        stmt.run(entry.rawJson, entry.id);
      }
    })();
  }

  /** Synchronize WorkIQ enablement across existing top-level conversation scopes:
   *  - `'all'`: enable `'workiq'` on every top-level chat and channel.
   *  - `'shared-on'`: enable `'workiq'` on all non-Owner-1:1 chats/channels while
   *    leaving Owner 1:1 untouched (preserving explicit Owner 1:1 opt-in/opt-out).
   *  - `'shared-off'`: disable `'workiq'` on all non-Owner-1:1 chats/channels while
   *    leaving Owner 1:1 untouched.
   *  - `'none'`: disable `'workiq'` on every top-level chat and channel, including
   *    Owner 1:1. */
  syncGlobalWorkiq(mode: 'all' | 'shared-on' | 'shared-off' | 'none'): number {
    let updated = 0;
    this.db.transaction(() => {
      const topLevel = this.listTopLevel();
      const stmt = this.db.prepare(`UPDATE conversations SET enabled_builtin_mcp_json = ? WHERE id = ?`);
      for (const row of topLevel) {
        const current = row.enabledBuiltinMcp ?? [];
        const hasWorkiq = current.includes('workiq');
        if (mode === 'all') {
          if (!hasWorkiq) {
            const next = [...new Set([...current, 'workiq'])];
            stmt.run(JSON.stringify(next), row.id);
            updated++;
          }
        } else if (mode === 'shared-on') {
          if (this.isOwnerPersonalScope(row.id)) continue;
          if (!hasWorkiq) {
            const next = [...new Set([...current, 'workiq'])];
            stmt.run(JSON.stringify(next), row.id);
            updated++;
          }
        } else if (mode === 'shared-off') {
          if (this.isOwnerPersonalScope(row.id)) continue;
          if (hasWorkiq) {
            const next = current.filter((id) => id !== 'workiq');
            stmt.run(JSON.stringify(next), row.id);
            updated++;
          }
        } else if (hasWorkiq || row.enabledBuiltinMcp === null) {
          const next = current.filter((id) => id !== 'workiq');
          stmt.run(JSON.stringify(next), row.id);
          updated++;
        }
      }
    })();
    return updated;
  }

  setEnabledBuiltinMcp(
    conversationId: string, ids: string[] | null | undefined, tools?: Record<string, string[]> | null,
  ): void {
    this.db.prepare(`UPDATE conversations SET
      enabled_builtin_mcp_json = CASE WHEN ? THEN ? ELSE enabled_builtin_mcp_json END,
      enabled_builtin_mcp_tools_json = CASE WHEN ? THEN ? ELSE enabled_builtin_mcp_tools_json END
      WHERE id = ?`).run(
        Number(ids !== undefined), ids == null ? null : JSON.stringify(ids),
        Number(tools !== undefined), tools == null ? null : JSON.stringify(tools),
        this.chatConfigOwnerId(conversationId),
      );
  }

  setEnabledPlugins(conversationId: string, ids: string[] | null): void {
    this.db.prepare('UPDATE conversations SET enabled_plugins_json = ? WHERE id = ?')
      .run(ids === null ? null : JSON.stringify(ids), this.chatConfigOwnerId(conversationId));
  }

  setCopilotConnectorsEnabled(conversationId: string, enabled: boolean | null): void {
    this.db.prepare('UPDATE conversations SET copilot_connectors_enabled = ? WHERE id = ?')
      .run(enabled === null ? null : (enabled ? 1 : 0), this.configScopeId(conversationId));
  }

  /** Enable/disable the per-chat local sub-agent tracker cards (since v21). */
  setSubagentTrackerEnabled(conversationId: string, enabled: boolean): void {
    this.db
      .prepare(`UPDATE conversations SET subagent_tracker_enabled = ? WHERE id = ?`)
      .run(enabled ? 1 : 0, this.chatConfigOwnerId(conversationId));
  }

  /** Set per-chat, per-channel, or per-thread main-agent task card overrides (since v112).
   *  Writes directly to the requested row so threads can override their channel/chat.
   *  Passing `null` clears that field back to inherit from parent / bot default. */
  setMainAgentTracker(
    conversationId: string,
    patch: { enabled?: boolean | null; visibility?: ProgressVisibility | null },
  ): void {
    const sets: string[] = [];
    const values: unknown[] = [];
    if (patch.enabled !== undefined) {
      sets.push('main_agent_tracker_enabled = ?');
      values.push(patch.enabled === null ? null : patch.enabled ? 1 : 0);
    }
    if (patch.visibility !== undefined) {
      sets.push('main_agent_tracker_visibility = ?');
      values.push(patch.visibility);
    }
    if (sets.length === 0) return;
    values.push(conversationId);
    this.db.prepare(`UPDATE conversations SET ${sets.join(', ')} WHERE id = ?`).run(...values);
  }

  /**
   * Enable/disable this channel's workspace file tools. Written to the
   * channel-scope row, so every thread in the channel inherits one answer
   * rather than each thread deciding separately for the same shared folder.
   */
  setChannelWorkspaceEnabled(conversationId: string, enabled: boolean | null): void {
    this.db.transaction(() => {
      this.db
      .prepare(`UPDATE conversations SET channel_workspace_enabled = ?, channel_workspace_override = ? WHERE id = ?`)
      .run(Number(enabled ?? true), enabled === null ? null : Number(enabled), this.configScopeId(conversationId));
      if (!this.getEffective(conversationId)?.channelWorkspaceEnabled) this.revokeWikiCapture(this.configScopeId(conversationId));
    })();
    this.onKnowledgeChanged?.();
  }

  private revokeWikiCapture(scope: string): void {
    this.db.prepare(`UPDATE wiki_capture_jobs SET payload=NULL,due_at=NULL,epoch=epoch+1,last_error='CAPTURE_DISABLED'
      WHERE conversation_id=? OR json_extract(payload,'$.channelId')=?`).run(scope, scope);
  }

  setChannelMemoryEnabled(conversationId: string, enabled: boolean | null): void {
    this.db.prepare('UPDATE conversations SET channel_memory_enabled = ?, channel_memory_override = ? WHERE id = ?')
      .run(Number(enabled ?? true), enabled === null ? null : Number(enabled),
        this.configScopeId(conversationId));
    this.onKnowledgeChanged?.();
  }

  /** Per-chat on/off switch (since v18). When disabled (enabled=0) the
   *  orchestrator short-circuits inbound turns WITHOUT running the LLM — a
   *  Teams turn gets a canned "bot is disabled" reply. `enabled` is read fresh
   *  every turn (a SELECT), so toggling takes effect on the next message with no
   *  worker restart. Explicit re-enablement starts a fresh inactivity window. */
  setEnabled(conversationId: string, enabled: boolean): void {
    this.db.transaction(() => {
      const scope = this.chatConfigOwnerId(conversationId);
      this.db
      .prepare(`UPDATE conversations
        SET last_event_at = CASE WHEN enabled = 0 AND ? = 1
              THEN MAX(COALESCE(last_event_at, 0), ?) ELSE last_event_at END,
            enabled = ?
        WHERE id = ?`)
        .run(enabled ? 1 : 0, Date.now(), enabled ? 1 : 0, scope);
      if (!enabled) {
        this.revokeWikiCapture(scope);
      }
    })();
  }

  /** One local scan; scopes inherit the latest activity of ALL their sessions/posts. */
  disableInactive(cutoff: number, busyConversationIds: readonly string[]): { id: string; lastActivityAt: number }[] {
    return this.db.transaction(() => {
      const rows = this.db.prepare(`SELECT id, enabled,
        MAX(first_seen_at, COALESCE(last_event_at, 0),
          COALESCE((SELECT MAX(sent_at) FROM bot_messages WHERE conversation_id = conversations.id), 0)
        ) AS lastActivityAt FROM conversations`).all() as {
          id: string; enabled: number; lastActivityAt: number;
        }[];
      const scopeIds = new Map(rows.map(row => [
        row.id, this.configScopeId(row.id),
      ]));
      const busyScopes = new Set(busyConversationIds.map(id => scopeIds.get(id) ?? id));
      const latest = new Map<string, number>();
      for (const row of rows) {
        const scopeId = scopeIds.get(row.id)!;
        latest.set(scopeId, Math.max(latest.get(scopeId) ?? 0, row.lastActivityAt));
      }
      const disabled = [];
      const disable = this.db.prepare('UPDATE conversations SET enabled = 0, enable_initialized = 1 WHERE id = ?');
      for (const row of rows) {
        if (scopeIds.get(row.id) !== row.id || !row.enabled || busyScopes.has(row.id)) continue;
        if (this.isOwnerPersonalScope(row.id)) continue;
        const lastActivityAt = latest.get(row.id)!;
        if (lastActivityAt >= cutoff) continue;
        disable.run(row.id);
        this.revokeWikiCapture(row.id);
        disabled.push({ id: row.id, lastActivityAt });
      }
      return disabled;
    })();
  }

  /** Record who added the bot + set the initial enable default exactly once
   *  (since v18). Owner-added chats default enabled; everything else (non-owner,
   *  or an unresolved adder oid) defaults disabled — fail closed.
   *
   *  Two independent effects, deliberately decoupled:
   *   - `added_by_oid` / `added_by_name` are BACKFILLED whenever better info
   *     arrives (NULL → value via COALESCE; never downgraded). So a later
   *     conversationUpdate that finally resolves the oid (e.g. after the relay
   *     enrichment is deployed) still records WHO added the bot, for display.
   *   - `enabled` is set to the owner/non-owner default ONLY on the first
   *     capture (enable_initialized=0), then `enable_initialized` flips to 1 and
   *     locks it. After that a duplicate / re-add conversationUpdate never
   *     re-clobbers a manual console toggle, and a chat that is already in use
   *     (pre-v18 rows are migrated to enable_initialized=1) is never
   *     auto-disabled. Trade-off: a group chat added by the owner BEFORE the
   *     relay enrichment is deployed defaults disabled and the owner enables it
   *     with one click — we never silently flip a switch out from under them. */
  markBotAdded(
    conversationId: string,
    opts: { addedByOid: string | null; addedByName: string | null; isOwner: boolean },
  ): void {
    this.db
      .prepare(
        `UPDATE conversations
            SET added_by_oid = COALESCE(added_by_oid, ?),
                added_by_name = COALESCE(added_by_name, ?),
                enabled = CASE WHEN enable_initialized = 0 THEN ? ELSE enabled END,
                enable_initialized = 1
          WHERE id = ?`,
      )
      .run(opts.addedByOid, opts.addedByName, opts.isOwner ? 1 : 0, conversationId);
  }
}
