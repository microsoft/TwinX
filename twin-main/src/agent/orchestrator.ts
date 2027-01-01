// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Orchestrator: the convergence point for all triggers.
//
// All inbound events (Teams, POST /trigger, schedule fire) call handle().
// The orchestrator:
//   1. upserts the conversation registry
//   2. wraps the prompt body with the TWIN-CTX provenance block
//   3. appends an events row (audit / visible delivery lifecycle)
//   4. inserts a pending_events shadow row (workload/thread gates; no replay)
//   5. routes to (or lazily creates) a ConversationWorker
//   6. wires the worker's onReply to relay.sendActivity
//
// Main agent + sub-agents are defined entirely by .md files under
// tools/twin-main/agents/. The orchestrator reads them on every worker
// spawn — no db state for agent definitions.

import type { CopilotSession, SessionEvent, Tool, ToolInvocation, SessionManagementCreateHostRequest } from '@microsoft/copilot-sdk';
import { buildNativeListSessionsTool, buildNativeSessionMessageTool,
  LIST_SESSIONS_TOOL_ID, SESSION_MANAGEMENT_TOOLS, SESSION_MESSAGE_TOOL_ID,
  type SavedPeerSession, type SessionMessageArgs, type SessionMessageResult } from './native-session-message.js';
import { isDefaultConfigDirectory, isSameConfigDirectory,
  migrateConversationLegacySession } from './session-store-migration.js';
import { collaborationCard, collaborationCardBody, COLLABORATION_CARD_REF, nativeSessionMessage,
  receivedSessionActivity, sessionMessageNoticeText, threadLink, threadTitle,
  type SessionMessageHostOperation } from './collaboration-display.js';
import { marked } from 'marked';
import { HostMetricsSampler } from '../daemon/host-metrics.js';
import {
  maybeAckInboundPeerMessage,
  inboundReactionTargetFromPeer,
  defaultReactionLimiter,
  QueuedReactionTracker,
  type InboundReactionTarget,
  type ReactionSender,
  type TokenBucket,
} from './reaction-ack.js';
import { z } from 'zod';
import { messageCheckCard, messageCheckViewSchema, type MessageCheckNoticeLifecycle } from './message-check-card.js';
import { personalChatIdentity } from '../personal-chat-scopes.js';
import { ReviewFault, publicReviewFailureText, redactReviewError, reviewFailureReason, reviewPublicFailure } from './review-errors.js';
import {
  formatConversationToggleReply,
  isManualSettingsConversation,
  parseTeamsCommand,
  resolveConversationToggleTarget,
  teamsCommandHelp,
  type CommandRecord,
  type CommandReply,
  type OwnerCommandContext,
} from '../teams-commands.js';
import {
  buildAmbiguousToggleQuickActions,
  buildConfirmationQuickActions,
  buildModelQuickActions,
  buildStatusQuickActions,
  buildStopQuickActions,
  formatSharedCommandMessage,
  isCommandShareable,
} from './command-cards.js';
import { resolveSuggestedActionsMode, type SuggestedActionsMode, resolveProgressVisibility,
  type ProgressVisibility, type ProgressTrackerSetting } from '../config.js';
import { resolveSandboxPolicy, type SandboxOverride } from './sandbox.js';
import { randomUUID, createHash } from 'node:crypto';
import { AsyncLocalStorage } from 'node:async_hooks';
import { existsSync, readFileSync, unlinkSync, readdirSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { homedir } from 'node:os';
import {
  ConversationsRepo,
  channelScopeId,
  chatThreadParentId,
  personalMessageThreadParentId,
  isPersonalChatScopeId,
  isPersonalTaskConversationId,
  type PersonalChatIdentity,
  isChannelThread,
  isChannelScopeId,
  isPendingChannelThread,
  memberConversationId,
  peerDirectoryConversationId,
  pendingThreadOccurrenceId,
  threadTopicSnippet,
  type ConversationAgentMode,
  type ConversationRow,
} from '../repo/conversations.js';
import {
  RECENT_SESSION_WARMUP_LIMIT,
  RECENT_SESSION_WARMUP_WINDOW_MS,
  SessionsRepo,
} from '../repo/sessions.js';
import { EventsRepo, type AppendEventInput, type EventSource, type EventRow } from '../repo/events.js';
import { ReplyResultError, type ReplyResultsRepo } from '../repo/reply-results.js';
import { PendingEventsRepo } from '../repo/pending-events.js';
import { BotMessagesRepo, type BotMessageRow } from '../repo/bot-messages.js';
import { ProviderDeliveriesRepo, ProviderDeliveryError } from '../repo/provider-deliveries.js';
import { PeerInvitationsRepo } from '../repo/peer-invitations.js';
import { ConversationMembersRepo } from '../repo/conversation-members.js';
import { AAD_OBJECT_ID_PATTERN, GlobalUsersRepo, botUserId } from '../repo/global-users.js';
import { isTestChatConversationId } from '../repo/test-chats.js';
import {
  ConversationWorker,
  RPC_CONTROL_TIMEOUT_CODE,
  isRpcControlTimeoutError,
  isSessionInitTimeoutError,
  type ActiveTurnInterruptionSnapshot,
  type BuiltinMcpFallbackInfo,
  type CopilotAuthFailureInfo,
  type PreservedSessionModeOverride,
  type SessionInitTimeoutInfo,
  type StalledTurnSnapshot,
  type TurnMeta,
  type WorkerOptions,
  type ReplyReceipt,
} from './worker.js';
import { NATIVE_SCHEDULE_SCENARIO } from './native-schedule-origins.js';
import { workerMessageStatus } from './worker-message-status.js';
import { OutboundRetry, type OutboundRetryCandidate } from './outbound-retry.js';
import { classifyLlmMessage } from './message-dispatcher.js';
import { canGuardedSteer, parseGuardedStopCommand } from './guarded-steering.js';
import {
  SessionLifecycleCoordinator,
  ConversationLifecycleError,
  settleLifecycleOperations,
  type RuntimeRestartLockOptions,
  type SuspendedWorkers,
  type SessionLifecycleStatus,
} from './session-lifecycle.js';
import { buildActorContext, wrapPrompt, type Provenance, type ProvenanceSource, type QuotedContext, type LinkContext } from './provenance.js';
import type { InboundImage } from '../teams-attachments.js';
import { credentialWarning, type InboundCredential } from '../diagnostic-redaction.js';
import { getLogger } from '../log.js';
import type { CopilotRestartResult, WorkerShutdownOptions } from './restart-copilot.js';

const olog = getLogger('orchestrator');

interface MessageCheckChatThreadBinding {
  kind: 'personal' | 'groupChat';
  chatId?: string;
  rootMessageId: string;
}

function extractMessageCheckThreadContext(activity: unknown): {
  conversationType?: string;
  chatId?: string;
  replyChainId?: string;
} {
  if (!activity || typeof activity !== 'object') return {};
  const raw = activity as {
    conversation?: { conversationType?: unknown };
    channelData?: { chat?: { id?: unknown }; replyChain?: { id?: unknown } };
  };
  const conversationType = typeof raw.conversation?.conversationType === 'string' && raw.conversation.conversationType.trim()
    ? raw.conversation.conversationType.trim()
    : undefined;
  const chatId = typeof raw.channelData?.chat?.id === 'string' && raw.channelData.chat.id.trim()
    ? raw.channelData.chat.id.trim()
    : undefined;
  const replyChainId = typeof raw.channelData?.replyChain?.id === 'string' && raw.channelData.replyChain.id.trim()
    ? raw.channelData.replyChain.id.trim()
    : undefined;
  return {
    ...(conversationType ? { conversationType } : {}),
    ...(chatId ? { chatId } : {}),
    ...(replyChainId ? { replyChainId } : {}),
  };
}
type ReplyPosted = (target: ConversationRow, messageId: string | undefined, eventId: string,
  error?: { code: string; message: string }) => void;
import type { MessageOutput } from '../message-output.js';
import type { OwnerTargetedCardOpts, RelayClient } from '../relay-client.js';
import {
  NativeSubAgentCardTracker,
  formatMainAgentTaskTitle,
  ownerOnlyTrackerRelay,
  parseMainAgentStopCardAction,
  publicTrackerRelay,
} from './native-subagent-card.js';
import { TurnStallNoticeTracker, type TurnStallNoticeEvent } from './turn-stall-notice.js';
import {
  OwnerPersonalSetupCoordinator,
  type OwnerPersonalSetupActionInput,
  type OwnerPersonalSetupActionResult,
  type OwnerPersonalSetupPromptResult,
  type OwnerPersonalSetupTrigger,
} from './owner-personal-setup-card.js';
import {
  NATIVE_PERMISSION_RELAY_CAP,
  NativePermissionManager,
  parseNativePermissionCardAction,
  type NativePermissionView,
} from './native-permissions.js';
import {
  NATIVE_ELICITATION_RELAY_CAP,
  NativeElicitationManager,
  parseNativeElicitationCardAction,
  type NativeElicitationView,
} from './native-elicitations.js';
import {
  GUARDRAIL_SETUP_RELAY_CAP,
  OWNER_TARGETED_CARDS_RELAY_CAP,
  DEFAULT_GUARDRAIL_PING_THROTTLE_MS,
  EXTERNAL_TOOL_QUERY_PRESET,
  EXTERNAL_TOOL_LIMITED_PRESET,
  buildGuardrailOwnerReminderActivity,
  buildGuardrailResolvedCard,
  buildGuardrailSetupCard,
  buildSpaceIntroActivity,
  draftFromGuardrailAction,
  isToggleChecked,
  parseGuardrailReviewCardState,
  parseGuardrailSetupCardAction,
  resolveHostTimeZone,
  resolveIntroMessageText,
  serializeGuardrailReviewCardState,
  type GuardrailKey,
  type GuardrailReviewCardState,
} from './guardrail-setup-card.js';
import { creditsToNanoAiu } from '../repo/credit-limits.js';
import { MessageChecks, type MessageCheckConfig, type MessageCheckOutcome } from './message-checks.js';
import { REVIEW_LIMITS } from './message-review.js';
import { resolveCopilotSubagentTrackerMode, resolveGlobalMessageProcessingMode, resolveEffectiveMessageProcessingMode, resolveEffectiveSteeringProfile, resolveMessageEditingEnabled, resolvePersonalThreadsEnabled, resolveTwinPeerNetworkEnabled, DEFAULT_MONOLOGUE_FILTER_MODE, resolveReactionAckMode, resolveReactionAckEmoji, DEFAULT_REACTION_ACK_MODE, DEFAULT_REACTION_ACK_EMOJI, DEFAULT_RISK_PROTECTION, DEFAULT_WORKING_HOURS, resolveWorkingHoursConfig, resolveIdleWorkerEvictionConfig, type IdleWorkerEvictionConfig, type CopilotSubagentTrackerMode, type GlobalMessageProcessingMode, type MonologueFilterMode, type ReactionAckMode, type RiskProtectionConfig, type RiskProtectionOverride, type ResolvedWorkingHoursConfig, type WorkingHoursConfig } from '../config.js';
import {
  formatClockInTimeZone,
  formatWorkingHoursArrivalNotice,
  isValidIanaTimeZone,
  isWithinWorkingHours,
  shouldHoldForWorkingHours,
  workingHoursSenderKey,
  type WorkingHoursSubject,
} from '../working-hours.js';
import {
  buildWorkingHoursIdempotencyKey,
  type ClaimedWorkingHoursBatch,
  type WorkingHoursQueueRepo,
  type WorkingHoursQueueRow,
} from '../repo/working-hours-queue.js';
import { buildScheduleTools } from './schedule-tools.js';
import {
  isScheduleConfigCoalesceEligible,
  scheduleCoalesceKey,
  type ScheduleRow,
  type SchedulesRepo,
} from '../schedule/repo.js';
import { scheduleFireTarget } from '../schedule/scanner.js';
import {
  captureScheduleAuthorizationSource, isCurrentConversationUnboundSchedule, scheduledAuthorizationContext,
  scheduledAuthorizationEvidence, scheduledAuthorizationSnapshot, type ScheduleAuthorizationSource,
} from '../schedule/authorization.js';
import { loadEffectiveMainAgent, loadPart, composeMainPrompt, loadBotPersona, loadCustomMainPrompt, resolveConversationModelConfig, type PromptPartOverride } from '../agent-files/index.js';
import {
  isSelectableModel, parseModelCommand, planModelSettings, planPendingModelSelection,
  renderModelSummary, resolvePendingModelConfig,
} from './model-command.js';
import { buildDiagnosePrompt } from './diagnose.js';
import { buildDiagnoseTools } from './diagnose-tools.js';
import { applyWorkiqMcpPolicy, countConfiguredGlobalStdioMcpServers, loadGlobalMcpConfig, resolveMcpServers, WORKIQ_MCP_ID } from './builtin-mcp.js';
import { buildConsoleSettingsTools } from './console-settings-tools.js';
import { ConsoleSettingsCommands } from './console-settings-commands.js';
import { ConsoleSettingsError, type ConsoleSettings } from '../console-settings.js';
import { buildPeerTools } from './peer-tools.js';
import { createPeerSkillProvider } from './peer-skills.js';
import { TwinPeerV2, PEER_CREATION_FAILURE_SCENARIO, conversationSessionConfigDirectory } from './peer-v2.js';
import { bindPeerInputDelivery, recordPeerSessionReceipt } from './peer-receipts.js';
import { buildPeerV2Tools } from './peer-v2-tools.js';
import { buildConversationMemberTools } from './conversation-member-tools.js';
import { buildChatThreadTools, ChatThreadSendError, type ChatThreadActor, type CreateChannelPostInput, type CreateChatThreadInput } from './chat-thread-tools.js';
import type { LocalHistoryRepo } from '../repo/local-history.js';
import { BUILTIN_SKILLS_DIR, buildHandbookTools, mergeSkillDirectories } from './handbook-tools.js';
import type {
  PeerDeliveryAcceptedEvent,
  PeerDeliveryFailedEvent,
  PeerMessageEvent,
  PeerTaskEvent,
  PeerTransport,
} from '../peer-transport.js';
import type { PeerReplyToTarget } from '../../../protocol/relay.js';

const PEER_DELIVERY_RECEIPTS_RELAY_CAP = 'peer-delivery-receipts-v1';
import { currentConversationContext, type RuntimeUrls } from '../conversation-context.js';
import { parseTeamsThreadConversationId, personalTeamsChatId, teamsChannelMessageUrl, teamsChatMessageUrl, teamsMessageUrl, teamsThreadConversationId } from '../teams-links.js';
import { buildUserRiskTool, evaluateUserRiskAccess } from './user-risk.js';
import { buildAuthorizationRecordTool, captureOwnerAuthorizationConfiguration, withOwnerConfigurationRevision, type OwnerAuthorizationConfiguration } from './authorization-records.js';
import { buildProviderTools, readProviderDeliveryGrant, type LoadedToolProvider } from './tool-providers.js';
import { assertProviderDeliverySource, createProviderDelivery } from './provider-delivery.js';
import { canonicalDeliveryJson } from './provider-delivery-content.js';
import { ToolCallerSchema, toolExecutionSource, isPeerCoordinationTool, type ExternalToolPolicy, type ExternalToolMode, type ExternalToolConfig } from './external-tool-gate.js';
import {
  getCopilotModelCatalog, getOrCreateCopilotClient, invalidateCopilotAuthCache,
  isClosedConnectionError, type CopilotModelCatalogEntry,
} from './copilot-client.js';
import { asLoginClient, CopilotLoginCoordinator, type LoginClientLike } from './copilot-login.js';
import type { MainAgentOverridesRepo } from '../repo/main-agent-overrides.js';
import {
  parseAssistantMessages,
  isFilteredByMonologueFilter,
  cardHasInteractiveAction,
  contentToText,
  isCardContent,
  type Envelope,
  type Content,
} from './response-envelope.js';
import { replySuggestedActions, SUGGESTED_ACTIONS_FOLLOWUP_TEXT, renderMentions, mentionDisplayText, type RenderMentionsOptions } from './mention-render.js';
import { buildImageAttachmentActivity, resolveImageSource, toPublicLocalImageError, type ImageSource } from './image-attachment.js';
import { buildMixedCard, imageMarkerText, MAX_MIXED_CARD_BYTES, planMarkdownDelivery, sanitizeRestrictedMarkdown } from './markdown-images.js';
import { prepareTeamsMarkdown } from './markdown-teams.js';
import {
  MonologueBuffer,
  SUBSTANTIAL_INTERIM_CHARS,
  isSubstantialInterim,
} from './monologue-buffer.js';
import {
  adoptThreadRoute,
  assertThreadSessionOwner,
  bindThreadRoute,
  resolveThreadRoute,
  type ThreadRoute,
  type ThreadRouteStores,
} from './channel-thread-routing.js';

/** Resolve the queue coalescing key for an explicitly opted-in, scriptless
 *  recurring schedule firing into an existing conversation (including an adopted
 *  channel thread that still carries its historical posting occurrence). */
export function resolveScheduleCoalesceKey(input: {
  event: Pick<InboundEvent, 'provenanceSource' | 'eventSource' | 'scheduleId' | 'scenario' | 'images'>;
  schedule: ScheduleRow | null;
  requestedConversationId: string;
  requestedKind?: string;
  route: ThreadRoute;
}): string | undefined {
  const { event, schedule, requestedConversationId, requestedKind, route } = input;
  if (event.provenanceSource !== 'schedule' || event.eventSource !== 'schedule') return undefined;
  if (!event.scheduleId || !schedule || schedule.coalesceLatest !== 1) return undefined;
  if (event.scenario !== 'pure-cron') return undefined;
  if (event.images && event.images.length > 0) return undefined;
  if (!isScheduleConfigCoalesceEligible({
    conversationId: requestedConversationId,
    conversationKind: requestedKind,
    postMode: schedule.postMode,
    script: schedule.script,
  })) return undefined;
  if (route.state !== 'direct' && route.state !== 'adopted') return undefined;
  if (route.logicalThreadId !== requestedConversationId) return undefined;
  return scheduleCoalesceKey(schedule.id);
}

const PRE_SESSION_HOST_FAILURE_PUBLIC_NOTICE =
  "Sorry — Copilot couldn't start or resume this session. Check Twin Console or logs for details.";

export interface InboundEvent {
  personalIdentity?: PersonalChatIdentity;
  /** Private runtime guard for bot delivery; never accepted from tool arguments. */
  expectedSessionId?: string;
  teamsTeamId?: string;
  /** Audit/deduplication metadata only; never added to the model prompt. */
  externalEvent?: { source: string; type: string; eventId: string; mode: 'context' | 'trigger' };
  conversationId: string;
  serviceUrl: string;
  tenantId?: string;
  text: string;
  /** Optional root message already collected in this main conversation. */
  chatRootContext?: string;
  /** Used for the TWIN-CTX block the LLM sees. */
  provenanceSource: ProvenanceSource;
  /** Used for the events row's `source` column. */
  eventSource: EventSource;
  actorName?: string;
  actorAadId?: string;
  /** Peer-verified bot identity; never used as human authorization. */
  actorBotId?: string;
  actorBotOwnerOid?: string;
  /** Original actor source for risk scoring only; does not change turn provenance or authorization. */
  actorRiskSource?: 'teams' | 'bot';
  /** Host-recorded caller source for asynchronous tool-policy selection. */
  executionSource?: string;
  actorMri?: string;
  receivedAtMs?: number;
  controlText?: string;
  blockedCredential?: InboundCredential;
  /** Other @-mentions in the same Teams message (bot mention removed).
   *  Only populated for source=teams; web-ui / schedule / test-chat leave
   *  this undefined. */
  mentions?: { displayName: string; mri?: string; aadId?: string }[];
  /** True when THIS bot was @-mentioned in the inbound Teams message. For a
   *  channel/groupChat under RSC, a message with `botMentioned === false` is
   *  RECORDED for thread context but does NOT run the model — it's flushed into
   *  the next @mention's turn. Undefined / 1:1 / non-teams ⇒ treated as addressed. */
  botMentioned?: boolean;
  /** Quoted / replied-to message inlined from the inbound activity (#54). */
  quoted?: QuotedContext;
  /** Real hyperlink targets recovered from the message body (#54). */
  links?: LinkContext[];
  /** Image attachments downloaded to local files for the model to actually see.
   *  Forwarded to the SDK as `file` attachments (a local path), NOT base64. (#54) */
  images?: InboundImage[];
  activityId?: string;
  kind?: ConversationRow['kind'];
  /** Teams-provided chat name (groupChat / channel only). Used as the
   *  displayName hint on first-seen. */
  conversationName?: string;
  threadSubject?: string;
  /** Internal short ID that binds a personal handoff event to its SDK session. */
  personalHandoffId?: string;
  scenario?: string;
  /** Private runtime marker set only after parsing a trusted Edge owner assignment. */
  personalHandoffRequested?: boolean;
  personalHandoffTaskId?: string;
  scheduleId?: string;
  scheduleAuthorization?: ScheduleAuthorizationSource;
  subAgentId?: string;
  sessionId?: string;
  /** Internal new-channel-post occurrence key (see TurnMeta.occurrenceId). */
  occurrenceId?: string;
  /** Optional queue coalescing key for deferred synthetic events (e.g. external monitors). */
  coalesceKey?: string;
  /** True when this event is being drained from the durable working-hours queue. */
  workingHoursDrained?: boolean;
  /** Deterministic first-line arrival notice for replies to a queued turn. */
  workingHoursArrivalNotice?: string;
  /** Transient inbound receipt-reaction context; stripped before persistence. */
  inboundReaction?: {
    target: InboundReactionTarget;
    send?: ReactionSender;
    claim?: () => void;
  };
}

export interface OrchestratorOptions {
  messageChecks?: MessageChecks;
  botAppId?: string;
  runtimeUrls?: RuntimeUrls;
  /** Optional bearer token provider reusing the bot's active relay auth chain. */
  getPortalToken?: () => Promise<string>;
  /** Configured bot tenant; missing identity never grants a review exemption. */
  tenantId?: string;
  /** Opt-in, fixed Teams compose shortcut on group/channel text replies. */
  mentionCompose?: { botAppId: string; displayName: string };
  suggestedActionsMode?: SuggestedActionsMode;
  /** Optional test seam for Copilot CLI `/login` flows. */
  loginClientFactory?: () => Promise<LoginClientLike>;
  ownerUpn: string;
  ownerAadId: string;
  botPersonaPath?: string;
  /** Path to the per-bot custom main-prompt overlay (ConfigPaths.customMainPromptPath).
   *  Read fresh each turn so edits apply on the next message without a restart. */
  customMainPromptPath?: string;
  /** Isolated local-eval input only; not exposed by production settings or HTTP. */
  localPromptPartOverride?: PromptPartOverride;
  /** Couple model-visible human identity and system owner identity in local evaluation. */
  localOwnerContextVisible?: boolean;
  /** Disable host-home scope intents for isolated local execution. */
  scopeIntentsEnabled?: boolean;
  /** Copilot native child cards are bot-wide On/Off. */
  copilotSubagentTrackerMode?: CopilotSubagentTrackerMode;
  mainAgentTrackerEnabled?: boolean;
  mainAgentTrackerDefault?: boolean;
  progressVisibility?: Partial<Record<ProgressTrackerSetting, ProgressVisibility>>;
  /** Global message-processing override. `per-conv` uses the per-chat value;
   * explicit steering modes also override its steering profile. */
  globalMessageProcessingMode?: GlobalMessageProcessingMode;
  /** Global "message editing" toggle. When true, the response-format edit
   *  instructions are appended so the agent may revise its earlier messages;
   *  off (default) → it only sends new messages. Sourced from local-overrides
   *  `messageEditing.enabled` at boot; live-updated via setMessageEditingEnabled. */
  messageEditingEnabled?: boolean;
  /** Route the owner's direct 1:1 messages into one Teams/Copilot thread per root. */
  personalThreadsEnabled?: boolean;
  /** Bot-global opt-in for central Twin Peer prompt/tools/directory/transport. */
  twinPeerNetworkEnabled?: boolean;
  /** Local Twin Peer 2.0 PoC opt-in, fixed until process restart. */
  twinPeerV2Enabled?: boolean;
  /** Local participant directory; does not provide a relay or task transport. */
  listPeers?: PeerTransport['listPeers'];
  /** Global tri-state "monologue mode" (`on` | `off` | `auto-delete`). `on`
   *  (DEFAULT) filters interim bare-prose monologue (only the final block is
   *  delivered); `off` posts every prose block as-is and keeps it;
   *  `auto-delete` posts interim monologue live then sweeps it once the turn's
   *  real reply lands. Messages that DO contain one or more valid JSON envelopes
   *  are always delivered, regardless of this mode. Sourced from local-overrides
   *  `monologueFilter` at boot (legacy boolean back-compat via
   *  resolveMonologueFilterMode); live-updated via setMonologueFilterMode. */
  monologueFilterMode?: MonologueFilterMode;
  /** Global reaction-ack config (mode `always`|`off`|`chat`|`channel`, DEFAULT
   *  `always`; emoji a REACTION_CATALOG type or `random`, DEFAULT `random`).
   *  Sourced from local-overrides `reactionAck` at boot; live-updated via
   *  setReactionAckConfig. Read by the inbound path (server.ts handleActivity)
   *  to decide whether/what to auto-react — mirrors monologueFilterMode. */
  reactionAckMode?: ReactionAckMode;
  reactionAckEmoji?: string;
  /** Optional outbound reaction sender used for inbound Peer message receipt reactions. */
  reactionSender?: ReactionSender;
  /** Optional test seam for injecting a deterministic reaction rate-limiter. */
  reactionLimiter?: TokenBucket;
  /** Optional Copilot SDK sandbox override from local-overrides.json. */
  sandboxOverride?: SandboxOverride;
  /** Optional test seam overriding the turn-blocking compaction stall notice delay (default 30s). */
  turnStallCompactionDelayMs?: number;
  conversations: ConversationsRepo;
  sessions: SessionsRepo;
  events: EventsRepo;
  replyResults?: ReplyResultsRepo;
  pendingEvents: PendingEventsRepo;
  botMessages: BotMessagesRepo;
  providerDeliveries?: ProviderDeliveriesRepo;
  toolProvidersDataDir?: string;
  localHistory?: LocalHistoryRepo;
  localHistoryEnabled?: boolean;
  localHistoryDefault?: boolean;
  members: ConversationMembersRepo;
  /** Only the genuine Teams ingress opts into first-message member hydration. */
  hydrateMembers?: (conversationId: string) => Promise<unknown>;
  hydrateChannelMetadata?: (conversationId: string, trigger?: 'teams' | 'manual') => Promise<unknown>;
  /** Optional only for narrow unit-test harnesses that construct Orchestrator
   *  without a migrated database. Production always supplies both fields. */
  users?: GlobalUsersRepo;
  /** Durable owner-initiated Peer reply credit sponsorship ledger (#613). */
  peerInvitations?: PeerInvitationsRepo;
  /** Optional override for bounded early-reply wait (default 3s; tests may shorten). */
  peerInvitationEarlyReplyWaitMs?: number;
  listCopilotModels?: () => Promise<CopilotModelCatalogEntry[]>;
  externalToolPolicy?: ExternalToolPolicy;
  riskProtection?: RiskProtectionConfig;
  /** Working hours with 24/7 exceptions for named people and bots (#552). */
  workingHoursQueue?: WorkingHoursQueueRepo;
  workingHours?: ResolvedWorkingHoursConfig;
  /** Clock seam for deterministic working-hours testing. Defaults to Date.now. */
  workingHoursNow?: () => number;
  /** First-mention Guardrail Setup Card for newly added non-1:1 chats/channels (#1830).
   *  Production server.ts defaults this to true unless opted out in local-overrides.json. */
  guardrailSetupPromptEnabled?: boolean;
  saveGuardrailSetupPromptEnabled?: (enabled: boolean) => Promise<void>;
  saveRiskProtectionConfig?: (patch: RiskProtectionOverride) => Promise<RiskProtectionConfig>;
  saveWorkingHoursConfig?: (config: WorkingHoursConfig) => Promise<WorkingHoursConfig>;
  guardrailSetupPingThrottleMs?: number;
  guardrailSetupNow?: () => number;
  /** Default effective GitHub Copilot Connectors state in Owner 1:1 when unset (NULL).
   *  TwinX OSS defaults to false (strict opt-in). */
  ownerPersonalSetupDefaultConnectorsEnabled?: boolean;
  ownerPersonalSetupNow?: () => number;
  /** Optional hook called when a worker encounters a Copilot CLI auth failure. */
  onCopilotAuthFailure?: (info: CopilotAuthFailureInfo) => void;
  /** Optional hook called when Owner `/login` changes Copilot CLI auth state. */
  onCopilotAuthChanged?: (reason?: 'login' | 'switch' | 'logout') => void;
  /** Automatic idle-worker eviction config (#1807). Defaults to enabled (max 20 loaded). */
  idleWorkerEviction?: Partial<IdleWorkerEvictionConfig>;
  /** Optional upper bound (ms) for idle-worker eviction disconnect teardown. Defaults to 10s. */
  idleWorkerDisconnectTimeoutMs?: number;
  /** Optional wall-clock budget (ms) for proactive pre-session eviction. Defaults to 10s. */
  proactiveEvictionBudgetMs?: number;
  /** Optional rolling window (ms) for aggregating cross-worker createSession 60s timeouts. Defaults to 10m. */
  sessionInitTimeoutWindowMs?: number;
  /** Test seam for observing configured global stdio MCP server count (read-only). */
  observeGlobalStdioMcpServerCount?: () => number | null;
  /** Cron-schedule store. Threaded into the per-conversation
   *  `manage_cron_schedule` tool so the main agent can create/list/update/delete
   *  calendar-recurring triggers scoped to its own chat. */
  schedules: SchedulesRepo;
  ownerPortalUrl?: string;
  relay?: RelayClient;
  output?: MessageOutput;
  peerTransport?: PeerTransport;
  /** Per-slug runtime override store layered on top of the agents/main/<slug>.md
   *  frontmatter defaults (settings page → MainAgentOverridesRepo). Optional —
   *  when omitted, the file frontmatter is used verbatim (no overrides). */
  mainOverrides?: MainAgentOverridesRepo;
  /** Optional callback invoked for every SDK session event (for SSE debug stream). */
  onSdkMessage?: (conversationId: string, event: SessionEvent) => void;
  /** Optional callback invoked whenever pending native permission requests change for a conversation. */
  onNativePermissionsChanged?: (conversationId: string, items: NativePermissionView[]) => void;
  /** Optional callback invoked whenever pending native elicitation requests change for a conversation. */
  onNativeElicitationsChanged?: (conversationId: string, items: NativeElicitationView[]) => void;
  /** Optional callback invoked once after each (re)created session with the
   *  SDK's persisted event history. Used by the SDK debug panel to backfill
   *  the snapshot header on warm/resumed sessions. */
  onSdkBackfill?: (conversationId: string, events: SessionEvent[]) => void;
  /** Best-effort reset of the in-memory SDK debug snapshot. */
  onSessionReset?: (conversationId: string) => void;
  /** Optional callback invoked for every persisted event row. */
  onEventAppended?: (conversationId: string, eventRow: EventRowLike) => void;
  /** Owner-installed local tool providers (`<dataDir>/tool-providers.json`),
   *  loaded once at startup. Their tools are appended after the built-ins. */
  toolProviders?: readonly LoadedToolProvider[];
  /** Test seam for constructing controlled workers. */
  createWorker?: (options: WorkerOptions) => ConversationWorker;
  log?: (line: string) => void;
}

export interface EventRowLike {
  id: string;
  ts: number;
  source: string;
  actorKind: string;
  actorName: string | null;
  kind: string;
  text: string | null;
}

export interface IdleWorkerEvictionStatus {
  enabled: boolean;
  maxLoadedWorkers: number;
  loadedWorkers: number;
  lastSweepAt: number | null;
  lastEvictedCount: number;
  totalEvictedCount: number;
  disconnectTimeoutCount: number;
  lastDisconnectTimeoutAt: number | null;
}

export interface IdleWorkerEvictionSweepResult {
  scanned: number;
  evicted: Array<{ conversationId: string; reason: 'lru'; idleMs: number }>;
  skipped: Array<{ conversationId: string; reason: string }>;
  skippedByReason: Record<string, number>;
}

export interface SessionInitTimeoutsSnapshot {
  count: number;
  distinctWorkers: number;
  crossSession: boolean;
  windowMs: number;
  items: SessionInitTimeoutInfo[];
}

export interface SharedCliWedgeSnapshot {
  suspected: boolean;
  reasons: Array<'opener-stall' | 'create-session-timeout-storm'>;
  stalledTurnCount: number;
  timedOutInitWorkers: number;
  timedOutInitCount: number;
  loadedWorkers: number;
  maxLoadedWorkers: number;
  globalStdioMcpServers: number | null;
  recommendation: string | null;
}

const IDLE_WORKER_SWEEP_INTERVAL_MS = 5 * 60_000;
const IDLE_WORKER_MIN_IDLE_MS = 60_000;
const IDLE_WORKER_DISCONNECT_TIMEOUT_MS = 10_000;
const PROACTIVE_EVICTION_BUDGET_MS = 10_000;
const SESSION_INIT_TIMEOUT_WINDOW_MS = 10 * 60_000;
const MAX_TRACKED_SESSION_INIT_TIMEOUTS = 100;
const HIGH_STDIO_MCP_SERVER_THRESHOLD = 8;

interface WorkerEntry {
  worker: ConversationWorker;
  lastTurnAt: number;
  configuredModel?: string;
  isPeerV2Managed?: boolean;
  /** True when assembled in opt-in debug-only main-session Attended TUI mode (#1874). */
  isAttendedMain?: boolean;
}

interface ReplyResultCapture {
  origin?: string;
  blocks: Content[];
  withheld: Set<string | undefined>;
  pendingReviews: Set<Promise<void>>;
  mentionFailure?: { eventId: string; code: 'MENTION_UNRESOLVED' | 'PEER_INVITATION_UNRESOLVED' };
}

interface ReplyResultScope {
  worker?: ConversationWorker;
  capture?: ReplyResultCapture;
  readonly revisionEventId?: string;
}

export { ConversationLifecycleError, type ConversationLifecycleErrorCode } from './session-lifecycle.js';

export interface StartNewConversationSessionResult {
  previousSdkSessionId: string | null;
  hadRunningWorker: boolean;
  boundaryEvent: EventRow;
}

export interface WorkerRestartContext {
  reason?: 'worker-restart' | 'restart-all';
  scope?: 'single' | 'channel-wide' | 'scope-wide' | 'personal-scope' | 'conversation-restart' | 'runtime-restart';
  route?: string;
  requestedConversationId?: string;
}

export interface InterruptedTurnNotification {
  status: 'sent' | 'skipped' | 'failed';
  messageId?: string;
  errorCode?: string;
  reason?: string;
}

export interface InterruptedTurnOutcome {
  conversationId: string;
  native: boolean;
  generation: number | null;
  visibleReplyCount: number;
  reason: 'worker-restart' | 'restart-all';
  scope: string;
  route: string;
  canceledEventIds: string[];
  interruptionEventId: string | null;
  notification?: InterruptedTurnNotification;
}

export interface WorkerShutdownOutcome {
  hadRunningWorker: boolean;
  conversationId: string;
  interrupted: InterruptedTurnOutcome | null;
}

/** One conversation's turn workload, as reported by
 *  `Orchestrator.workloadSnapshot()` for diagnostics and restart gating. */
export interface WorkloadTurn {
  conversationId: string;
  displayName: string | null;
  pendingDepth: number;
  /** True during a worker turn, Teams typing pulse or feedback card action;
   *  false when merely queued (pendingDepth > 0). */
  inFlight: boolean;
}

/** How often to re-send the Teams typing indicator (Teams expires it after a
 *  few seconds). */
const TYPING_INTERVAL_MS = 4_000;
/** Safety cap on a single turn's typing pulse, in case onTurnEnd never fires. */
const TYPING_MAX_MS = 10 * 60 * 1000;

/** One interim bare-prose monologue message posted live in `auto-delete` mode,
 *  tracked so it can be swept from Teams once the turn's real reply lands (or at
 *  turn end if none did). Each is ALSO recorded as a local `botPosted` event
 *  (marker `raw.op:'auto-delete-interim'`) so the Web UI keeps the full progress
 *  narration permanently — the Teams message is deleted on sweep, but the local
 *  event survives and is re-tagged "posted to Teams, then auto-removed". The
 *  turn's FINAL prose block is promoted to the real reply instead of being
 *  swept (see promoteInterimToReply). */
interface AutoDeleteInterim {
  publication?: { messageId: string; conversationId: string; sentAt: number };
  /** Resolves when the interim's post attempt settles (success or failure). */
  post: Promise<void>;
  /** Teams messageId once posted (null while in flight or if the post failed). */
  messageId: string | null;
  /** Local UI event id appended for this interim (null if the append failed).
   *  Used to mark the event swept on sweep, or reconcile it to a real reply on
   *  promotion. */
  eventId: string | null;
  /** Trimmed prose content — reused for bot_messages.record when this interim is
   *  the turn's final block and gets promoted to the real reply. */
  text: string;
  raiRejected?: boolean;
}

/**
 * P2 policy (shared threshold/helper live in monologue-buffer.ts). A bare-prose
 * interim longer than SUBSTANTIAL_INTERIM_CHARS is treated as a real answer and
 * is NEVER discarded, in EITHER
 * monologue mode — the two modes then differ ONLY in visibility, not in whether
 * a substantial block survives:
 *   - `auto-delete`: the block was posted on hold → it is KEPT on Teams (not
 *     swept) — see sweepAutoDeleteInterims.
 *   - `on`: the block was held (never posted) → it is DELIVERED via the normal
 *     reply path instead of hidden — see filterOrDeliverInterstitial.
 * Worst case either way = one extra message stays; never a discarded answer.
 * Rationale from the 2026-07 wipe analysis: the answer that got wiped was 3153
 * chars, while the interim progress narration that was CORRECTLY discarded
 * measured 49 and 489 chars — so 1000 cleanly separates "throwaway progress
 * line" from "substantial answer" on the observed data. A pure length rule is
 * used (not "multi-paragraph") to avoid keeping short-but-multiline narration.
 */
export interface UpdateIdleBlocker {
  kind: 'conversation' | 'test-chat' | 'subagent' | 'system';
  id: string;
  title: string;
  detail: string;
  teamsThreadUrl: string | null;
  consolePath: string | null;
  canStop: boolean;
}

const BUILTIN_MCP_FALLBACK_REASON_MAX_CHARS = 600;
const BUILTIN_MCP_FALLBACK_STDERR_PREFIX_MAX_CHARS = 180;
const BUILTIN_MCP_NPM_ERROR_RE = /\b(?:npx|npm|TWIN_NPM_REGISTRY)\b|registry\.npmjs\.org|\b(?:npm|package)\s+registry\b/i;
const BUILTIN_MCP_SANDBOX_REASON_RE = /\b(?:inside|by|in)\s+(?:the\s+)?(?:os\s+|command\s+|mxc\s+)?sandbox\b|\bmxc\b|processcontainer|appcontainer|sandboxMcpServers/i;
const WORKIQ_CONSOLE_LOCATION = 'this conversation\'s **MCP tools** (or **Twin Console → Settings → WorkIQ default** for new conversations)';

function truncateMiddle(text: string, maxLength: number, headRatio: number): string {
  if (text.length <= maxLength) return text;
  const separator = ' ... ';
  if (maxLength <= separator.length + 2) return text.slice(0, maxLength);
  const available = maxLength - separator.length;
  const headLen = Math.max(1, Math.floor(available * headRatio));
  const tailLen = Math.max(1, available - headLen);
  return `${text.slice(0, headLen).trimEnd()}${separator}${text.slice(text.length - tailLen).trimStart()}`;
}

export function formatBuiltinMcpFallbackReason(
  rawInput: string,
  defaultReason: string,
  maxLength = BUILTIN_MCP_FALLBACK_REASON_MAX_CHARS,
): string {
  const sanitized = redactReviewError(rawInput)
    .replace(/[\r\n\t]+/g, ' ')
    .replace(/\s{2,}/g, ' ')
    .trim();
  if (!sanitized) return defaultReason;
  if (sanitized.length <= maxLength) return sanitized;

  const stderrMatch = /\bServer stderr\b\s*:?\s*/i.exec(sanitized);
  if (stderrMatch) {
    const rawPrefix = sanitized.slice(0, stderrMatch.index).trim();
    const stderrBody = sanitized.slice(stderrMatch.index + stderrMatch[0].length).trim();
    if (stderrBody.length > 0) {
      const prefixLimit = Math.min(BUILTIN_MCP_FALLBACK_STDERR_PREFIX_MAX_CHARS, Math.floor(maxLength * 0.3));
      const prefix = rawPrefix.length > prefixLimit
        ? `${rawPrefix.slice(0, Math.max(0, prefixLimit - 3)).trimEnd()}...`
        : rawPrefix;
      const joiner = prefix ? ' Server stderr: ' : 'Server stderr: ';
      const stderrBudget = maxLength - prefix.length - joiner.length;
      if (stderrBudget >= 32) {
        return `${prefix}${joiner}${truncateMiddle(stderrBody, stderrBudget, 0.55)}`;
      }
    }
  }
  return truncateMiddle(sanitized, maxLength, 0.45);
}

export function buildBuiltinMcpFallbackNotice(info: BuiltinMcpFallbackInfo): {
  reason: string;
  notice: string;
  sandboxConfined: boolean;
  mcpSandboxed: boolean;
  sandboxOutboundBlocked: boolean;
  fingerprint: string;
} {
  const defaultReason = info.phase === 'runtime-disconnected'
    ? 'WorkIQ MCP connection closed unexpectedly.'
    : 'WorkIQ MCP server failed to start.';
  const sanitizedRaw = redactReviewError(info.reason)
    .replace(/[\r\n\t]+/g, ' ')
    .replace(/\s{2,}/g, ' ')
    .trim();
  const reason = formatBuiltinMcpFallbackReason(info.reason, defaultReason);
  const mcpSandboxed = info.sandbox?.mcpSandboxed === true;
  const sandboxOutboundBlocked = mcpSandboxed && info.sandbox?.allowOutbound === false;
  const sandboxOutboundAllowed = mcpSandboxed && info.sandbox?.allowOutbound === true;
  const sandboxSignalInReason = info.sandbox === undefined && BUILTIN_MCP_SANDBOX_REASON_RE.test(sanitizedRaw);
  const sandboxConfined = info.phase !== 'runtime-disconnected' && (mcpSandboxed || sandboxSignalInReason);

  const headline = sandboxConfined
    ? (info.retried
      ? '⚠️ **WorkIQ timed out while starting inside the OS sandbox** (even after retrying once) and was temporarily disabled for this session so your conversation can continue normally.'
      : '⚠️ **WorkIQ could not start inside the OS sandbox** and was temporarily disabled for this session so your conversation can continue normally.')
    : info.retried
      ? '⚠️ **WorkIQ timed out while starting** (even after retrying once) and was temporarily disabled for this session so your conversation can continue normally.'
      : info.phase === 'runtime-disconnected'
        ? '⚠️ **WorkIQ disconnected unexpectedly** and was temporarily disabled for this session so your conversation can continue normally.'
        : '⚠️ **WorkIQ could not start** and was temporarily disabled for this session so your conversation can continue normally.';

  const observedSandboxPolicy = sandboxOutboundBlocked
    ? 'Observed sandbox policy: MCP servers are sandboxed (`sandboxMcpServers: true`) with outbound network disabled (`allowOutbound: false`).'
    : sandboxOutboundAllowed
      ? 'Observed sandbox policy: MCP servers are sandboxed (`sandboxMcpServers: true`) with outbound network allowed (`allowOutbound: true`).'
      : mcpSandboxed
        ? 'Observed sandbox policy: MCP servers are sandboxed (`sandboxMcpServers: true`).'
        : 'Observed failure references OS sandbox confinement.';

  const sandboxConfigGuidance = 'To keep current sandbox restrictions, manage WorkIQ in '
    + `${WORKIQ_CONSOLE_LOCATION}. If you intentionally want to change sandbox rules, review the security impact and edit global \`sandbox\` or per-conversation \`sandbox.conversations\` in \`<bot-data-dir>/local-overrides.json\`, then restart \`twin-main\`.`;

  const nextSteps = sandboxConfined
    ? (sandboxOutboundBlocked && !info.retried
      ? `Next steps: ${observedSandboxPolicy} If the error above is caused by sandbox network or path restrictions, restarting this conversation or clicking **Save & Restart** will repeat the failure under the same policy. ${sandboxConfigGuidance}`
      : `Next steps: ${observedSandboxPolicy} If the failure was transient, send \`/restart\` to reload only this conversation's worker; if the error above is caused by sandbox path or network restrictions, restarting will repeat it until the policy changes. ${sandboxConfigGuidance}`)
    : info.phase === 'runtime-disconnected'
      ? `Next steps: send \`/restart\` to reload only this conversation's worker (no need to restart Twin or Copilot), or manage WorkIQ in ${WORKIQ_CONSOLE_LOCATION}.`
      : BUILTIN_MCP_NPM_ERROR_RE.test(sanitizedRaw)
        ? `Next steps: send \`/restart\` to reload only this conversation's worker (no need to restart Twin or Copilot), or check \`npx\` / npm network access (\`TWIN_NPM_REGISTRY\` on corporate networks) and manage WorkIQ in ${WORKIQ_CONSOLE_LOCATION}.`
        : `Next steps: send \`/restart\` to reload only this conversation's worker (no need to restart Twin or Copilot), check local Twin logs for full diagnostics, or manage WorkIQ in ${WORKIQ_CONSOLE_LOCATION}.`;

  const notice = [headline, `Reason: ${reason}`, nextSteps].join('\n\n');
  const fingerprint = JSON.stringify({
    phase: info.phase,
    retried: info.retried === true,
    mcpSandboxed,
    sandboxOutboundBlocked,
    sandboxOutboundAllowed,
    sandboxConfined,
    reason,
  });
  return { reason, notice, sandboxConfined, mcpSandboxed, sandboxOutboundBlocked, fingerprint };
}

export const RELAY_ACTIVITY_MAX_BYTES = 100 * 1024;
export const RELAY_ACTIVITY_MAX_THREADS = 50;

export interface RelayActivityThreadInput {
  conversationId: string;
  title: string;
  kind: string;
  inFlight: boolean;
  pendingDepth: number;
  detail: string;
  consolePath: string | null;
  teamsThreadUrl: string | null;
  currentTurnMessage: string | null;
  actorName: string | null;
  source: string | null;
  startedAt: number | null;
}

/**
 * Build a Relay `botState` (`activity`) payload that always preserves the exact
 * `activeTurns` count before truncation and fits the full UTF-8 JSON payload
 * strictly inside `maxBytes` (default 100 KiB), even for multibyte previews.
 */
export function buildRelayActivityPayload(
  threads: readonly RelayActivityThreadInput[],
  maxBytes = RELAY_ACTIVITY_MAX_BYTES,
  pendingPermissionCount = 0,
): { activeTurns: number; activeThreads: RelayActivityThreadInput[]; pendingPermissionCount?: number } {
  const activeTurns = threads.length;
  const activeThreads: RelayActivityThreadInput[] = [];
  const payload = { activeTurns, activeThreads, ...(pendingPermissionCount > 0 ? { pendingPermissionCount } : {}) };
  if (activeTurns === 0) return payload;

  const budget = Math.max(64, Math.floor(maxBytes));
  const fits = (next: RelayActivityThreadInput): boolean => (
    Buffer.byteLength(JSON.stringify({ ...payload, activeThreads: [...activeThreads, next] }), 'utf8') <= budget
  );

  for (const t of threads.slice(0, RELAY_ACTIVITY_MAX_THREADS)) {
    const full: RelayActivityThreadInput = {
      conversationId: t.conversationId.slice(0, 180),
      title: t.title.slice(0, 100),
      kind: t.kind.slice(0, 24),
      inFlight: Boolean(t.inFlight),
      pendingDepth: t.pendingDepth,
      detail: t.detail.slice(0, 80),
      consolePath: t.consolePath ? t.consolePath.slice(0, 240) : null,
      teamsThreadUrl: t.teamsThreadUrl ? t.teamsThreadUrl.slice(0, 400) : null,
      currentTurnMessage: t.currentTurnMessage ? t.currentTurnMessage.slice(0, 160) : null,
      actorName: t.actorName ? t.actorName.slice(0, 60) : null,
      source: t.source ? t.source.slice(0, 24) : null,
      startedAt: t.startedAt,
    };
    if (fits(full)) {
      activeThreads.push(full);
      continue;
    }
    const compact: RelayActivityThreadInput = {
      ...full,
      title: full.title.slice(0, 40),
      consolePath: null,
      teamsThreadUrl: null,
      currentTurnMessage: null,
    };
    if (fits(compact)) {
      activeThreads.push(compact);
    } else {
      break;
    }
  }
  return payload;
}

export class Orchestrator {
  lastUpdateActivityAt = Date.now();
  private updatePaused = false;
  private admissions = 0;
  private lastCrossSessionStallKey: string | null = null;
  private recentSessionInitTimeouts: SessionInitTimeoutInfo[] = [];
  private lastSessionInitTimeoutWarningKey: string | null = null;
  private readonly lastBuiltinMcpFallbackNotice = new Map<string, string>();
  private readonly queuedReactions: QueuedReactionTracker;
  private activeWarmup: Promise<{ abortedOnTimeout: boolean }> | null = null;

  tryPauseForUpdate(): boolean {
    if (this.updatePaused || !this.isIdleForUpdate()) return false;
    this.updatePaused = true;
    return true;
  }

  resumeAfterUpdateFailure(): void {
    this.updatePaused = false;
  }

  isIdleForUpdate(): boolean {
    return !this.lifecycle.hasMaintenance() && this.admissions === 0 && this.workloadSnapshot().length === 0
      && [...this.workers.entries()].every(([id, entry]) => !entry.worker.isBusy() && !this.lifecycle.isLocked(id));
  }

  activeThreadsSnapshot(): Array<{
    conversationId: string;
    title: string;
    kind: string;
    inFlight: boolean;
    pendingDepth: number;
    detail: string;
    consolePath: string | null;
    teamsThreadUrl: string | null;
    currentTurnMessage: string | null;
    actorName: string | null;
    source: string | null;
    startedAt: number | null;
  }> {
    const workloadById = new Map(this.workloadSnapshot().map(row => [row.conversationId, row]));
    const convIds = new Set<string>(workloadById.keys());
    for (const [id, entry] of this.workers.entries()) {
      if (entry.worker.isBusy()) convIds.add(id);
    }

    const out: Array<{
      conversationId: string;
      title: string;
      kind: string;
      inFlight: boolean;
      pendingDepth: number;
      detail: string;
      consolePath: string | null;
      teamsThreadUrl: string | null;
      currentTurnMessage: string | null;
      actorName: string | null;
      source: string | null;
      startedAt: number | null;
    }> = [];

    for (const id of convIds) {
      const row = workloadById.get(id);
      const entry = this.workers.get(id);
      const inFlight = (row?.inFlight ?? false) || !!entry?.worker.isBusy();
      const pendingDepth = row?.pendingDepth ?? this.opts.pendingEvents.depth(id);
      if (!inFlight && pendingDepth <= 0) continue;

      const conv = this.opts.conversations.getEffective(id) ?? this.opts.conversations.get(id);
      const title = conv?.displayName?.trim() || row?.displayName?.trim() || id;
      let teamsThreadId: string | undefined;
      let consolePath: string | null = conv ? `#/conversations/${encodeURIComponent(id)}` : null;
      if (isPendingChannelThread(id)) {
        const route = resolveThreadRoute({ conversationId: id }, this.threadRouteStores);
        if (route.teamsThreadId) {
          teamsThreadId = route.teamsThreadId;
          consolePath = `#/conversations/${encodeURIComponent(route.teamsThreadId)}`;
        } else if (route.channelScopeId && route.occurrenceId) {
          consolePath = `#/conversations/${encodeURIComponent(route.channelScopeId)}?occurrence=${encodeURIComponent(route.occurrenceId)}`;
        }
      }
      const convCtx = conv
        ? currentConversationContext(conv, {
            botAppId: this.opts.botAppId,
            ...(teamsThreadId ? { teamsThreadId } : {}),
          })
        : null;
      const latestMsgId = this.opts.events.latestTeamsMessage(id)?.messageId
        ?? (teamsThreadId ? this.opts.events.latestTeamsMessage(teamsThreadId)?.messageId : null);
      const teamsThreadUrl = convCtx
        ? (teamsMessageUrl(convCtx, latestMsgId) ?? convCtx.teamsThreadUrl)
        : null;
      const preview = entry?.worker.currentTurnPreview?.() ?? {
        message: null,
        actorName: null,
        source: null,
        startedAt: null,
      };
      const parts: string[] = [];
      if (row?.inFlight) parts.push('Active turn');
      else if (entry?.worker.isBusy()) parts.push('Busy');
      if (pendingDepth > 0) parts.push(`${pendingDepth} queued`);
      out.push({
        conversationId: id,
        title,
        kind: conv?.kind ?? 'conversation',
        inFlight,
        pendingDepth,
        detail: parts.join(' · ') || 'Active',
        consolePath,
        teamsThreadUrl,
        currentTurnMessage: preview.message,
        actorName: preview.actorName,
        source: preview.source,
        startedAt: preview.startedAt,
      });
    }
    return out;
  }

  private relayActivityTimer: ReturnType<typeof setTimeout> | null = null;
  private relayMetricsSampler: HostMetricsSampler | null = null;
  private relayMetricsInitTimer: ReturnType<typeof setTimeout> | null = null;
  private relayMetricsTimer: ReturnType<typeof setInterval> | null = null;

  /**
   * Publish periodic host CPU/memory/disk metrics over the generic `botState`
   * Socket.IO topic (`metrics`, ~180 B every 30s). Zero Relay schema coupling.
   */
  startRelayMetricsPublishing(intervalMs = 30_000, diskPath?: string): void {
    const relay = this.opts.relay;
    if (this.closed || this.relayMetricsTimer || !relay || typeof relay.setBotState !== 'function') return;
    const sampler = new HostMetricsSampler({ diskPath });
    this.relayMetricsSampler = sampler;
    const publish = () => {
      if (this.closed) return;
      const m = sampler.sample();
      relay.setBotState('metrics', {
        cpuPercent: m.cpuPercent,
        cpuCores: m.cpuCores,
        loadAvg1m: m.loadAvg1m,
        memTotalBytes: m.memTotalBytes,
        memUsedBytes: m.memUsedBytes,
        memFreeBytes: m.memFreeBytes,
        memUsedPercent: m.memUsedPercent,
        diskLabel: m.diskLabel,
        diskTotalBytes: m.diskTotalBytes,
        diskUsedBytes: m.diskUsedBytes,
        diskFreeBytes: m.diskFreeBytes,
        diskUsedPercent: m.diskUsedPercent,
        uptimeSec: m.uptimeSec,
        processRssBytes: m.processRssBytes,
        sampledAt: m.sampledAt,
      });
    };
    this.relayMetricsInitTimer = setTimeout(() => {
      this.relayMetricsInitTimer = null;
      publish();
    }, 2_000);
    this.relayMetricsInitTimer.unref?.();
    this.relayMetricsTimer = setInterval(publish, Math.max(5_000, intervalMs));
    this.relayMetricsTimer.unref?.();
  }

  stopRelayMetricsPublishing(): void {
    if (this.relayMetricsInitTimer) {
      clearTimeout(this.relayMetricsInitTimer);
      this.relayMetricsInitTimer = null;
    }
    if (this.relayMetricsTimer) {
      clearInterval(this.relayMetricsTimer);
      this.relayMetricsTimer = null;
    }
    this.relayMetricsSampler?.stop();
    this.relayMetricsSampler = null;
  }

  /**
   * Publish a compact summary of active threads over the generic `botState`
   * Socket.IO topic (`activity`). Coalesced via a 150ms timer to collapse rapid
   * turn transitions while preserving exact `activeTurns` and fitting the
   * serialized JSON strictly within Relay's UTF-8 byte budget.
   */
  publishRelayActivity(immediate = false): void {
    const relay = this.opts.relay;
    if (!relay || typeof relay.setBotState !== 'function') return;
    if (!immediate) {
      if (this.relayActivityTimer) return;
      this.relayActivityTimer = setTimeout(() => {
        this.relayActivityTimer = null;
        this.publishRelayActivity(true);
      }, 150);
      this.relayActivityTimer.unref?.();
      return;
    }
    if (this.relayActivityTimer) {
      clearTimeout(this.relayActivityTimer);
      this.relayActivityTimer = null;
    }
    if (this.closed) {
      // Clear via explicit null (rate-limit exempt on Relay) on shutdown.
      relay.setBotState('activity', null);
      return;
    }
    // Always publish an explicit payload — including `{ activeTurns: 0, activeThreads: [] }`
    // when idle — so Relay retains `topics.activity` in SSE snapshots and SharedRelayClient
    // replays idle state across Socket.IO reconnects. Older bots that never report `activity`
    // omit the topic so SSE consumers can distinguish unknown from idle.
    const rawThreads = this.activeThreadsSnapshot();
    relay.setBotState('activity', buildRelayActivityPayload(rawThreads, RELAY_ACTIVITY_MAX_BYTES, this.nativePermissions.pendingCount()));
  }

  updateIdleBlockers(): UpdateIdleBlocker[] {
    const out: UpdateIdleBlocker[] = [];
    const workloadById = new Map(this.workloadSnapshot().map(row => [row.conversationId, row]));
    const convIds = new Set<string>(workloadById.keys());
    const maint = this.lifecycle.maintenanceSnapshot();
    for (const [id, entry] of this.workers.entries()) {
      if (entry.worker.isBusy() || (!maint.global && this.lifecycle.isLocked(id))) convIds.add(id);
    }
    const nonConvRestoring: string[] = [];
    for (const restoring of maint.restoring) {
      if (restoring.key.startsWith('internal:')) nonConvRestoring.push(restoring.key);
      else convIds.add(restoring.key);
    }

    let coveredConversationMaintenance = false;
    for (const id of convIds) {
      const row = workloadById.get(id);
      const entry = this.workers.get(id);
      const locked = this.lifecycle.isLocked(id);
      if (locked) coveredConversationMaintenance = true;
      const inFlight = row?.inFlight ?? false;
      const pendingDepth = row?.pendingDepth ?? this.opts.pendingEvents.depth(id);
      const workerBusy = !!entry?.worker.isBusy();
      const conv = this.opts.conversations.getEffective(id) ?? this.opts.conversations.get(id);
      const title = conv?.displayName?.trim() || row?.displayName?.trim() || id;
      let teamsThreadId: string | undefined;
      let consolePath: string | null = conv ? `#/conversations/${encodeURIComponent(id)}` : null;
      if (isPendingChannelThread(id)) {
        const route = resolveThreadRoute({ conversationId: id }, this.threadRouteStores);
        if (route.teamsThreadId) {
          teamsThreadId = route.teamsThreadId;
          consolePath = `#/conversations/${encodeURIComponent(route.teamsThreadId)}`;
        } else if (route.channelScopeId && route.occurrenceId) {
          consolePath = `#/conversations/${encodeURIComponent(route.channelScopeId)}?occurrence=${encodeURIComponent(route.occurrenceId)}`;
        }
      }
      const teamsThreadUrl = conv
        ? currentConversationContext(conv, {
            botAppId: this.opts.botAppId,
            ...(teamsThreadId ? { teamsThreadId } : {}),
          }).teamsThreadUrl
        : null;
      const parts: string[] = [];
      if (locked) parts.push('Maintenance');
      else if (inFlight) parts.push('Active turn');
      else if (workerBusy) parts.push('Busy');
      if (pendingDepth > 0) parts.push(`${pendingDepth} queued`);
      out.push({
        kind: 'conversation',
        id,
        title,
        detail: parts.join(' · ') || 'Busy',
        teamsThreadUrl,
        consolePath,
        canStop: !locked && !!conv && (!!entry?.worker.isTurnInFlight() || pendingDepth > 0),
      });
    }

    for (const key of nonConvRestoring) {
      out.push({
        kind: 'system',
        id: key,
        title: key,
        detail: 'Restoring',
        teamsThreadUrl: null,
        consolePath: null,
        canStop: false,
      });
    }
    if (maint.global || (this.lifecycle.hasMaintenance() && !coveredConversationMaintenance && nonConvRestoring.length === 0)) {
      out.push({ kind: 'system', id: 'maintenance', title: 'Session maintenance', detail: 'In progress', teamsThreadUrl: null, consolePath: null, canStop: false });
    }
    if (this.admissions > 0) {
      out.push({ kind: 'system', id: 'admissions', title: 'Inbound admission', detail: `${this.admissions} in progress`, teamsThreadUrl: null, consolePath: null, canStop: false });
    }
    return out;
  }

  maintenanceSnapshot() { return this.lifecycle.maintenanceSnapshot(); }

  private async admit<T>(action: () => Promise<T>): Promise<T> {
    if (this.updatePaused) throw new Error('Twin is restarting after an update; retry after it reconnects.');
    this.admissions++;
    this.lastUpdateActivityAt = Date.now();
    try { return await action(); }
    finally {
      this.admissions--;
      this.lastUpdateActivityAt = Date.now();
    }
  }
  getExternalToolConfig() {
    return { ...(this.opts.externalToolPolicy?.config() ?? { mode: 'all' as const }),
      enabled: this.opts.externalToolPolicy?.enabled() ?? false };
  }

  getIdentityToolConfig(id: string) {
    const policy = this.opts.externalToolPolicy?.identity(id)
      ?? { override: null, effective: { mode: 'all' as const }, inherited: { mode: 'all' as const } };
    return { ...policy, enabled: this.opts.externalToolPolicy?.enabled() ?? false };
  }

  setIdentityToolConfig(id: string, policy: ExternalToolConfig | null): void {
    if (!this.opts.externalToolPolicy) throw new Error('External tool policy is unavailable.');
    this.opts.externalToolPolicy.setIdentity(id, policy);
  }

  async getExternalToolCatalog() {
    const client = await getOrCreateCopilotClient();
    const builtin = await client.rpc.tools.list({});
    const choices = new Map(builtin.tools.map(tool => [`builtin:${tool.name}`,
      { id: `builtin:${tool.name}`, name: tool.name, description: tool.description }]));
    for (const { worker } of this.workers.values()) {
      for (const choice of await worker.externalToolChoices()) choices.set(choice.id, choice);
    }
    return [...choices.values()].map(choice => ({ ...choice, peerCoordination: isPeerCoordinationTool(choice.id) }))
      .sort((a, b) => a.id.localeCompare(b.id));
  }

  private async applyExternalToolModeLocked(
    mode: ExternalToolMode,
    tools: string[] | undefined,
    enabled: boolean,
    opts?: { skipWorkerRestart?: boolean },
  ): Promise<{ restartedWorkers: number }> {
    const policy = this.opts.externalToolPolicy;
    if (!policy) throw new Error('External tool policy is unavailable.');
    if (opts?.skipWorkerRestart || enabled === policy.enabled()) {
      policy.set(mode, tools, enabled);
      return { restartedWorkers: 0 };
    }
    const suspended = await this.suspendWorkersForRestart();
    const operations: Promise<unknown>[] = [];
    try { policy.set(mode, tools, enabled); }
    catch (error) {
      olog.error('tool policy update failed', { enabled, error: error instanceof Error ? error.stack : String(error) });
      operations.push(Promise.reject(error));
    }
    operations.push(suspended.resume());
    await settleLifecycleOperations(operations);
    olog.info('tool permission feature set', { enabled, restartedWorkers: suspended.stopped });
    return { restartedWorkers: suspended.stopped };
  }

  async setExternalToolMode(
    mode: ExternalToolMode,
    tools: string[] | undefined,
    enabled: boolean,
    opts?: { underRuntimeLock?: boolean; skipWorkerRestart?: boolean },
  ): Promise<{ restartedWorkers: number }> {
    if (!this.opts.externalToolPolicy) throw new Error('External tool policy is unavailable.');
    if (opts?.underRuntimeLock) {
      this.lifecycle.assertAllLocked();
      return this.applyExternalToolModeLocked(mode, tools, enabled, opts);
    }
    return this.withRuntimeRestart(() => this.applyExternalToolModeLocked(mode, tools, enabled));
  }

  private canExecuteTools(caller?: TurnMeta, tool?: string): boolean {
    if (caller?.source === 'system' && caller.scenario === PEER_CREATION_FAILURE_SCENARIO
      && (!caller.executionSource || caller.executionSource === 'system')) caller = undefined;
    return !this.opts.externalToolPolicy || this.opts.externalToolPolicy.allows(caller, this.opts.ownerAadId, tool);
  }
  private get output(): MessageOutput {
    const output = this.opts.output ?? this.opts.relay;
    if (!output) throw new Error('Message output is not configured');
    const route = <T extends { conversationId: string }>(request: T) => {
      const conv = this.opts.conversations.get(request.conversationId);
      if (!conv?.chatParentId) return request;
      if (!conv.teamsChatId || !conv.chatRootMessageId) throw new Error('The chat thread has no confirmed Teams root.');
      return { ...request, conversationId: conv.chatParentId,
        chatThread: { chatId: conv.teamsChatId, rootMessageId: conv.chatRootMessageId } };
    };
    return {
      sendActivity: request => output.sendActivity(route(request)),
      updateActivity: request => output.updateActivity(route(request)),
      deleteActivity: request => output.deleteActivity(route(request)),
      sendTyping: request => output.sendTyping(route(request)),
    };
  }

  private get peerRelay(): PeerTransport {
    const peer = this.opts.peerTransport ?? this.opts.relay;
    if (!peer) throw new Error('Peer transport is unavailable in local mode');
    return peer;
  }

  private consoleSettings?: ConsoleSettings;
  private consoleSettingsCommands?: ConsoleSettingsCommands;
  setConsoleSettings(settings: ConsoleSettings) {
    this.consoleSettings = settings;
    this.consoleSettingsCommands = new ConsoleSettingsCommands(settings);
  }
  private readonly peerTurns = new Map<string, PeerMessageEvent>();
  private readonly peerTaskTurns = new Map<string, PeerTaskEvent>();
  private readonly peerTaskTurnKeyByTaskId = new Map<string, string>();
  private readonly peerV2: TwinPeerV2;
  private readonly latestSourceSuggestions = new Map<string, string[]>();
  private readonly pendingWorkerRetirements = new Set<Promise<void>>();
  private readonly mentionTargetStatus = new Map<string, {
    people: 'available' | 'unavailable' | 'cached';
    bots: 'available' | 'unavailable' | 'cached';
    error?: string;
  }>();
  private readonly peerMentionTargets = new Map<string, Array<{
    botId: string;
    displayName: string;
    capabilityCard?: {
      capabilities: string[];
      interests: string[];
      availability: 'available' | 'limited' | 'unavailable';
      version: number;
      updatedAt: string;
      publishedAt: string;
    };
  }>>();
  private readonly activePeerTaskIds = new Set<string>();
  private readonly cancelingPeerTaskIds = new Set<string>();
  private readonly peerTaskCancelWaiters = new Map<
    string,
    (result: { stopped: boolean; reason?: string }) => void
  >();
  private readonly pendingPeerTaskUpdates = new Map<
    string,
    { state: 'completed' | 'failed'; text?: string }
  >();
  private workers = new Map<string, WorkerEntry>();
  private closed = false;
  private readonly reconcilingDiagnostics = new Map<string, Promise<void>>();
  private readonly replyResultCaptures = new WeakMap<ConversationWorker, ReplyResultCapture>();
  private readonly replyResultScope = new AsyncLocalStorage<ReplyResultScope | undefined>();
  private readonly lifecycle = new SessionLifecycleCoordinator((succeeded) => {
    this.lastUpdateActivityAt = Date.now();
    if (succeeded && !this.closed) {
      void this.reconcileInterruptedDiagnostics().catch(error => {
        olog.warn('interrupted diagnosis reconciliation after maintenance failed', {
          error: error instanceof Error ? error.stack : String(error),
        });
      });
    }
  });
  private readonly threadRouteStores: ThreadRouteStores;
  private readonly log: (line: string) => void;

  /** Occurrence whose FIRST send is in flight. The durable row is the truth;
   *  this only serializes concurrent sends of one occurrence in-process. */
  private occurrenceFirstSends = new Map<string, { eventId: string; done: Promise<void> }>();

  /** Active Teams typing-indicator pulsers, keyed by conversationId. Teams
   *  typing activities expire after a few seconds, so while a Teams turn is
   *  in flight we re-send one every few seconds and clear it on turn end. */
  private typingPulsers = new Map<string, { timer: ReturnType<typeof setInterval>; startedAt: number }>();

  /** Monologue-filter last-block buffer, keyed by conversationId. Holds the
   *  most recent BARE-PROSE assistant block (no JSON envelope) whose position
   *  in the turn is not yet decided: it is the turn's FINAL message → deliver
   *  it as the answer; a later block arrives → it was interstitial monologue →
   *  filter it. Resolved at turn end (deliver) / when the next block arrives
   *  (filter) / on abort (discard). Only populated while the filter is enabled;
   *  envelope blocks are never buffered (they stream immediately). */
  private mono = new MonologueBuffer<{ meta: TurnMeta | undefined; resultScope: ReplyResultScope | undefined }>();

  /** `auto-delete` mode only: interim bare-prose monologue messages posted LIVE
   *  this turn (keyed by conversationId), pending a sweep. Each is best-effort
   *  DELETED from Teams once the turn's real reply is delivered (or at turn end
   *  if no reply landed). `on`/`off` never populate or read this map — the
   *  sweep is fully isolated from the untouched reply-send path. */
  private autoDeleteInterims = new Map<string, AutoDeleteInterim[]>();

  /** `auto-delete` mode only: the interim entry that is CURRENTLY the turn's
   *  last prose block (keyed by conversationId) — i.e. the promotion candidate.
   *  Set when a prose block is held (posted immediately on arrival); revoked
   *  when a later block flushes it (it's now interstitial, not the reply). At
   *  turn end the survivor (if any) is PROMOTED to the real reply rather than
   *  swept. `on`/`off` never touch this map. */
  private autoDeleteReplyCandidate = new Map<string, AutoDeleteInterim>();

  /** `auto-delete` mode only: conversationIds that posted a real, user-VISIBLE
   *  Teams reply THIS turn (a `send` op that got a messageId, or the promoted
   *  final prose block). Reset at turn start. The interim sweep is gated on this
   *  — the trail is DELETED from Teams only when a visible reply actually
   *  replaces it. A `silent` op, a suppressed synthetic silent, an edit-only
   *  turn, or any turn that posts nothing visible must NEVER sweep: the interims
   *  ARE the visible record, so they persist (tracking is cleared without
   *  deleting). `on`/`off` never populate or read this set. */
  private autoDeleteVisibleReply = new Set<string>();
  private _copilotSubagentTrackerMode?: CopilotSubagentTrackerMode;
  getCopilotSubagentTrackerMode(): CopilotSubagentTrackerMode {
    return resolveCopilotSubagentTrackerMode(
      this._copilotSubagentTrackerMode ?? this.opts.copilotSubagentTrackerMode,
    );
  }
  setCopilotSubagentTrackerMode(mode: CopilotSubagentTrackerMode): void {
    this._copilotSubagentTrackerMode = resolveCopilotSubagentTrackerMode(mode);
    olog.info('copilot subagent tracker mode set', { mode: this._copilotSubagentTrackerMode });
  }

  getMainAgentTrackerEnabled(conversationId?: string): boolean {
    if (conversationId) {
      const override = this.opts.conversations.getEffective(conversationId)?.mainAgentTrackerEnabled;
      if (typeof override === 'boolean') return override;
    }
    return this.opts.mainAgentTrackerEnabled ?? this.opts.mainAgentTrackerDefault ?? false;
  }
  setMainAgentTrackerEnabled(enabled: boolean | undefined): void {
    this.opts.mainAgentTrackerEnabled = enabled;
    olog.info('main agent tracker setting changed', { enabled: this.getMainAgentTrackerEnabled() });
  }
  setMainAgentTrackerDefault(preview: boolean): void {
    this.opts.mainAgentTrackerDefault = preview;
  }

  isOwnerPersonalChat(conversationId: string): boolean {
    return this.opts.conversations.isOwnerPersonalChat?.(conversationId, {
      tenantId: this.opts.tenantId,
      botAppId: this.opts.botAppId,
      ownerAadId: this.opts.ownerAadId,
    }) === true;
  }

  /** Resolve the verified, enabled Owner 1:1 root conversation for private alerts. */
  resolveVerifiedOwnerPersonal(): ConversationRow | undefined {
    const ownerAadId = this.opts.ownerAadId?.trim();
    const botAppId = this.opts.botAppId?.trim();
    const tenantId = this.opts.tenantId?.trim();
    if (!ownerAadId || !botAppId || !tenantId) return undefined;
    const identity = { tenantId, botAppId, userId: ownerAadId };
    let candidate: ConversationRow | undefined;
    try {
      candidate = this.opts.conversations.latestPersonalSession(identity);
    } catch {
      return undefined;
    }
    if (!candidate) return undefined;
    const effective = this.opts.conversations.getEffective(candidate.id);
    if (!effective || effective.kind !== 'personal' || effective.enabled === 0) return undefined;
    const deliveryId = effective.chatParentId ?? effective.id;
    if (isPersonalChatScopeId(deliveryId)) return undefined;
    const delivery = deliveryId === effective.id ? effective : this.opts.conversations.getEffective(deliveryId);
    if (!delivery || delivery.kind !== 'personal' || delivery.enabled === 0) return undefined;
    if (!this.opts.conversations.hasPersonalIdentity(identity, delivery.id)) return undefined;
    if (!delivery.serviceUrl?.trim()) return undefined;
    return delivery;
  }

  getProgressVisibility(setting: ProgressTrackerSetting, conversationId?: string): ProgressVisibility {
    if (setting === 'main-agent-tracker' && conversationId) {
      if (this.isOwnerPersonalChat(conversationId)) return 'owner';
      const override = this.opts.conversations.getEffective(conversationId)?.mainAgentTrackerVisibility;
      if (override) return resolveProgressVisibility(override);
    }
    return resolveProgressVisibility(this.opts.progressVisibility?.[setting]);
  }
  setProgressVisibility(setting: ProgressTrackerSetting, visibility: ProgressVisibility): void {
    this.opts.progressVisibility = { ...this.opts.progressVisibility, [setting]: resolveProgressVisibility(visibility) };
    olog.info('progress visibility changed', { setting, visibility });
  }

  private _globalMessageProcessingMode?: GlobalMessageProcessingMode;
  getGlobalMessageProcessingMode(): GlobalMessageProcessingMode {
    return resolveGlobalMessageProcessingMode(
      this._globalMessageProcessingMode ?? this.opts.globalMessageProcessingMode,
    );
  }
  setGlobalMessageProcessingMode(mode: GlobalMessageProcessingMode): void {
    this._globalMessageProcessingMode = resolveGlobalMessageProcessingMode(mode);
    olog.info('global message processing mode set', { mode: this._globalMessageProcessingMode });
  }
  private effectiveMessageProcessingMode(
    conversationMode: ConversationRow['messageProcessingMode'],
  ): ConversationRow['messageProcessingMode'] {
    return resolveEffectiveMessageProcessingMode(
      this.getGlobalMessageProcessingMode(),
      conversationMode,
    );
  }
  private effectiveSteeringProfile(
    conversationProfile: ConversationRow['steeringProfile'],
  ): ConversationRow['steeringProfile'] {
    return resolveEffectiveSteeringProfile(
      this.getGlobalMessageProcessingMode(),
      conversationProfile,
    );
  }

  /** Global message-editing toggle (db-less; seeded from local-overrides at
   *  boot, live-updated by the message-editing endpoint). When true the
   *  response-format edit instructions are injected; false (default) → the
   *  agent only sends new messages. Applies on the next worker rebuild. */
  private _messageEditingEnabled?: boolean;
  private _personalThreadsEnabled?: boolean;
  private _suggestedActionsMode?: SuggestedActionsMode;
  getSuggestedActionsMode(): SuggestedActionsMode {
    return this._suggestedActionsMode ?? this.opts.suggestedActionsMode ?? resolveSuggestedActionsMode();
  }
  setBotDisplayName(displayName: string): void {
    const trimmed = displayName.trim();
    if (!trimmed) return;
    if (this.opts.mentionCompose) {
      this.opts.mentionCompose = { ...this.opts.mentionCompose, displayName: trimmed };
    } else if (this.opts.botAppId) {
      this.opts.mentionCompose = { botAppId: this.opts.botAppId, displayName: trimmed };
    }
    olog.info('bot display name updated', { botAppId: this.opts.botAppId, displayName: trimmed });
  }
  setSuggestedActionsMode(mode: SuggestedActionsMode): void {
    this._suggestedActionsMode = mode;
    olog.info('suggested actions mode set', { mode });
  }
  getMessageEditingEnabled(): boolean {
    return resolveMessageEditingEnabled(this._messageEditingEnabled ?? this.opts.messageEditingEnabled);
  }
  setMessageEditingEnabled(enabled: boolean): void {
    this._messageEditingEnabled = resolveMessageEditingEnabled(enabled);
    olog.info('message editing set', { enabled: this._messageEditingEnabled });
  }
  getPersonalThreadsEnabled(): boolean {
    return resolvePersonalThreadsEnabled(this._personalThreadsEnabled ?? this.opts.personalThreadsEnabled);
  }
  setPersonalThreadsEnabled(enabled: boolean): void {
    this._personalThreadsEnabled = resolvePersonalThreadsEnabled(enabled);
    olog.info('owner personal message threads set', { enabled: this._personalThreadsEnabled });
  }

  private _twinPeerNetworkEnabled?: boolean;
  getLocalHistoryEnabled(): boolean {
    return this.opts.localHistoryEnabled ?? this.opts.localHistoryDefault ?? false;
  }
  setLocalHistoryEnabled(enabled: boolean | undefined): void { this.opts.localHistoryEnabled = enabled; }
  setLocalHistoryDefault(preview: boolean): void { this.opts.localHistoryDefault = preview; }
  private _twinPeerNetworkEligible = false;
  getTwinPeerNetworkEligible(): boolean {
    return this._twinPeerNetworkEligible;
  }
  setTwinPeerNetworkEligible(eligible: boolean): void {
    this._twinPeerNetworkEligible = eligible;
  }
  getTwinPeerNetworkEnabled(): boolean {
    return resolveTwinPeerNetworkEnabled(
      this._twinPeerNetworkEnabled ?? this.opts.twinPeerNetworkEnabled,
    );
  }
  getTwinPeerV2Enabled(conversationId?: string): boolean {
    return conversationId === undefined ? this.peerV2.configuredEnabled : this.peerV2.enabledFor(conversationId);
  }
  async createOwnerlessSession(conversationId: string, name: string, prompt: string): Promise<{ sessionId: string }> {
    if (!this.peerV2.enabledFor(conversationId)) throw new Error('Native creation probe requires Twin Peer 2.0');
    const worker = this.workers.get(conversationId)?.worker;
    if (!worker) throw new Error('Native creation probe requires an existing conversation worker');
    return worker.createOwnerlessSession({ name, prompt });
  }
  getPeerNetworkPromptPart(conversationId?: string, previewKind?: ConversationRow['kind']) {
    if (!this.getTwinPeerNetworkEnabled()) return undefined;
    return this.peerV2.promptPart(conversationId ? this.opts.conversations.getEffective(conversationId) : undefined, previewKind);
  }
  async setTwinPeerNetworkEnabled(enabled: boolean): Promise<{ restartedWorkers: number }> {
    const next = resolveTwinPeerNetworkEnabled(enabled);
    if (next === this.getTwinPeerNetworkEnabled()) return { restartedWorkers: 0 };
    this._twinPeerNetworkEnabled = next;
    const active = [...this.workers.entries()];
    await Promise.all(active.map(async ([conversationId, entry]) => {
      await this.lifecycle.wait(conversationId);
      await this.lifecycle.runExclusive(
        conversationId,
        () => this.busyError('Conversation session maintenance blocked the Twin Peer update.'),
        async () => {
          if (this.workers.get(conversationId) !== entry) return;
          await this.drainAndDetachWorker(conversationId, entry);
        },
      );
    }));
    olog.info('Twin Peer Network set', { enabled: next, restartedWorkers: active.length });
    return { restartedWorkers: active.length };
  }

  /** Global tri-state monologue mode (db-less; seeded from local-overrides at
   *  boot, live-updated by the monologue-filter endpoint). DEFAULT `on`:
   *  interim bare-prose monologue is filtered, only the final block delivered.
   *  `off` posts every prose block as-is; `auto-delete` posts interim monologue
   *  live then sweeps it once the real reply lands. The mode is latched when a
   *  turn starts; changing it does not alter the in-flight turn (no restart). */
  private _monologueFilterMode?: MonologueFilterMode;
  getMonologueFilterMode(): MonologueFilterMode {
    return this._monologueFilterMode ?? this.opts.monologueFilterMode ?? DEFAULT_MONOLOGUE_FILTER_MODE;
  }
  setMonologueFilterMode(mode: MonologueFilterMode): void {
    this._monologueFilterMode = mode;
    olog.info('monologue filter mode set', { mode });
  }

  /** Global reaction-ack config (db-less; seeded from local-overrides at boot,
   *  live-updated by the reaction-ack endpoint). DEFAULTS mode `always`, emoji
   *  `random`. Applies to the very next inbound message (no restart needed) —
   *  mirrors the monologue-filter live setter. */
  private _reactionAckMode?: ReactionAckMode;
  private _reactionAckEmoji?: string;
  getReactionAckConfig(): { mode: ReactionAckMode; emoji: string } {
    return {
      mode: this._reactionAckMode ?? this.opts.reactionAckMode ?? DEFAULT_REACTION_ACK_MODE,
      emoji: this._reactionAckEmoji ?? this.opts.reactionAckEmoji ?? DEFAULT_REACTION_ACK_EMOJI,
    };
  }
  setReactionAckConfig(patch: { mode?: ReactionAckMode | string; emoji?: string }): void {
    if (patch.mode !== undefined) this._reactionAckMode = resolveReactionAckMode(patch.mode);
    if (patch.emoji !== undefined) this._reactionAckEmoji = resolveReactionAckEmoji(patch.emoji);
    olog.info('reaction-ack config set', this.getReactionAckConfig());
  }

  private _workingHours?: ResolvedWorkingHoursConfig;
  private readonly workingHoursNoticePrepended = new Set<string>();
  private readonly peerTaskArrivalNotices = new Map<string, string>();
  private nowWorkingHoursMs(): number {
    return this.opts.workingHoursNow?.() ?? Date.now();
  }
  getWorkingHoursConfig(): ResolvedWorkingHoursConfig {
    return this._workingHours ?? this.opts.workingHours ?? { config: DEFAULT_WORKING_HOURS };
  }
  setWorkingHoursConfig(next: WorkingHoursConfig | ResolvedWorkingHoursConfig): void {
    this._workingHours = 'config' in next ? next : resolveWorkingHoursConfig(next);
    olog.info('working-hours config updated', {
      enabled: this._workingHours.config.enabled,
      timeZone: this._workingHours.config.timeZone,
      invalidError: this._workingHours.invalidError ?? null,
    });
  }
  shouldSuppressInboundReaction(subject: {
    conversationId?: string;
    tenantId?: string;
    actorAadId?: string;
    source?: 'teams' | 'bot';
    actorBotId?: string;
    actorBotOwnerOid?: string;
  }): boolean {
    const provenanceSource = subject.source ?? 'teams';
    if (subject.conversationId && this.isGuardrailSetupBlockingInbound(subject.conversationId, {
      provenanceSource,
      actorAadId: subject.actorAadId,
      actorBotId: subject.actorBotId,
      tenantId: subject.tenantId,
    })) {
      return true;
    }
    const resolved = this.getWorkingHoursConfig();
    if (!resolved.config.enabled) return false;
    return shouldHoldForWorkingHours(resolved, {
      source: provenanceSource,
      ownerAadId: this.opts.ownerAadId,
      botTenantId: this.opts.tenantId,
      tenantId: subject.tenantId,
      actorAadId: subject.actorAadId,
      actorBotId: subject.actorBotId,
      actorBotOwnerOid: subject.actorBotOwnerOid,
    }, this.nowWorkingHoursMs());
  }

  private readonly guardrailSetupLocks = new Map<string, Promise<unknown>>();

  getGuardrailSetupPromptEnabled(): boolean {
    return this.opts.guardrailSetupPromptEnabled === true;
  }

  private nowGuardrailSetupMs(): number {
    return this.opts.guardrailSetupNow?.() ?? Date.now();
  }

  private async withGuardrailScopeLock<T>(scopeId: string, fn: () => Promise<T>): Promise<T> {
    const previous = this.guardrailSetupLocks.get(scopeId) ?? Promise.resolve();
    const next = previous.catch(() => undefined).then(fn);
    const tracked = next.finally(() => {
      if (this.guardrailSetupLocks.get(scopeId) === tracked) {
        this.guardrailSetupLocks.delete(scopeId);
      }
    });
    this.guardrailSetupLocks.set(scopeId, tracked);
    return next;
  }

  listUnconfiguredGuardrails(conv: ConversationRow): GuardrailKey[] {
    const unconfigured: GuardrailKey[] = [];
    if (this.opts.messageChecks && !this.opts.messageChecks.enabled(conv.id, conv.outboundRaiEnabled)) {
      unconfigured.push('aiReplyCheck');
    }
    if (this.opts.externalToolPolicy && !this.opts.externalToolPolicy.enabled()) {
      unconfigured.push('toolPolicy');
    }
    if (this.opts.users && !this.getRiskProtectionConfig().enabled) {
      unconfigured.push('riskProtection');
    }
    if (!this.getWorkingHoursConfig().config.enabled) {
      unconfigured.push('workingHours');
    }
    if (this.opts.users && this.opts.ownerAadId) {
      try {
        if (this.opts.users.creditLimits.getExternal(this.opts.ownerAadId).limitNano === null) {
          unconfigured.push('externalCreditLimit');
        }
      } catch {
        // Credit-limit table unavailable in narrow test harnesses; omit rather than false-positive.
      }
    }
    return unconfigured;
  }

  private isHumanOwnerActor(
    actor: { provenanceSource: string; actorAadId?: string; actorBotId?: string; tenantId?: string },
    convTenantId?: string | null,
  ): boolean {
    if (actor.provenanceSource !== 'teams' || actor.actorBotId) return false;
    const ownerAadId = this.opts.ownerAadId?.trim();
    const actorAadId = actor.actorAadId?.trim();
    if (!ownerAadId || !actorAadId || actorAadId.toLowerCase() !== ownerAadId.toLowerCase()) return false;
    const expectedTenant = this.opts.tenantId?.trim().toLowerCase();
    const actualTenant = (actor.tenantId ?? convTenantId)?.trim().toLowerCase();
    if (expectedTenant && actualTenant && actualTenant !== expectedTenant) return false;
    return true;
  }

  private isGuardrailSetupBlockingInbound(
    conversationId: string,
    actor: { provenanceSource: string; actorAadId?: string; actorBotId?: string; tenantId?: string },
  ): boolean {
    if (!this.getGuardrailSetupPromptEnabled()) return false;
    const conv = this.opts.conversations?.getEffective?.(conversationId)
      ?? this.opts.conversations?.get?.(conversationId)
      ?? (this.opts.conversations?.configScopeId
        ? this.opts.conversations.getEffective?.(this.opts.conversations.configScopeId(conversationId))
        : null);
    if (!conv || (conv.kind !== 'groupChat' && conv.kind !== 'channel')) return false;
    if (conv.enabled === 0 || conv.guardrailReviewState !== 'pending') return false;
    if (this.isHumanOwnerActor(actor, conv.tenantId)) return false;
    return this.listUnconfiguredGuardrails(conv).length > 0;
  }

  private resolveOwnerDisplayName(conversationId: string): string | undefined {
    const ownerAadId = this.opts.ownerAadId?.trim().toLowerCase();
    if (ownerAadId) {
      const fromMembers = this.opts.members?.getByAadOid(conversationId, ownerAadId)?.displayName?.trim();
      if (fromMembers) return fromMembers;
      const fromUsers = this.opts.users?.get(ownerAadId)?.displayName?.trim();
      if (fromUsers) return fromUsers;
    }
    const upnPrefix = this.opts.ownerUpn?.split('@')[0]?.trim();
    return upnPrefix || undefined;
  }

  private resolveGuardrailConsoleBaseUrl(): string | undefined {
    const portal = this.opts.ownerPortalUrl?.trim();
    if (portal) return portal;
    return undefined;
  }

  private buildGuardrailCardContext(conv: ConversationRow) {
    const isChannel = conv.kind === 'channel';
    const scopeId = this.opts.conversations.configScopeId(conv.id);
    const sandboxActive = resolveSandboxPolicy(this.opts.sandboxOverride, { conversationId: conv.id, scopeId })?.config.enabled === true;
    const workiqEnabled = (conv.enabledBuiltinMcp ?? []).includes('workiq');
    const channelWorkspaceAvailable = false;
    const channelMemoryAvailable = false;
    let userAccessMode: 'open' | 'allowlist' | undefined;
    try {
      userAccessMode = this.opts.users?.getAccessMode();
    } catch {
      userAccessMode = undefined;
    }

    const activeGuardrails: string[] = [];
    if (sandboxActive) {
      activeGuardrails.push('OS Sandbox (WorkIQ, Connectors, Config Discovery & Browser/Computer Use locked off)');
    }
    if (this.opts.messageChecks && this.opts.messageChecks.status().mode === 'on') {
      activeGuardrails.push('AI Reply Check (bot-wide)');
    }
    if (this.opts.externalToolPolicy?.enabled()) {
      const cfg = this.opts.externalToolPolicy.config();
      const label = cfg.mode === 'none' ? 'Chat only'
        : cfg.mode === 'all' ? 'All tools'
          : cfg.tools.length === EXTERNAL_TOOL_QUERY_PRESET.length
              && EXTERNAL_TOOL_QUERY_PRESET.every(t => cfg.tools.includes(t))
            ? 'Query'
            : cfg.tools.length === EXTERNAL_TOOL_LIMITED_PRESET.length
                && EXTERNAL_TOOL_LIMITED_PRESET.every(t => cfg.tools.includes(t))
              ? 'Limited'
              : `Custom (${cfg.tools.length})`;
      activeGuardrails.push(`Tool Policy (${label})`);
    }
    if (this.opts.users && this.getRiskProtectionConfig().enabled) {
      activeGuardrails.push(`Risk Protection (threshold ${this.getRiskProtectionConfig().threshold})`);
    }
    if (this.getWorkingHoursConfig().config.enabled) {
      const wh = this.getWorkingHoursConfig().config;
      activeGuardrails.push(`Working Hours (${wh.start}–${wh.end} ${wh.timeZone})`);
    }
    if (this.opts.users && this.opts.ownerAadId) {
      try {
        const ext = this.opts.users.creditLimits.getExternal(this.opts.ownerAadId);
        if (ext.limitCredits !== null) {
          activeGuardrails.push(`Credit Cap (${ext.limitCredits.toLocaleString('en-US')} / mo)`);
        }
      } catch { /* ignore in narrow test harnesses */ }
    }
    if (userAccessMode === 'allowlist') {
      activeGuardrails.push('Access Mode (Allow list)');
    }

    return {
      activeGuardrails,
      workiqEnabled: sandboxActive ? undefined : workiqEnabled,
      channelWorkspace: isChannel ? { available: channelWorkspaceAvailable, enabled: conv.channelWorkspaceEnabled } : undefined,
      channelMemory: isChannel ? { available: channelMemoryAvailable, enabled: conv.channelMemoryEnabled } : undefined,
      userAccessMode,
      defaultAgentMode: this.getDefaultMainAgentMode(),
      currentAgentMode: conv.agentMode,
      botDisplayName: this.opts.mentionCompose?.displayName?.trim() || undefined,
      consoleBaseUrl: this.resolveGuardrailConsoleBaseUrl(),
    };
  }

  private resolveGuardrailConversationLabel(conv: ConversationRow): string | undefined {
    const scopeId = this.opts.conversations.configScopeId(conv.id);
    const scope = scopeId !== conv.id ? (this.opts.conversations.getEffective(scopeId) ?? conv) : conv;
    const teamName = scope.channelMetadata?.teamName?.trim();
    const channelName = scope.channelMetadata?.channelName?.trim()
      ?? (scope.channelMetadata?.channelNameStatus === 'default' ? 'General' : undefined);
    if (teamName && channelName) return `${teamName} / ${channelName}`;
    if (channelName) return channelName;
    if (teamName) return teamName;
    const display = scope.displayName?.trim();
    if (display && display !== 'Channel' && display !== 'Group chat') return display;
    return undefined;
  }

  async notifyGuardrailSetupOnBotAdded(conversationId: string): Promise<{
    status: 'sent' | 'skipped' | 'deferred' | 'failed';
    reason?: string;
    messageId?: string;
  }> {
    if (!this.getGuardrailSetupPromptEnabled()) return { status: 'skipped', reason: 'disabled' };
    const initialConv = this.opts.conversations.getEffective(conversationId);
    if (!initialConv || (initialConv.kind !== 'groupChat' && initialConv.kind !== 'channel')) {
      return { status: 'skipped', reason: 'not-shared-space' };
    }
    if (initialConv.enabled === 0) return { status: 'skipped', reason: 'conversation-disabled' };
    if (initialConv.guardrailReviewState !== 'pending') return { status: 'skipped', reason: 'already-reviewed' };
    if (initialConv.kind === 'channel' && this.opts.hydrateChannelMetadata) {
      try {
        const res = await this.opts.hydrateChannelMetadata(conversationId, 'teams') as
          | { ok?: boolean; error?: { code?: string } }
          | undefined;
        if (res?.ok === false && res.error?.code === 'RATE_LIMITED') {
          await new Promise(resolve => setTimeout(resolve, 1_500));
          await this.opts.hydrateChannelMetadata(conversationId, 'manual');
        }
      } catch { /* best-effort name hydration */ }
    }

    const scopeId = this.opts.conversations.configScopeId(initialConv.id);
    return this.withGuardrailScopeLock(scopeId, async () => {
      const latestConv = this.opts.conversations.getEffective(scopeId) ?? this.opts.conversations.getEffective(conversationId);
      if (!latestConv || !this.getGuardrailSetupPromptEnabled() || latestConv.enabled === 0
        || latestConv.guardrailReviewState !== 'pending') {
        return { status: 'skipped', reason: 'state-changed' };
      }
      const unconfigured = this.listUnconfiguredGuardrails(latestConv);
      if (unconfigured.length === 0) {
        this.opts.conversations.setGuardrailReviewState(scopeId, 'not_required');
        return { status: 'skipped', reason: 'all-configured' };
      }

      const cardState = parseGuardrailReviewCardState(latestConv.guardrailReviewCardJson);
      if (cardState.cards.some(entry => entry.inPersonalChat === true)) {
        return { status: 'skipped', reason: 'already-sent' };
      }

      const tenantId = latestConv.tenantId ?? this.opts.tenantId;
      const ownerAadId = this.opts.ownerAadId?.trim();
      const botAppId = this.opts.botAppId?.trim();
      if (!tenantId || !ownerAadId || !botAppId) {
        return { status: 'deferred', reason: 'identity-unavailable' };
      }

      let ownerPersonal: ConversationRow | undefined;
      try {
        const candidate = this.opts.conversations.latestPersonalSession({ tenantId, botAppId, userId: ownerAadId });
        const effectivePersonal = candidate ? this.opts.conversations.getEffective(candidate.id) : null;
        if (effectivePersonal && effectivePersonal.kind === 'personal' && effectivePersonal.enabled !== 0) {
          ownerPersonal = effectivePersonal;
        }
      } catch {
        ownerPersonal = undefined;
      }
      if (!ownerPersonal) {
        olog.info('[guardrail-setup] owner 1:1 unavailable on bot-added; deferring to first @bot fallback', {
          scopeId, conversationId,
        });
        return { status: 'deferred', reason: 'owner-personal-unavailable' };
      }

      const relay = this.opts.relay;
      const ownerPersonalDeliveryId = ownerPersonal.chatParentId ?? ownerPersonal.id;
      if (typeof relay?.waitForRelayCapabilities === 'function') {
        await relay.waitForRelayCapabilities([OWNER_TARGETED_CARDS_RELAY_CAP], ownerPersonalDeliveryId);
      }
      const hasTargetedCap = !!relay?.sendOwnerTargetedCard
        && (typeof relay.hasRelayCapability !== 'function'
          || relay.hasRelayCapability(OWNER_TARGETED_CARDS_RELAY_CAP));
      if (!hasTargetedCap) {
        olog.warn('[guardrail-setup] targeted cards unavailable on bot-added; deferring to first @bot fallback', {
          scopeId, conversationId,
        });
        return { status: 'deferred', reason: 'relay-unavailable' };
      }

      const conversationKind: 'groupChat' | 'channel' = latestConv.kind === 'channel' ? 'channel' : 'groupChat';
      const conversationLabel = this.resolveGuardrailConversationLabel(latestConv);
      const card = buildGuardrailSetupCard({
        scopeId,
        deliveryConversationId: ownerPersonalDeliveryId,
        botAppId,
        conversationKind,
        conversationLabel,
        deliveredInPersonalChat: true,
        unconfigured,
        ...this.buildGuardrailCardContext(latestConv),
        hostTimeZone: resolveHostTimeZone(),
        lang: 'en',
      });

      try {
        const res = await relay.sendOwnerTargetedCard({
          conversationId: ownerPersonalDeliveryId,
          card,
          notifyOwner: true,
          requiredCapabilities: [OWNER_TARGETED_CARDS_RELAY_CAP],
        });
        if (res.messageId && !res.error) {
          cardState.cards.push({
            deliveryConversationId: ownerPersonalDeliveryId,
            cardMessageId: res.messageId,
            inPersonalChat: true,
            shownGuardrails: unconfigured,
            initialAgentModeChoice: latestConv.agentMode ?? 'inherit',
            lang: 'en',
          });
          this.opts.conversations.updateGuardrailReviewCard(scopeId, serializeGuardrailReviewCardState(cardState));
          olog.info('[guardrail-setup] owner 1:1 setup card delivered on bot-added', {
            scopeId, conversationId, personalConversationId: ownerPersonalDeliveryId,
            messageId: res.messageId, unconfiguredCount: unconfigured.length,
          });
          return { status: 'sent', messageId: res.messageId };
        }
        olog.warn('[guardrail-setup] owner 1:1 setup card delivery unconfirmed on bot-added; deferring to first @bot fallback', {
          scopeId, conversationId, errorCode: res.error?.code ?? 'DELIVERY_UNCERTAIN',
        });
        return { status: 'failed', reason: res.error?.code ?? 'DELIVERY_UNCERTAIN' };
      } catch (err) {
        olog.warn('[guardrail-setup] owner 1:1 setup card delivery threw on bot-added; deferring to first @bot fallback', {
          scopeId, conversationId, err: err instanceof Error ? err.message : String(err),
        });
        return { status: 'failed', reason: 'SEND_THREW' };
      }
    });
  }

  private async evaluateGuardrailSetupGate(
    event: InboundEvent,
    conv: ConversationRow,
    isObserveOnly: boolean,
  ): Promise<{ blocked: boolean }> {
    if (!this.getGuardrailSetupPromptEnabled()) return { blocked: false };
    if (isObserveOnly) return { blocked: false };
    if (event.provenanceSource !== 'teams' && event.provenanceSource !== 'bot') return { blocked: false };
    if (conv.kind !== 'groupChat' && conv.kind !== 'channel') return { blocked: false };
    if (conv.guardrailReviewState !== 'pending') return { blocked: false };
    if (isPendingChannelThread(conv.id) || isChannelScopeId(conv.id, conv.kind) || isPersonalChatScopeId(conv.id)) {
      return { blocked: false };
    }

    const scopeId = this.opts.conversations.configScopeId(conv.id);
    return this.withGuardrailScopeLock(scopeId, async () => {
      const latestConv = this.opts.conversations.getEffective(conv.id) ?? conv;
      if (!this.getGuardrailSetupPromptEnabled() || latestConv.guardrailReviewState !== 'pending') {
        return { blocked: false };
      }

      const unconfigured = this.listUnconfiguredGuardrails(latestConv);
      if (unconfigured.length === 0) {
        this.opts.conversations.setGuardrailReviewState(scopeId, 'not_required');
        return { blocked: false };
      }

      const isOwner = this.isHumanOwnerActor(event, latestConv.tenantId);
      const deliveryConversationId = latestConv.chatParentId ?? latestConv.id;
      const chatThread = latestConv.chatParentId && latestConv.teamsChatId && latestConv.chatRootMessageId
        ? { chatId: latestConv.teamsChatId, rootMessageId: latestConv.chatRootMessageId }
        : undefined;
      const cardState = parseGuardrailReviewCardState(latestConv.guardrailReviewCardJson);
      const nowMs = this.nowGuardrailSetupMs();
      const throttleMs = this.opts.guardrailSetupPingThrottleMs ?? DEFAULT_GUARDRAIL_PING_THROTTLE_MS;
      const canPingNow = cardState.lastPublicPingAt === undefined || (nowMs - cardState.lastPublicPingAt) >= throttleMs;
      const existingCard = cardState.cards.find(entry =>
        !entry.inPersonalChat
        && entry.deliveryConversationId === deliveryConversationId
        && (entry.chatThread?.rootMessageId ?? null) === (chatThread?.rootMessageId ?? null));

      const ownerReminder = (consoleFallback: boolean) => buildGuardrailOwnerReminderActivity({
        ownerOid: this.opts.ownerAadId,
        ownerDisplayName: this.resolveOwnerDisplayName(latestConv.id),
        lang: existingCard?.lang ?? 'en',
        consoleFallback,
      });
      const sendPublicOwnerReminder = async (consoleFallback: boolean): Promise<string | undefined> => {
        if (!this.opts.ownerAadId) return;
        try {
          const sent = await this.sendViaRelay(latestConv, ownerReminder(consoleFallback));
          if (sent.error) {
            olog.warn('[guardrail-setup] public owner reminder failed', {
              scopeId, conversationId: latestConv.id, errorCode: sent.error.code,
            });
          } else {
            cardState.lastPublicPingAt = nowMs;
            this.opts.conversations.updateGuardrailReviewCard(scopeId, serializeGuardrailReviewCardState(cardState));
            return sent.messageId;
          }
        } catch (err) {
          olog.warn('[guardrail-setup] public owner reminder threw', {
            scopeId, conversationId: latestConv.id,
            err: err instanceof Error ? err.message : String(err),
          });
        }
      };

      if (!existingCard) {
        const relay = this.opts.relay;
        if (typeof relay?.waitForRelayCapabilities === 'function') {
          await relay.waitForRelayCapabilities(
            [OWNER_TARGETED_CARDS_RELAY_CAP, GUARDRAIL_SETUP_RELAY_CAP],
            deliveryConversationId,
          );
        }
        const hasTargetedCap = !!relay?.sendOwnerTargetedCard
          && (typeof relay.hasRelayCapability !== 'function'
            || relay.hasRelayCapability(OWNER_TARGETED_CARDS_RELAY_CAP));
        const hasGuardrailReminderCap = !!relay?.sendOwnerTargetedCard
          && typeof relay.hasRelayCapability === 'function'
          && relay.hasRelayCapability(GUARDRAIL_SETUP_RELAY_CAP);

        if (hasTargetedCap && this.opts.botAppId) {
          const card = buildGuardrailSetupCard({
            scopeId,
            deliveryConversationId,
            botAppId: this.opts.botAppId,
            conversationKind: latestConv.kind === 'channel' ? 'channel' : 'groupChat',
            conversationLabel: this.resolveGuardrailConversationLabel(latestConv),
            unconfigured,
            ...this.buildGuardrailCardContext(latestConv),
            hostTimeZone: resolveHostTimeZone(),
            lang: 'en',
          });
          let reminderId: string | undefined;
          try {
            let res = await relay.sendOwnerTargetedCard({
              conversationId: deliveryConversationId,
              ...(chatThread ? { chatThread } : {}),
              card,
              notifyOwner: hasGuardrailReminderCap ? canPingNow : false,
              ...(hasGuardrailReminderCap ? { reminderKind: 'guardrail-setup' as const } : {}),
              requiredCapabilities: hasGuardrailReminderCap
                ? [OWNER_TARGETED_CARDS_RELAY_CAP, GUARDRAIL_SETUP_RELAY_CAP]
                : [OWNER_TARGETED_CARDS_RELAY_CAP],
            });
            // The first successful thread post gives Relay the exact reference needed for private delivery.
            const missingThread = res.error?.code === 'NO_THREAD_REF' && !chatThread
              && isChannelThread(deliveryConversationId, latestConv.kind);
            if (missingThread && !isOwner && canPingNow) {
              reminderId = await sendPublicOwnerReminder(true);
              if (reminderId) {
                res = await relay.sendOwnerTargetedCard({ conversationId: deliveryConversationId, card, notifyOwner: false });
              }
            }
            if (res.messageId && !res.error) {
              cardState.cards.push({
                deliveryConversationId,
                cardMessageId: res.messageId,
                ...(chatThread ? { chatThread } : {}),
                shownGuardrails: unconfigured,
                initialAgentModeChoice: latestConv.agentMode ?? 'inherit',
                lang: 'en',
              });
              if (hasGuardrailReminderCap && canPingNow) {
                cardState.lastPublicPingAt = nowMs;
              }
              this.opts.conversations.updateGuardrailReviewCard(scopeId, serializeGuardrailReviewCardState(cardState));
              olog.info('[guardrail-setup] owner private setup card delivered', {
                scopeId, conversationId: latestConv.id, messageId: res.messageId,
                unconfiguredCount: unconfigured.length, isOwner,
                relayReminderSent: !reminderId && hasGuardrailReminderCap && canPingNow,
              });
              if (reminderId) {
                const edited = await this.editViaRelay(latestConv, reminderId, ownerReminder(false), false);
                if (edited.error) {
                  olog.warn('[guardrail-setup] reminder update after private retry failed', {
                    scopeId, conversationId: latestConv.id, reminderId, errorCode: edited.error.code,
                  });
                }
              } else if (!hasGuardrailReminderCap && canPingNow) {
                await sendPublicOwnerReminder(false);
              }
            } else {
              // Fail safe: never fall back to sending the private setup card as a public message.
              olog.warn('[guardrail-setup] owner private card delivery unconfirmed; no public card fallback', {
                scopeId, conversationId: latestConv.id, reminderId, errorCode: res.error?.code ?? 'DELIVERY_UNCERTAIN',
              });
              if (!missingThread && !isOwner && canPingNow) {
                await sendPublicOwnerReminder(true);
              }
            }
          } catch (err) {
            olog.warn('[guardrail-setup] owner private card delivery threw; no public card fallback', {
              scopeId, conversationId: latestConv.id,
              err: err instanceof Error ? err.message : String(err),
            });
            if (!reminderId && !isOwner && canPingNow) {
              await sendPublicOwnerReminder(true);
            }
          }
        } else {
          olog.warn('[guardrail-setup] targeted cards unavailable on relay; failing safe without public card', {
            scopeId, conversationId: latestConv.id,
          });
          if (!isOwner && canPingNow) {
            await sendPublicOwnerReminder(true);
          }
        }
      } else if (!isOwner && canPingNow) {
        await sendPublicOwnerReminder(false);
      }

      if (isOwner) return { blocked: false };

      if (event.activityId && !this.opts.events.get(event.activityId)) {
        this.opts.events.append({
          id: event.activityId,
          conversationId: latestConv.id,
          source: event.eventSource,
          actorKind: event.actorBotId ? 'bot' : 'user',
          actorId: event.actorBotId ?? event.actorAadId,
          actorName: event.actorName,
          kind: 'botFiltered',
          deliveryStatus: 'canceled',
          fedToModel: 0,
          raw: {
            event,
            guardrailSetupPending: true,
            scopeId,
            peer: this.peerTurns.get(event.activityId),
          },
        });
      }
      olog.info('[guardrail-setup] non-owner/peer request blocked pending owner setup', {
        scopeId,
        conversationId: latestConv.id,
        source: event.provenanceSource,
        actorAadId: event.actorAadId,
        actorBotId: event.actorBotId,
        publicPingSent: canPingNow,
      });
      return { blocked: true };
    });
  }
  private workingHoursSubjectForTurn(
    conv: ConversationRow,
    meta?: { source?: string; actorAadId?: string; actorBotId?: string; actorBotOwnerOid?: string; tenantId?: string },
  ): WorkingHoursSubject | null {
    const source = meta?.source;
    if (source !== 'teams' && source !== 'bot') return null;
    return {
      source,
      ownerAadId: this.opts.ownerAadId,
      botTenantId: this.opts.tenantId,
      tenantId: meta?.tenantId ?? conv.tenantId ?? this.opts.tenantId,
      actorAadId: meta?.actorAadId,
      actorBotId: meta?.actorBotId,
      actorBotOwnerOid: meta?.actorBotOwnerOid,
    };
  }
  private shouldHoldOutboundForWorkingHours(
    conv: ConversationRow,
    deliveryConv: ConversationRow,
    meta?: { source?: string; actorAadId?: string; actorBotId?: string; actorBotOwnerOid?: string; tenantId?: string },
  ): boolean {
    const resolved = this.getWorkingHoursConfig();
    if (!resolved.config.enabled || !this.opts.workingHoursQueue) return false;
    if (this.isOwnerPrivateDelivery(deliveryConv)) return false;
    const subject = this.workingHoursSubjectForTurn(conv, meta);
    if (!subject) return false;
    return shouldHoldForWorkingHours(resolved, subject, this.nowWorkingHoursMs());
  }
  private activeTurnActorForConversation(conversationId: string): {
    source?: string;
    actorAadId?: string;
    actorBotId?: string;
    actorBotOwnerOid?: string;
  } | undefined {
    const actor = this.workers.get(conversationId)?.worker.currentActor();
    if (!actor) return undefined;
    return {
      source: actor.source,
      actorAadId: actor.aadId,
      actorBotId: actor.botId,
      actorBotOwnerOid: actor.botOwnerOid,
    };
  }
  /** Legacy boolean view of the mode for the test-chat registry getter and any
   *  on/off-only consumer: `off` → false, `on`/`auto-delete` → true. Test chats
   *  have no Teams surface to sweep, so `auto-delete` behaves like `on` there
   *  (interim monologue filtered, never stranded). Keeps on/off byte-identical
   *  for those consumers. */
  getMonologueFilterEnabled(): boolean {
    return this.getMonologueFilterMode() !== 'off';
  }
  /** The monologue mode LATCHED for the in-flight turn. Captured once at
   *  onTurnStart so every block of the turn AND the turn-end resolution in
   *  {@link finishMonologueTurn} see ONE consistent mode — even if the owner
   *  flips the live setting mid-turn (which would otherwise let a block post
   *  under `auto-delete` yet resolve under `on`/`off`, double-posting the final
   *  block). Falls back to the live mode when no turn latch is set (e.g. unit
   *  tests that drive handleAssistantMessage directly), so on/off stay
   *  byte-identical. */
  private turnMonologueMode = new Map<string, MonologueFilterMode>();
  private turnMode(convId: string): MonologueFilterMode {
    return this.turnMonologueMode.get(convId) ?? this.getMonologueFilterMode();
  }

  private _nativeCardTracker?: NativeSubAgentCardTracker;
  private readonly turnStallNotices: TurnStallNoticeTracker;
  private readonly ownerPersonalSetup: OwnerPersonalSetupCoordinator;
  private readonly deferredPersonalSetupReloadWorkers = new Map<string, { preserveMode: boolean }>();
  private readonly preservedPersonalSetupModeOverrides = new Map<string, PreservedSessionModeOverride>();
  private _nativePermissions?: NativePermissionManager;
  private _nativeElicitations?: NativeElicitationManager;
  private legacyDiagnosticSource?: (conversationId: string) => string | undefined;
  private _idleWorkerEviction?: IdleWorkerEvictionConfig;
  private idleWorkerEvictionTimer?: NodeJS.Timeout;
  private idleWorkerEvictionRunning = false;
  private idleWorkerEvictionPromise?: Promise<IdleWorkerEvictionSweepResult>;
  private idleWorkerLastSweepAt: number | null = null;
  private idleWorkerLastEvictedCount = 0;
  private idleWorkerTotalEvictedCount = 0;
  private idleWorkerDisconnectTimeoutCount = 0;
  private idleWorkerLastDisconnectTimeoutAt: number | null = null;
  private activePeerCollaborationOps?: Map<string, number>;

  getIdleWorkerEvictionConfig(): IdleWorkerEvictionConfig {
    if (!this._idleWorkerEviction) {
      this._idleWorkerEviction = resolveIdleWorkerEvictionConfig(this.opts?.idleWorkerEviction);
    }
    return { ...this._idleWorkerEviction };
  }

  setIdleWorkerEvictionConfig(config: Partial<IdleWorkerEvictionConfig>): IdleWorkerEvictionConfig {
    const merged = resolveIdleWorkerEvictionConfig({
      ...this.getIdleWorkerEvictionConfig(),
      ...config,
    });
    this._idleWorkerEviction = merged;
    olog.info('idle worker eviction config updated', merged);
    return { ...merged };
  }

  idleWorkerEvictionStatus(): IdleWorkerEvictionStatus {
    const cfg = this.getIdleWorkerEvictionConfig();
    return {
      ...cfg,
      loadedWorkers: this.workers.size,
      lastSweepAt: this.idleWorkerLastSweepAt,
      lastEvictedCount: this.idleWorkerLastEvictedCount,
      totalEvictedCount: this.idleWorkerTotalEvictedCount,
      disconnectTimeoutCount: this.idleWorkerDisconnectTimeoutCount,
      lastDisconnectTimeoutAt: this.idleWorkerLastDisconnectTimeoutAt,
    };
  }

  startIdleWorkerEviction(intervalMs = IDLE_WORKER_SWEEP_INTERVAL_MS): void {
    if (this.idleWorkerEvictionTimer || this.closed) return;
    this.idleWorkerEvictionTimer = setInterval(() => {
      void this.evictIdleWorkers().catch(err => {
        olog.error('idle worker eviction sweep failed', {
          err: err instanceof Error ? err.stack : String(err),
        });
      });
    }, intervalMs);
    this.idleWorkerEvictionTimer.unref();
    olog.info('idle worker eviction sweeper started', {
      ...this.getIdleWorkerEvictionConfig(),
      intervalMs,
    });
  }

  stopIdleWorkerEviction(): void {
    if (this.idleWorkerEvictionTimer) {
      clearInterval(this.idleWorkerEvictionTimer);
      this.idleWorkerEvictionTimer = undefined;
    }
  }

  private workerLastActivityAt(entry: WorkerEntry): number {
    return Math.max(entry.lastTurnAt, entry.worker.lastActivityTimestamp());
  }

  private beginPeerCollaborationOp(conversationId: string): () => void {
    const ops = (this.activePeerCollaborationOps ??= new Map());
    ops.set(conversationId, (ops.get(conversationId) ?? 0) + 1);
    let released = false;
    return () => {
      if (released) return;
      released = true;
      const next = (ops.get(conversationId) ?? 0) - 1;
      if (next <= 0) ops.delete(conversationId);
      else ops.set(conversationId, next);
    };
  }

  private hasActivePeerCollaborationOp(conversationId: string): boolean {
    return (this.activePeerCollaborationOps?.get(conversationId) ?? 0) > 0;
  }

  private async withPeerSessionMessageOp<T>(
    sender: ConversationRow,
    targetSessionId: string,
    fn: () => Promise<T>,
  ): Promise<T> {
    const normalizedTargetId = targetSessionId.toLowerCase();
    const destinations = this.opts.sessions.listAll()
      .filter(row => row.mainSessionId.toLowerCase() === normalizedTargetId);
    const targetConversationId = destinations.length === 1
      ? destinations[0]!.conversationId
      : (sender.collaborationPeerId && sender.collaborationParentId && sender.collaborationParentId !== sender.id
        ? sender.collaborationParentId
        : undefined);
    const releaseSender = this.beginPeerCollaborationOp(sender.id);
    const releaseTarget = targetConversationId && targetConversationId !== sender.id
      ? this.beginPeerCollaborationOp(targetConversationId)
      : undefined;
    try {
      return await fn();
    } finally {
      releaseTarget?.();
      releaseSender();
    }
  }

  private hasInFlightPeerCollaborationActivity(conversationId: string): boolean {
    if (this.hasActivePeerCollaborationOp(conversationId)) return true;
    if (this.lifecycle.isLocked(conversationId)) return true;
    if (this.opts.pendingEvents.depth(conversationId) > 0) return true;
    if (this.typingPulsers.has(conversationId)) return true;
    if (this._nativePermissions?.hasPendingForConversation(conversationId)) return true;
    if (this._nativeElicitations?.hasPendingForConversation(conversationId)) return true;
    if ((this.opts.sessions.listActiveDiagnosticTasks?.(conversationId).length ?? 0) > 0) return true;
    const entry = this.workers.get(conversationId);
    if (!entry) return false;
    const syncBlock = typeof entry.worker.syncEvictionBlockReason === 'function'
      ? entry.worker.syncEvictionBlockReason()
      : (entry.worker.isBusy() ? 'busy' : null);
    return !!syncBlock && syncBlock !== 'agent-mode-overridden' && syncBlock !== 'terminal-attached';
  }

  private peerCollaborationEvictionBlockReason(conversationId: string, entry: WorkerEntry): string | null {
    if (this.hasActivePeerCollaborationOp(conversationId)) return 'peer-collaboration-active';
    const conv = this.opts.conversations.get(conversationId);
    if (!conv) return null;
    if (!entry.isPeerV2Managed && !this.peerV2.enabledFor(conversationId, conv.kind)) return null;
    if (conv.collaborationPeerId) {
      const parentId = conv.collaborationParentId;
      if (parentId && parentId !== conversationId && this.hasInFlightPeerCollaborationActivity(parentId)) {
        return 'peer-collaboration-active';
      }
      return null;
    }
    if (entry.isPeerV2Managed || conv.collaborationParentId === conversationId) {
      const childIds = this.opts.conversations.listCollaborationChildIds?.(conversationId) ?? [];
      for (const childId of childIds) {
        if (childId !== conversationId && this.hasInFlightPeerCollaborationActivity(childId)) {
          return 'peer-collaboration-active';
        }
      }
    }
    return null;
  }

  private orchestratorEvictionBlockReason(
    conversationId: string,
    entry: WorkerEntry,
    now: number,
    cfg: IdleWorkerEvictionConfig,
    minIdleMs: number,
  ): string | null {
    if (!cfg.enabled) return 'eviction-disabled';
    const lastActivityAt = this.workerLastActivityAt(entry);
    const idleMs = Math.max(0, now - lastActivityAt);
    if (this.workers.size <= cfg.maxLoadedWorkers) return 'under-cap';
    if (idleMs < minIdleMs) return 'recently-active';
    if (this.opts.pendingEvents.depth(conversationId) > 0) return 'pending-events';
    if (this.typingPulsers.has(conversationId)) return 'typing-active';
    if (this._nativePermissions?.hasPendingForConversation(conversationId)) {
      return 'native-permission-pending';
    }
    if (this._nativeElicitations?.hasPendingForConversation(conversationId)) {
      return 'native-elicitation-pending';
    }
    if ((this.opts.sessions.listActiveDiagnosticTasks?.(conversationId).length ?? 0) > 0) {
      return 'diagnostic-task-persisted';
    }
    return this.peerCollaborationEvictionBlockReason(conversationId, entry);
  }

  private awaitWithBudget<T>(promise: Promise<T>, budgetMs: number): Promise<T | null> {
    if (!Number.isFinite(budgetMs) || budgetMs <= 0) return Promise.resolve(null);
    let timer: NodeJS.Timeout | undefined;
    return new Promise<T | null>((resolve) => {
      let settled = false;
      timer = setTimeout(() => {
        if (settled) return;
        settled = true;
        resolve(null);
      }, budgetMs);
      timer.unref?.();
      promise.then(
        value => {
          if (settled) return;
          settled = true;
          if (timer) clearTimeout(timer);
          resolve(value);
        },
        () => {
          if (settled) return;
          settled = true;
          if (timer) clearTimeout(timer);
          resolve(null);
        },
      );
    });
  }

  private async drainAndDetachForEviction(
    conversationId: string,
    entry: WorkerEntry,
    disconnectTimeoutMs: number,
  ): Promise<void> {
    const drain = this.drainAndDetachWorker(
      conversationId,
      entry,
      disconnectTimeoutMs > 0 ? { controlRpcTimeoutMs: disconnectTimeoutMs } : undefined,
    );
    if (!Number.isFinite(disconnectTimeoutMs) || disconnectTimeoutMs <= 0) {
      await drain;
      return;
    }
    // Worker.shutdownAndWait shares one rpcDeadlineAt across abort+disconnect
    // when controlRpcTimeoutMs is passed; keep the outer fallback strictly
    // larger so real workers always settle cleanly before releasing the lock.
    const outerTimeoutMs = Math.max(disconnectTimeoutMs + 250, Math.round(disconnectTimeoutMs * 2));
    let timer: NodeJS.Timeout | undefined;
    try {
      await new Promise<void>((resolve, reject) => {
        let settled = false;
        timer = setTimeout(() => {
          if (settled) return;
          settled = true;
          const timeoutErr = new Error(
            `idle worker eviction session.disconnect timed out after ${disconnectTimeoutMs}ms`,
          ) as Error & { code?: string };
          timeoutErr.code = RPC_CONTROL_TIMEOUT_CODE;
          void drain.catch(() => {});
          reject(timeoutErr);
        }, outerTimeoutMs);
        timer.unref?.();
        drain.then(
          () => {
            if (settled) return;
            settled = true;
            resolve();
          },
          err => {
            if (settled) return;
            settled = true;
            reject(err);
          },
        );
      });
    } finally {
      if (timer) clearTimeout(timer);
    }
  }

  /** Proactively reclaim safe-idle workers before opening a new SDK session
   *  when loaded workers exceed `maxLoadedWorkers`, bounded by a short budget
   *  so a wedged shared CLI cannot starve `createSession`. */
  async evictIdleWorkersBeforeSessionInit(
    conversationId: string,
    now = Date.now(),
  ): Promise<IdleWorkerEvictionSweepResult> {
    if (this.closed) return { scanned: 0, evicted: [], skipped: [], skippedByReason: {} };
    const budgetMs = this.opts.proactiveEvictionBudgetMs ?? PROACTIVE_EVICTION_BUDGET_MS;
    const startedWallAt = Date.now();
    let lastResult: IdleWorkerEvictionSweepResult = { scanned: 0, evicted: [], skipped: [], skippedByReason: {} };
    for (let attempt = 0; attempt < 2; attempt += 1) {
      const cfg = this.getIdleWorkerEvictionConfig();
      if (this.closed || !cfg.enabled || this.workers.size <= cfg.maxLoadedWorkers) {
        return lastResult;
      }
      const remainingMs = budgetMs - (Date.now() - startedWallAt);
      if (remainingMs <= 0) return lastResult;
      const inFlight = this.idleWorkerEvictionPromise;
      if (inFlight) {
        const settled = await this.awaitWithBudget(inFlight, remainingMs);
        if (!settled) return lastResult;
        lastResult = settled;
        if (settled.evicted.length === 0) return settled;
        continue;
      }
      return this.evictIdleWorkers(now, {
        excludeConversationId: conversationId,
        trigger: 'proactive',
        maxDurationMs: remainingMs,
      });
    }
    return lastResult;
  }

  /** Reclaim safe-idle conversation workers only when loaded workers exceed
   *  `maxLoadedWorkers` (oldest idle first), without disabling channels,
   *  deleting history, or resetting SDK session bindings. Next inbound
   *  activity transparently resumes on demand. */
  async evictIdleWorkers(
    now = Date.now(),
    options?: {
      excludeConversationId?: string;
      trigger?: 'sweep' | 'proactive';
      maxDurationMs?: number;
      disconnectTimeoutMs?: number;
    },
  ): Promise<IdleWorkerEvictionSweepResult> {
    if (this.closed || this.idleWorkerEvictionRunning) {
      return { scanned: 0, evicted: [], skipped: [], skippedByReason: {} };
    }
    const initialCfg = this.getIdleWorkerEvictionConfig();
    if (!initialCfg.enabled) {
      return { scanned: 0, evicted: [], skipped: [], skippedByReason: {} };
    }
    if (this.workers.size <= initialCfg.maxLoadedWorkers) {
      this.idleWorkerLastSweepAt = now;
      this.idleWorkerLastEvictedCount = 0;
      return { scanned: this.workers.size, evicted: [], skipped: [], skippedByReason: {} };
    }

    const trigger = options?.trigger ?? 'sweep';
    const excludeConversationId = options?.excludeConversationId;
    const maxDurationMs = options?.maxDurationMs;
    const disconnectTimeoutMs = options?.disconnectTimeoutMs
      ?? this.opts.idleWorkerDisconnectTimeoutMs
      ?? IDLE_WORKER_DISCONNECT_TIMEOUT_MS;
    const sweepWallStartedAt = Date.now();

    const runSweep = async (): Promise<IdleWorkerEvictionSweepResult> => {
      const minIdleMs = IDLE_WORKER_MIN_IDLE_MS;
      const snapshot = [...this.workers.entries()].map(([conversationId, entry]) => {
        const lastActivityAt = this.workerLastActivityAt(entry);
        return {
          conversationId,
          lastActivityAt,
          idleMs: Math.max(0, now - lastActivityAt),
        };
      });
      snapshot.sort((a, b) => a.lastActivityAt - b.lastActivityAt || a.conversationId.localeCompare(b.conversationId));

      const evicted: IdleWorkerEvictionSweepResult['evicted'] = [];
      const skipped: IdleWorkerEvictionSweepResult['skipped'] = [];

      const tryEvictOne = async (
        conversationId: string,
      ): Promise<
        { evicted: true; idleMs: number }
        | { evicted: false; blockReason: string; rpcTimedOut?: boolean }
      > => {
        if (this.closed) return { evicted: false, blockReason: 'orchestrator-closed' };
        if (excludeConversationId && conversationId === excludeConversationId) {
          return { evicted: false, blockReason: 'excluded' };
        }
        const liveCfg = this.getIdleWorkerEvictionConfig();
        if (!liveCfg.enabled) return { evicted: false, blockReason: 'eviction-disabled' };
        if (this.workers.size <= liveCfg.maxLoadedWorkers) return { evicted: false, blockReason: 'under-cap' };
        if (this.lifecycle.isLocked(conversationId)) return { evicted: false, blockReason: 'lifecycle-locked' };

        const candidateEntry = this.workers.get(conversationId);
        if (!candidateEntry) return { evicted: false, blockReason: 'already-detached' };

        // Run local + async SDK RPC probes outside the lifecycle lock so skipped
        // workers never stall inbound messages or cause CONVERSATION_BUSY failures.
        const preBlock = this.orchestratorEvictionBlockReason(
          conversationId, candidateEntry, now, liveCfg, minIdleMs,
        );
        if (preBlock) return { evicted: false, blockReason: preBlock };

        const remainingBudgetMs = maxDurationMs !== undefined
          ? Math.max(100, maxDurationMs - (Date.now() - sweepWallStartedAt))
          : undefined;
        const probeTimeoutMs = remainingBudgetMs !== undefined ? Math.min(5_000, remainingBudgetMs) : 5_000;
        const rpcBlock = await candidateEntry.worker.checkEvictionBlockReason(probeTimeoutMs);
        if (rpcBlock) return { evicted: false, blockReason: rpcBlock };

        if (this.closed) return { evicted: false, blockReason: 'orchestrator-closed' };
        if (!this.getIdleWorkerEvictionConfig().enabled) return { evicted: false, blockReason: 'eviction-disabled' };
        if (this.lifecycle.isLocked(conversationId)) return { evicted: false, blockReason: 'lifecycle-locked' };

        try {
          return await this.lifecycle.runExclusive(
            conversationId,
            () => this.busyError(),
            async () => {
              const lockedCfg = this.getIdleWorkerEvictionConfig();
              const entry = this.workers.get(conversationId);
              if (!entry || entry !== candidateEntry) {
                return { evicted: false as const, blockReason: 'already-detached' };
              }
              const lockedBlock = this.orchestratorEvictionBlockReason(
                conversationId, entry, now, lockedCfg, minIdleMs,
              );
              if (lockedBlock) return { evicted: false as const, blockReason: lockedBlock };

              const syncBlock = typeof entry.worker.syncEvictionBlockReason === 'function'
                ? entry.worker.syncEvictionBlockReason()
                : (entry.worker.isBusy() ? 'busy' : null);
              if (syncBlock) return { evicted: false as const, blockReason: syncBlock };

              const freshIdleMs = Math.max(0, now - this.workerLastActivityAt(entry));
              const loadedBefore = this.workers.size;
              const sessionId = entry.worker.currentSessionId?.() ?? null;
              let effectiveDisconnectTimeoutMs = disconnectTimeoutMs;
              if (maxDurationMs !== undefined) {
                const remainingMs = maxDurationMs - (Date.now() - sweepWallStartedAt);
                if (remainingMs <= 0) {
                  return { evicted: false as const, blockReason: 'budget-exhausted' };
                }
                effectiveDisconnectTimeoutMs = Math.min(disconnectTimeoutMs, Math.max(50, remainingMs));
              }
              try {
                await this.drainAndDetachForEviction(conversationId, entry, effectiveDisconnectTimeoutMs);
              } catch (drainErr) {
                if (this.workers.get(conversationId) === entry) {
                  this.detachWorker(conversationId, entry);
                }
                if (isRpcControlTimeoutError(drainErr)) {
                  this.idleWorkerDisconnectTimeoutCount += 1;
                  this.idleWorkerLastDisconnectTimeoutAt = now;
                  olog.warn('idle worker eviction disconnect timed out (shared Copilot CLI may be wedged; use /restart-copilot to recover)', {
                    conversationId,
                    sessionId,
                    trigger,
                    timeoutMs: effectiveDisconnectTimeoutMs,
                    loadedBefore,
                    loadedAfter: this.workers.size,
                    err: drainErr instanceof Error ? drainErr.message : String(drainErr),
                  });
                  return { evicted: false as const, blockReason: 'disconnect-timeout', rpcTimedOut: true };
                }
                throw drainErr;
              }
              olog.info('evicted idle worker', {
                conversationId,
                reason: 'lru',
                trigger,
                idleMs: freshIdleMs,
                loadedBefore,
                loadedAfter: this.workers.size,
              });
              return { evicted: true as const, idleMs: freshIdleMs };
            },
          );
        } catch (err) {
          if (err instanceof ConversationLifecycleError && err.code === 'CONVERSATION_BUSY') {
            return { evicted: false, blockReason: 'lifecycle-locked' };
          }
          olog.warn('idle worker eviction failed for conversation', {
            conversationId,
            reason: 'lru',
            trigger,
            err: err instanceof Error ? err.message : String(err),
          });
          return { evicted: false, blockReason: 'eviction-error' };
        }
      };

      for (const candidate of snapshot) {
        const currentCfg = this.getIdleWorkerEvictionConfig();
        if (!currentCfg.enabled) break;
        if (this.workers.size <= currentCfg.maxLoadedWorkers) break;
        if (excludeConversationId && candidate.conversationId === excludeConversationId) continue;
        if (maxDurationMs !== undefined && Date.now() - sweepWallStartedAt >= maxDurationMs) break;
        if (candidate.idleMs < minIdleMs) {
          skipped.push({ conversationId: candidate.conversationId, reason: 'recently-active' });
          continue;
        }
        const res = await tryEvictOne(candidate.conversationId);
        if (res.evicted) {
          evicted.push({ conversationId: candidate.conversationId, reason: 'lru', idleMs: res.idleMs });
        } else {
          skipped.push({ conversationId: candidate.conversationId, reason: res.blockReason });
          if (res.rpcTimedOut) break;
        }
      }

      const skippedByReason: Record<string, number> = {};
      for (const item of skipped) {
        skippedByReason[item.reason] = (skippedByReason[item.reason] ?? 0) + 1;
      }

      this.idleWorkerLastSweepAt = now;
      this.idleWorkerLastEvictedCount = evicted.length;
      this.idleWorkerTotalEvictedCount += evicted.length;
      const finalCfg = this.getIdleWorkerEvictionConfig();
      const loadedWorkers = this.workers.size;
      const summary = {
        trigger,
        scanned: snapshot.length,
        evictedCount: evicted.length,
        skippedCount: skipped.length,
        skippedByReason,
        loadedWorkers,
        maxLoadedWorkers: finalCfg.maxLoadedWorkers,
      };
      if (evicted.length === 0 && finalCfg.enabled && loadedWorkers > finalCfg.maxLoadedWorkers) {
        olog.warn('idle worker eviction sweep evicted no workers while loaded workers exceed cap', summary);
      } else if (evicted.length > 0 && finalCfg.enabled && loadedWorkers > finalCfg.maxLoadedWorkers) {
        olog.warn('idle worker eviction sweep completed with loaded workers still above cap', summary);
      } else if (evicted.length > 0) {
        olog.info('idle worker eviction sweep completed', summary);
      }
      return { scanned: snapshot.length, evicted, skipped, skippedByReason };
    };

    this.idleWorkerEvictionRunning = true;
    const sweepPromise = runSweep().finally(() => {
      this.idleWorkerEvictionRunning = false;
      if (this.idleWorkerEvictionPromise === sweepPromise) {
        this.idleWorkerEvictionPromise = undefined;
      }
    });
    this.idleWorkerEvictionPromise = sweepPromise;
    return sweepPromise;
  }

  setDiagnosticSourceResolver(resolve: (conversationId: string) => string | undefined): void {
    this.legacyDiagnosticSource = resolve;
  }

  async resolveAdaptiveCardView(activity: unknown) {
    return this.adaptiveCardView(activity);
  }

  private resolveOwnerMri(conversationId: string): string | undefined {
    if (!this.opts.ownerAadId) return undefined;
    const conv = this.opts.conversations.getEffective(conversationId);
    const delivery = conv ? this.deliveryConversation(conv) : undefined;
    const candidateIds = new Set<string>([
      ...(delivery ? [delivery.id] : []),
      ...(delivery?.chatParentId ? [delivery.chatParentId] : []),
      ...(conv?.chatParentId ? [conv.chatParentId] : []),
      conversationId,
    ]);
    for (const candidateId of candidateIds) {
      const memberMri = this.opts.members.getByAadOid(candidateId, this.opts.ownerAadId)?.mri;
      if (memberMri && !memberMri.startsWith('28:')) return memberMri;
    }
    const globalMri = this.opts.users?.getByStableId(this.opts.ownerAadId)?.latestTeamsMri ?? undefined;
    return globalMri && !globalMri.startsWith('28:') ? globalMri : undefined;
  }

  private resolveMessageCheckBinding(
    deliveryConversationId: string,
  ): { physicalConversationId: string; threadBinding?: MessageCheckChatThreadBinding } {
    const deliveryRow = this.opts.conversations.get(deliveryConversationId);
    if (deliveryRow?.chatParentId) {
      return {
        physicalConversationId: deliveryRow.chatParentId,
        ...(deliveryRow.chatRootMessageId && (deliveryRow.kind === 'personal' || deliveryRow.kind === 'groupChat')
          ? {
            threadBinding: {
              kind: deliveryRow.kind,
              ...(deliveryRow.teamsChatId ? { chatId: deliveryRow.teamsChatId } : {}),
              rootMessageId: deliveryRow.chatRootMessageId,
            },
          }
          : {}),
      };
    }
    return { physicalConversationId: deliveryConversationId };
  }

  adaptiveCardView(activity: unknown) {
    const parsed = messageCheckViewSchema.safeParse(activity);
    if (!parsed.success) throw new Error('UNSUPPORTED_ADAPTIVE_CARD_VIEW');
    const request = parsed.data;
    const notice = this.opts.events.get(request.value.action.data.noticeId);
    const raw = notice ? JSON.parse(notice.rawJson) : undefined;
    const conv = notice ? this.opts.conversations.getEffective(notice.conversationId) : undefined;
    if (!this.opts.botAppId || request.recipient.id.toLowerCase() !== `28:${this.opts.botAppId.toLowerCase()}`
      || !notice || notice.source !== 'system' || notice.actorKind !== 'system' || notice.kind !== 'message'
      || typeof notice.text !== 'string'
      || raw?.op !== 'message-check-notice' || !conv?.enabled
      || typeof raw.deliveryConversationId !== 'string' || !raw.deliveryConversationId
      || typeof raw.messageId !== 'string' || !raw.messageId) {
      throw new Error('MESSAGE_CHECK_CARD_BINDING_MISMATCH');
    }
    const owner = request.from.aadObjectId.toLowerCase() === this.opts.ownerAadId.toLowerCase()
      && !request.from.id.startsWith('28:');
    const personalIdentity = !request.from.id.startsWith('28:')
      ? personalChatIdentity(activity, this.opts.botAppId)
      : undefined;
    const threadContext = extractMessageCheckThreadContext(activity);
    const { physicalConversationId, threadBinding } = this.resolveMessageCheckBinding(raw.deliveryConversationId);
    const sameConversation = request.conversation.id === physicalConversationId
      || (!!personalIdentity && (
        this.opts.conversations.hasPersonalIdentity(personalIdentity, physicalConversationId)
        || (raw.deliveryConversationId !== physicalConversationId
          && this.opts.conversations.hasPersonalIdentity(personalIdentity, raw.deliveryConversationId))
      ));
    const threadContextConsistent = !threadBinding || (
      (!threadContext.conversationType || threadContext.conversationType === threadBinding.kind)
      && (!threadContext.chatId || !threadBinding.chatId
        || threadContext.chatId.toLowerCase() === threadBinding.chatId.toLowerCase())
      && (!threadContext.replyChainId || threadContext.replyChainId === threadBinding.rootMessageId)
    );
    const matchesCardMessage = request.replyToId === raw.messageId && threadContextConsistent;
    // Teams personal/group chat thread invokes may set replyToId to the immutable thread root
    // instead of the posted card reply ID; accept that only for the owner in the same bound thread.
    const matchesThreadRoot = owner
      && !!threadBinding
      && threadContextConsistent
      && request.replyToId === threadBinding.rootMessageId;
    if (!sameConversation || (!matchesCardMessage && !matchesThreadRoot)) {
      throw new Error('MESSAGE_CHECK_CARD_BINDING_MISMATCH');
    }
    const base = { noticeId: notice.id, summary: notice.text, botAppId: this.opts.botAppId,
      lifecycle: raw.lifecycle?.state,
      ownerMri: this.resolveOwnerMri(notice.conversationId) };
    if (!owner) return messageCheckCard(base);
    const candidate = typeof raw.candidateEventId === 'string' ? this.opts.events.get(raw.candidateEventId) : undefined;
    const checkId = candidate ? JSON.parse(candidate.rawJson).rai?.checkId : undefined;
    const audit = typeof checkId === 'string' ? this.opts.events.get(checkId) : undefined;
    const check = audit?.kind === 'messageCheck' && audit.conversationId === candidate?.conversationId
      ? JSON.parse(audit.rawJson).messageCheck : undefined;
    return messageCheckCard({ ...base, page: request.value.action.data.page, details: {
      draft: candidate?.text ?? 'The original draft is unavailable in the saved audit.',
      reason: typeof check?.reason === 'string' ? check.reason : 'No detailed review reason was recorded.',
      status: `${raw.verdict} (${raw.code})`,
    } });
  }

  private resolveNativePermissionConversationId(conversationId: string): string {
    try {
      return resolveThreadRoute({ conversationId }, this.threadRouteStores).logicalThreadId;
    } catch {
      return conversationId;
    }
  }

  private boundChannelThreadId(conversationId: string): string | null {
    const conv = this.opts.conversations.get(conversationId);
    if (conv?.kind !== 'channel' && !isPendingChannelThread(conversationId)) return null;
    try {
      const occ = this.workers.get(conversationId)?.worker.currentOccurrence();
      return resolveThreadRoute({
        conversationId,
        occurrenceId: occ ?? undefined,
      }, this.threadRouteStores).teamsThreadId;
    } catch {
      return null;
    }
  }

  private resolveNativePermissionTeamsTarget(conversationId: string):
    | {
      targetConversationId: string;
      deliveryAliasId?: string;
      chatThread?: { chatId: string; rootMessageId: string };
    }
    | { unavailableReason: string } {
    const conv = this.opts.conversations.getEffective(conversationId) ?? this.opts.conversations.get(conversationId);
    if (!conv || !conv.enabled) return { unavailableReason: 'CONVERSATION_UNAVAILABLE' };

    const verifyOwnerPersonal = (targetId: string, tenantId?: string | null): boolean => {
      const effectiveTenantId = tenantId ?? this.opts.tenantId;
      return !!effectiveTenantId && !!this.opts.botAppId && this.opts.conversations.hasPersonalIdentity(
        { tenantId: effectiveTenantId, botAppId: this.opts.botAppId, userId: this.opts.ownerAadId },
        targetId,
      );
    };

    if (conv.kind === 'channel') {
      const teamsThreadId = this.boundChannelThreadId(conversationId);
      if (!teamsThreadId || isPendingChannelThread(teamsThreadId) || isChannelScopeId(teamsThreadId, 'channel')) {
        return { unavailableReason: 'NO_TEAMS_THREAD_TARGET' };
      }
      const threadConv = this.opts.conversations.getEffective(teamsThreadId)
        ?? this.opts.conversations.get(teamsThreadId);
      if (threadConv && !threadConv.enabled) return { unavailableReason: 'CONVERSATION_UNAVAILABLE' };
      return { targetConversationId: teamsThreadId };
    }

    if (isPendingChannelThread(conv.id) || isChannelScopeId(conv.id, conv.kind) || isPersonalChatScopeId(conv.id)) {
      return { unavailableReason: 'NO_TEAMS_THREAD_TARGET' };
    }
    // Never deliver a permission card into a non-owner's personal 1:1 chat.
    if (conv.kind === 'personal' && !verifyOwnerPersonal(conv.chatParentId ?? conv.id, conv.tenantId)) {
      return { unavailableReason: 'NON_OWNER_PERSONAL_CHAT' };
    }
    let chatThread: { chatId: string; rootMessageId: string } | undefined;
    if (conv.chatParentId) {
      if (!conv.teamsChatId || !conv.chatRootMessageId) return { unavailableReason: 'CHAT_THREAD_UNRESOLVED' };
      chatThread = { chatId: conv.teamsChatId, rootMessageId: conv.chatRootMessageId };
    }
    return {
      targetConversationId: conv.chatParentId ?? conv.id,
      ...(chatThread ? { chatThread } : {}),
    };
  }

  get nativePermissions(): NativePermissionManager {
    if (!this._nativePermissions) {
      this._nativePermissions = new NativePermissionManager({
        botAppId: this.opts.botAppId ?? '',
        ownerAadId: this.opts.ownerAadId,
        resolveConversationId: (conversationId) => this.resolveNativePermissionConversationId(conversationId),
        onChanged: (conversationId, items) => {
          this.publishRelayActivity();
          this.opts.onNativePermissionsChanged?.(conversationId, items);
          const teamsThreadId = this.boundChannelThreadId(conversationId);
          if (teamsThreadId && teamsThreadId !== conversationId) {
            this.opts.onNativePermissionsChanged?.(teamsThreadId, items);
          }
        },
        teams: {
          sendCard: async ({ conversationId, card }) => {
            const relay = this.opts.relay;
            if (!relay?.sendOwnerTargetedCard) return { unavailableReason: 'RELAY_UNAVAILABLE' };
            const resolved = this.resolveNativePermissionTeamsTarget(conversationId);
            if ('unavailableReason' in resolved) return resolved;
            const { targetConversationId, chatThread } = resolved;
            const requiredCapabilities = ['owner-targeted-cards-v1', NATIVE_PERMISSION_RELAY_CAP];
            if (typeof relay.waitForRelayCapabilities === 'function') {
              if (!await relay.waitForRelayCapabilities(requiredCapabilities, targetConversationId)) {
                return { unavailableReason: 'NOT_CONNECTED' };
              }
            }
            if (typeof relay.hasRelayCapability === 'function'
              && requiredCapabilities.some(cap => !relay.hasRelayCapability(cap))) {
              return { unavailableReason: 'RELAY_UPGRADE_REQUIRED' };
            }
            const res = await relay.sendOwnerTargetedCard({
              conversationId: targetConversationId,
              ...(chatThread ? { chatThread } : {}),
              card,
              notifyOwner: false,
              requiredCapabilities,
            });
            if (res.error || !res.messageId) {
              return { unavailableReason: res.error?.code ?? 'DELIVERY_UNCERTAIN' };
            }
            return {
              delivery: {
                conversationId: targetConversationId,
                messageId: res.messageId,
                ...(chatThread ? { chatThread } : {}),
              },
            };
          },
          updateCard: async ({ delivery, card }) => {
            const relay = this.opts.relay;
            if (!relay?.updateOwnerTargetedCard) return;
            await relay.updateOwnerTargetedCard({
              conversationId: delivery.conversationId,
              messageId: delivery.messageId,
              ...(delivery.chatThread ? { chatThread: delivery.chatThread } : {}),
              card,
              notifyOwner: false,
              requiredCapabilities: ['owner-targeted-cards-v1', NATIVE_PERMISSION_RELAY_CAP],
            });
          },
        },
      });
    }
    return this._nativePermissions;
  }

  get nativeElicitations(): NativeElicitationManager {
    if (!this._nativeElicitations) {
      this._nativeElicitations = new NativeElicitationManager({
        botAppId: this.opts.botAppId ?? '',
        ownerAadId: this.opts.ownerAadId,
        resolveConversationId: (conversationId) => this.resolveNativePermissionConversationId(conversationId),
        onChanged: (conversationId, items) => {
          this.opts.onNativeElicitationsChanged?.(conversationId, items);
          const teamsThreadId = this.boundChannelThreadId(conversationId);
          if (teamsThreadId && teamsThreadId !== conversationId) {
            this.opts.onNativeElicitationsChanged?.(teamsThreadId, items);
          }
        },
        teams: {
          sendCard: async ({ conversationId, card }) => {
            const relay = this.opts.relay;
            if (!relay?.sendOwnerTargetedCard) return { unavailableReason: 'RELAY_UNAVAILABLE' };
            const resolved = this.resolveNativePermissionTeamsTarget(conversationId);
            if ('unavailableReason' in resolved) return resolved;
            const { targetConversationId, chatThread } = resolved;
            const requiredCapabilities = ['owner-targeted-cards-v1', NATIVE_ELICITATION_RELAY_CAP];
            if (typeof relay.waitForRelayCapabilities === 'function') {
              if (!await relay.waitForRelayCapabilities(requiredCapabilities, targetConversationId)) {
                return { unavailableReason: 'NOT_CONNECTED' };
              }
            }
            if (typeof relay.hasRelayCapability === 'function'
              && requiredCapabilities.some(cap => !relay.hasRelayCapability(cap))) {
              return { unavailableReason: 'RELAY_UPGRADE_REQUIRED' };
            }
            const res = await relay.sendOwnerTargetedCard({
              conversationId: targetConversationId,
              ...(chatThread ? { chatThread } : {}),
              card,
              notifyOwner: false,
              requiredCapabilities,
            });
            if (res.error || !res.messageId) {
              return { unavailableReason: res.error?.code ?? 'DELIVERY_UNCERTAIN' };
            }
            return {
              delivery: {
                conversationId: targetConversationId,
                messageId: res.messageId,
                ...(chatThread ? { chatThread } : {}),
              },
            };
          },
          updateCard: async ({ delivery, card }) => {
            const relay = this.opts.relay;
            if (!relay?.updateOwnerTargetedCard) return;
            await relay.updateOwnerTargetedCard({
              conversationId: delivery.conversationId,
              messageId: delivery.messageId,
              ...(delivery.chatThread ? { chatThread: delivery.chatThread } : {}),
              card,
              notifyOwner: false,
              requiredCapabilities: ['owner-targeted-cards-v1', NATIVE_ELICITATION_RELAY_CAP],
            });
          },
        },
      });
    }
    return this._nativeElicitations;
  }

  hasPendingNativeElicitation(conversationId: string): boolean {
    return !!this._nativeElicitations?.hasPendingForConversation(conversationId);
  }

  async handleNativeElicitationCardAction(input: {
    conversationId: string;
    conversationType?: string;
    tenantId?: string;
    personalIdentity?: PersonalChatIdentity;
    actorAadId?: string;
    actorMri?: string;
    botAppId?: string;
    replyToId?: string;
    value: unknown;
  }) {
    const parsed = parseNativeElicitationCardAction(input.value);
    if (!parsed) {
      olog.info('native elicitation card action rejected', { conversationId: input.conversationId, reason: 'invalid-payload' });
      return { ok: false as const, code: 'INVALID_PAYLOAD', message: 'Invalid elicitation card payload.' };
    }
    const ownerAadId = this.opts.ownerAadId?.trim();
    const expectedBotAppId = this.opts.botAppId?.trim();
    const expectedTenantId = this.opts.tenantId?.trim();
    const same = (a: string | undefined, b: string) => !!a && a.toLowerCase() === b.toLowerCase();
    const replyToId = input.replyToId?.trim();
    if (!ownerAadId || !same(input.actorAadId, ownerAadId)
      || !input.actorMri || !/^(?:29:|8:orgid:)/i.test(input.actorMri)
      || !expectedBotAppId || !same(input.botAppId, expectedBotAppId)
      || (expectedTenantId && !same(input.tenantId, expectedTenantId))
      || !replyToId) {
      olog.warn('native elicitation card action rejected', {
        conversationId: input.conversationId, requestId: parsed.requestId,
        hasReplyToId: !!replyToId, reason: 'unauthorized',
      });
      return { ok: false as const, code: 'UNAUTHORIZED', message: 'Only the bot owner can answer elicitation requests.' };
    }
    return this.nativeElicitations.submitDecision({
      botAppId: parsed.botAppId,
      conversationId: parsed.conversationId,
      sessionId: parsed.sessionId,
      requestId: parsed.requestId,
      promptDigest: parsed.digest,
      action: parsed.elicitationAction,
      ...(parsed.presetField !== undefined && parsed.presetValue !== undefined
        ? { teamsPreset: { field: parsed.presetField, value: parsed.presetValue } }
        : { teamsIndexedInputs: parsed.indexedInputs }),
      surface: 'teams',
      principal: input.actorAadId!,
      replyToId,
      matchesConversation: (targetId) => {
        const targetConv = this.opts.conversations.get(targetId);
        const deliveryId = targetConv?.chatParentId ?? targetId;
        if (input.conversationId === targetId || input.conversationId === deliveryId) return true;
        const resolved = this.resolveNativePermissionTeamsTarget(targetId);
        const resolvedTargetId = 'targetConversationId' in resolved ? resolved.targetConversationId : undefined;
        const resolvedAliasId = 'targetConversationId' in resolved ? resolved.deliveryAliasId : undefined;
        if (resolvedTargetId && input.conversationId === resolvedTargetId) return true;
        if (resolvedAliasId && input.conversationId === resolvedAliasId) return true;
        if (input.conversationType === 'personal' && input.personalIdentity) {
          return this.opts.conversations.hasPersonalIdentity(input.personalIdentity, targetId)
            || this.opts.conversations.hasPersonalIdentity(input.personalIdentity, deliveryId)
            || (!!resolvedTargetId && this.opts.conversations.hasPersonalIdentity(input.personalIdentity, resolvedTargetId));
        }
        return false;
      },
    });
  }

  async handleNativePermissionCardAction(input: {
    conversationId: string;
    conversationType?: string;
    tenantId?: string;
    personalIdentity?: PersonalChatIdentity;
    actorAadId?: string;
    actorMri?: string;
    botAppId?: string;
    replyToId?: string;
    value: unknown;
  }) {
    const parsed = parseNativePermissionCardAction(input.value);
    if (!parsed) {
      olog.info('native permission card action rejected', { conversationId: input.conversationId, reason: 'invalid-payload' });
      return { ok: false as const, code: 'INVALID_PAYLOAD', message: 'Invalid permission card payload.' };
    }
    const ownerAadId = this.opts.ownerAadId?.trim();
    const expectedBotAppId = this.opts.botAppId?.trim();
    const expectedTenantId = this.opts.tenantId?.trim();
    const same = (a: string | undefined, b: string) => !!a && a.toLowerCase() === b.toLowerCase();
    const replyToId = input.replyToId?.trim();
    if (!ownerAadId || !same(input.actorAadId, ownerAadId)
      || !input.actorMri || !/^(?:29:|8:orgid:)/i.test(input.actorMri)
      || !expectedBotAppId || !same(input.botAppId, expectedBotAppId)
      || (expectedTenantId && !same(input.tenantId, expectedTenantId))
      || !replyToId) {
      olog.warn('native permission card action rejected', {
        conversationId: input.conversationId, requestId: parsed.requestId,
        hasReplyToId: !!replyToId, reason: 'unauthorized',
      });
      return { ok: false as const, code: 'UNAUTHORIZED', message: 'Only the bot owner can decide permission requests.' };
    }
    return this.nativePermissions.submitDecision({
      botAppId: parsed.botAppId,
      conversationId: parsed.conversationId,
      sessionId: parsed.sessionId,
      requestId: parsed.requestId,
      operationDigest: parsed.digest,
      decision: parsed.decision,
      surface: 'teams',
      principal: input.actorAadId!,
      replyToId,
      matchesConversation: (targetId) => {
        const targetConv = this.opts.conversations.get(targetId);
        const deliveryId = targetConv?.chatParentId ?? targetId;
        if (input.conversationId === targetId || input.conversationId === deliveryId) return true;
        const resolved = this.resolveNativePermissionTeamsTarget(targetId);
        const resolvedTargetId = 'targetConversationId' in resolved ? resolved.targetConversationId : undefined;
        const resolvedAliasId = 'targetConversationId' in resolved ? resolved.deliveryAliasId : undefined;
        if (resolvedTargetId && input.conversationId === resolvedTargetId) return true;
        if (resolvedAliasId && input.conversationId === resolvedAliasId) return true;
        if (input.conversationType === 'personal' && input.personalIdentity) {
          return this.opts.conversations.hasPersonalIdentity(input.personalIdentity, targetId)
            || this.opts.conversations.hasPersonalIdentity(input.personalIdentity, deliveryId)
            || (!!resolvedTargetId && this.opts.conversations.hasPersonalIdentity(input.personalIdentity, resolvedTargetId));
        }
        return false;
      },
    });
  }

  async handleMainAgentStopCardAction(input: {
    conversationId: string;
    conversationType?: string;
    tenantId?: string;
    personalIdentity?: PersonalChatIdentity;
    actorAadId?: string;
    actorMri?: string;
    botAppId?: string;
    replyToId?: string;
    value: unknown;
  }): Promise<{ outcome: 'stopped' | 'already-stopping' | 'ignored' | 'rejected' | 'failed'; reason?: string }> {
    const parsed = parseMainAgentStopCardAction(input.value);
    if (!parsed) {
      olog.info('main-agent stop card action rejected', { conversationId: input.conversationId, reason: 'invalid-payload' });
      return { outcome: 'rejected', reason: 'invalid-payload' };
    }
    const ownerAadId = this.opts.ownerAadId?.trim();
    const expectedBotAppId = this.opts.botAppId?.trim();
    const expectedTenantId = this.opts.tenantId?.trim();
    const same = (a: string | undefined, b: string) => !!a && a.toLowerCase() === b.toLowerCase();
    const replyToId = input.replyToId?.trim();
    if (!ownerAadId || !same(input.actorAadId, ownerAadId)
      || !input.actorMri || !/^(?:29:|8:orgid:)/i.test(input.actorMri)
      || !expectedBotAppId || !same(input.botAppId, expectedBotAppId)
      || (expectedTenantId && !same(input.tenantId, expectedTenantId))
      || !replyToId) {
      olog.warn('main-agent stop card action rejected', {
        conversationId: input.conversationId, turnId: parsed.turnId,
        hasReplyToId: !!replyToId, reason: 'unauthorized',
      });
      return { outcome: 'rejected', reason: 'unauthorized' };
    }
    const tracker = this._nativeCardTracker;
    if (!tracker) return { outcome: 'ignored', reason: 'no-active-card' };
    const matched = tracker.findActiveOwnerMainCard({
      turnId: parsed.turnId,
      replyToId,
      matchesConversation: (targetId) => {
        const targetConv = this.opts.conversations.get(targetId);
        const deliveryId = targetConv?.chatParentId ?? targetId;
        if (input.conversationId === targetId || input.conversationId === deliveryId) return true;
        if (input.conversationType === 'personal' && input.personalIdentity) {
          return this.opts.conversations.hasPersonalIdentity(input.personalIdentity, targetId)
            || this.opts.conversations.hasPersonalIdentity(input.personalIdentity, deliveryId);
        }
        return false;
      },
    });
    if (!matched) {
      olog.info('main-agent stop card action ignored', {
        conversationId: input.conversationId, turnId: parsed.turnId, replyToId, reason: 'stale-or-mismatched',
      });
      return { outcome: 'ignored', reason: 'stale-or-mismatched' };
    }
    if (matched.stopping) return { outcome: 'already-stopping' };
    const targetConv = this.opts.conversations.getEffective(matched.target)
      ?? this.opts.conversations.getEffective(matched.conversationId);
    if (targetConv?.enabled !== 1) return { outcome: 'ignored', reason: 'conversation-disabled' };

    tracker.setMainTurnStopping(matched.conversationId, matched.callId, true);
    olog.info('main-agent stop card action accepted', {
      conversationId: matched.conversationId, target: matched.target, turnId: matched.callId, messageId: matched.messageId,
    });
    const directKey = resolveThreadRoute({ conversationId: matched.conversationId }, this.threadRouteStores).logicalThreadId;
    const abortTarget = this.workers.has(directKey) ? matched.conversationId : matched.target;
    try {
      const active = await this.abortWorkerTurn(abortTarget);
      if (!active) {
        const route = resolveThreadRoute({ conversationId: abortTarget }, this.threadRouteStores);
        const stillInFlight = this.workers.get(route.logicalThreadId)?.worker.isTurnInFlight() ?? false;
        if (stillInFlight) {
          tracker.setMainTurnStopping(matched.conversationId, matched.callId, false);
          olog.warn('main-agent stop card abort unconfirmed while turn still in flight', {
            conversationId: matched.conversationId, turnId: matched.callId,
          });
          return { outcome: 'failed', reason: 'abort-unconfirmed' };
        }
        tracker.finishMainTurn(matched.conversationId, matched.callId, 'aborted');
      }
      return { outcome: 'stopped' };
    } catch (error) {
      tracker.setMainTurnStopping(matched.conversationId, matched.callId, false);
      olog.warn('main-agent stop card abort threw', {
        conversationId: matched.conversationId, turnId: matched.callId,
        error: error instanceof Error ? error.message : String(error),
      });
      return { outcome: 'failed', reason: 'abort-error' };
    }
  }

  async handleGuardrailSetupCardAction(input: {
    conversationId: string;
    conversationType?: string;
    tenantId?: string;
    personalIdentity?: PersonalChatIdentity;
    actorAadId?: string;
    actorMri?: string;
    botAppId?: string;
    replyToId?: string;
    value: unknown;
  }): Promise<
    | { ok: true; decision: 'applied' | 'ignored' | 'ignored_global'; applied: string[]; alreadyDecided?: boolean }
    | { ok: false; code: string; message: string }
  > {
    const parsed = parseGuardrailSetupCardAction(input.value);
    if (!parsed) {
      olog.info('[guardrail-setup] card action rejected', { conversationId: input.conversationId, reason: 'invalid-payload' });
      return { ok: false, code: 'INVALID_PAYLOAD', message: 'Invalid guardrail setup card payload.' };
    }
    const ownerAadId = this.opts.ownerAadId?.trim();
    const expectedBotAppId = this.opts.botAppId?.trim();
    const expectedTenantId = this.opts.tenantId?.trim();
    const same = (a: string | undefined, b: string) => !!a && a.toLowerCase() === b.toLowerCase();
    const replyToId = input.replyToId?.trim();
    if (
      !ownerAadId || !same(input.actorAadId, ownerAadId)
      || !input.actorMri || !/^(?:29:|8:orgid:)/i.test(input.actorMri)
      || !expectedBotAppId || !same(input.botAppId, expectedBotAppId) || !same(parsed.botAppId, expectedBotAppId)
      || (expectedTenantId && !same(input.tenantId, expectedTenantId))
      || !replyToId
      || (input.conversationType && !['groupChat', 'channel', 'personal'].includes(input.conversationType))
    ) {
      olog.warn('[guardrail-setup] card action rejected (unauthorized)', {
        conversationId: input.conversationId,
        hasReplyToId: !!replyToId,
        conversationType: input.conversationType,
      });
      return { ok: false, code: 'UNAUTHORIZED', message: 'Only the bot owner in the matching tenant can submit guardrail setup.' };
    }

    const fromPersonal = input.conversationType === 'personal';
    const conv = fromPersonal
      ? this.opts.conversations.getEffective(parsed.scopeId)
      : this.opts.conversations.getEffective(input.conversationId);
    if (!conv || (conv.kind !== 'groupChat' && conv.kind !== 'channel')) {
      return { ok: false, code: 'INVALID_SCOPE', message: 'Guardrail setup applies only to non-1:1 group chats and channels.' };
    }
    const actualScopeId = this.opts.conversations.configScopeId(conv.id);
    if (actualScopeId !== parsed.scopeId) {
      olog.warn('[guardrail-setup] card action scope mismatch', {
        conversationId: input.conversationId, actualScopeId, payloadScopeId: parsed.scopeId,
      });
      return { ok: false, code: 'SCOPE_MISMATCH', message: 'Card scope does not match this conversation.' };
    }

    return this.withGuardrailScopeLock(actualScopeId, async () => {
      const latestConv = this.opts.conversations.getEffective(actualScopeId) ?? conv;
      const cardState = parseGuardrailReviewCardState(latestConv.guardrailReviewCardJson);
      const matchedCard = cardState.cards.find(entry => {
        if (entry.cardMessageId !== replyToId) return false;
        if (fromPersonal) {
          if (entry.inPersonalChat !== true) return false;
          if (entry.deliveryConversationId === input.conversationId) return true;
          return !!input.personalIdentity
            && this.opts.conversations.hasPersonalIdentity(input.personalIdentity, entry.deliveryConversationId);
        }
        return !entry.inPersonalChat
          && (entry.deliveryConversationId === input.conversationId
            || entry.deliveryConversationId === (latestConv.chatParentId ?? latestConv.id));
      });
      if (!matchedCard) {
        olog.warn('[guardrail-setup] card action rejected (unmatched card message)', {
          scopeId: actualScopeId, conversationId: input.conversationId, replyToId, fromPersonal,
        });
        return { ok: false, code: 'STALE_CARD', message: 'This guardrail setup card is not active for this conversation.' };
      }

      const conversationKind: 'groupChat' | 'channel' = latestConv.kind === 'channel' ? 'channel' : 'groupChat';
      const conversationLabel = this.resolveGuardrailConversationLabel(latestConv);
      const updateCardsInPlace = async (card: Record<string, unknown>, targets = cardState.cards): Promise<boolean> => {
        if (!this.opts.relay?.updateOwnerTargetedCard || targets.length === 0) return false;
        let allSucceeded = true;
        for (const entry of targets) {
          try {
            const res = await this.opts.relay.updateOwnerTargetedCard({
              conversationId: entry.deliveryConversationId,
              ...(entry.chatThread ? { chatThread: entry.chatThread } : {}),
              messageId: entry.cardMessageId,
              card,
              notifyOwner: false,
            });
            if (res?.error) {
              allSucceeded = false;
              olog.warn('[guardrail-setup] in-place card update returned error', {
                scopeId: actualScopeId, messageId: entry.cardMessageId,
                errorCode: res.error.code, errorMessage: res.error.message,
              });
            }
          } catch (err) {
            allSucceeded = false;
            olog.warn('[guardrail-setup] in-place card update failed', {
              scopeId: actualScopeId, messageId: entry.cardMessageId,
              err: err instanceof Error ? err.message : String(err),
            });
          }
        }
        return allSucceeded;
      };

      if (latestConv.guardrailReviewState !== 'pending') {
        const decision = cardState.decision ?? (latestConv.guardrailReviewState === 'applied' ? 'applied' : 'ignored');
        const resolvedCard = buildGuardrailResolvedCard({
          conversationKind,
          conversationLabel,
          scopeId: actualScopeId,
          decision,
          appliedSummary: cardState.appliedSummary ?? [],
          consoleBaseUrl: this.resolveGuardrailConsoleBaseUrl(),
          lang: matchedCard.lang,
        });
        await updateCardsInPlace(resolvedCard, [matchedCard]);
        return { ok: true, decision, applied: cardState.appliedSummary ?? [], alreadyDecided: true };
      }

      const nowMs = this.nowGuardrailSetupMs();

      if (parsed.operation === 'ignore_chat' || parsed.operation === 'ignore_global') {
        if (parsed.operation === 'ignore_global') {
          if (this.opts.saveGuardrailSetupPromptEnabled) {
            await this.opts.saveGuardrailSetupPromptEnabled(false);
          }
          this.opts.guardrailSetupPromptEnabled = false;
        }
        const decision = parsed.operation === 'ignore_global' ? 'ignored_global' : 'ignored';
        const nextState: GuardrailReviewCardState = {
          ...cardState,
          decidedAt: nowMs,
          decision,
          appliedSummary: [],
        };
        this.opts.conversations.setGuardrailReviewState(
          actualScopeId,
          'ignored',
          serializeGuardrailReviewCardState(nextState),
        );
        const resolvedCard = buildGuardrailResolvedCard({
          conversationKind,
          conversationLabel,
          scopeId: actualScopeId,
          decision,
          appliedSummary: [],
          consoleBaseUrl: this.resolveGuardrailConsoleBaseUrl(),
          lang: matchedCard.lang,
        });
        await updateCardsInPlace(resolvedCard);
        olog.info('[guardrail-setup] owner dismissed setup card', { scopeId: actualScopeId, decision });
        return { ok: true, decision, applied: [] };
      }

      // operation === 'apply': validate intro message, external credit limit, and agent mode BEFORE mutating any guardrail.
      const shown = new Set<GuardrailKey>(matchedCard.shownGuardrails);
      const spaceDesc = conversationKind === 'channel' ? 'channel' : 'group chat';
      const wantSendIntro = isToggleChecked(parsed.sendIntroMessage);
      const botDisplayName = this.opts.mentionCompose?.displayName?.trim() || undefined;
      const initialAgentModeChoice = matchedCard.initialAgentModeChoice ?? 'inherit';
      const currentAgentModeChoice = latestConv.agentMode ?? 'inherit';
      const submittedDraft = draftFromGuardrailAction(parsed);
      const renderValidationError = (
        validationError: string,
        opts?: { introEditorVisible?: boolean; refreshAgentMode?: boolean },
      ) => {
        const keepSubmittedAgentMode = opts?.refreshAgentMode !== true
          && parsed.agentModeChoice !== undefined
          && parsed.agentModeChoice !== initialAgentModeChoice;
        const draft = keepSubmittedAgentMode
          ? submittedDraft
          : { ...submittedDraft, agentModeChoice: undefined };
        return {
          card: buildGuardrailSetupCard({
            scopeId: actualScopeId,
            deliveryConversationId: matchedCard.deliveryConversationId,
            botAppId: expectedBotAppId,
            conversationKind,
            conversationLabel,
            deliveredInPersonalChat: matchedCard.inPersonalChat === true,
            unconfigured: matchedCard.shownGuardrails,
            ...this.buildGuardrailCardContext(latestConv),
            hostTimeZone: resolveHostTimeZone(),
            lang: matchedCard.lang,
            draft,
            ...(opts?.introEditorVisible ? { introEditorVisible: true } : {}),
            validationError,
          }),
          syncAgentModeSnapshot: !keepSubmittedAgentMode,
        };
      };

      let resolvedIntroText: string | undefined;
      if (wantSendIntro) {
        const introResult = resolveIntroMessageText(parsed.introMessageText, {
          botDisplayName,
          conversationKind,
        });
        if (!introResult.ok) {
          const { card: errorCard, syncAgentModeSnapshot } = renderValidationError(
            introResult.error,
            { introEditorVisible: true },
          );
          if (await updateCardsInPlace(errorCard, [matchedCard]) && syncAgentModeSnapshot) {
            matchedCard.initialAgentModeChoice = currentAgentModeChoice;
            this.opts.conversations.updateGuardrailReviewCard(
              actualScopeId,
              serializeGuardrailReviewCardState(cardState),
            );
          }
          return { ok: false, code: 'INVALID_INTRO_MESSAGE', message: introResult.error };
        }
        resolvedIntroText = introResult.text;
      }

      let chosenCreditLimit: string | null = null;
      if (shown.has('externalCreditLimit')) {
        const customRaw = parsed.creditLimitCustom?.trim() ?? '';
        const presetRaw = parsed.creditLimitPreset?.trim() ?? '';
        const candidate = customRaw || (presetRaw && presetRaw !== 'none' ? presetRaw : '');
        if (candidate) {
          try {
            creditsToNanoAiu(candidate);
            chosenCreditLimit = candidate;
          } catch {
            const { card: errorCard, syncAgentModeSnapshot } = renderValidationError(
              'External AI credit limit must be a non-negative number (for example, 50000 or 200000).',
            );
            if (await updateCardsInPlace(errorCard, [matchedCard]) && syncAgentModeSnapshot) {
              matchedCard.initialAgentModeChoice = currentAgentModeChoice;
              this.opts.conversations.updateGuardrailReviewCard(
                actualScopeId,
                serializeGuardrailReviewCardState(cardState),
              );
            }
            return { ok: false, code: 'INVALID_CREDIT_LIMIT', message: 'Invalid external credit limit value.' };
          }
        }
      }

      // Check per-space Agent mode snapshot BEFORE mutating any guardrail:
      // - If the submitted value matches the card's initial snapshot, leave any newer Console choice untouched.
      // - If the user explicitly picked a conflicting choice after Console updated Agent mode, refresh the card first.
      let applyAgentModeChoice: ConversationAgentMode | null | undefined;
      if (parsed.agentModeChoice !== undefined && parsed.agentModeChoice !== initialAgentModeChoice) {
        if (currentAgentModeChoice !== initialAgentModeChoice && parsed.agentModeChoice !== currentAgentModeChoice) {
          const { card: refreshedCard } = renderValidationError(
            'Agent mode was updated in Console after this card was sent. Review the refreshed choice and click Apply selected again.',
            { refreshAgentMode: true },
          );
          if (await updateCardsInPlace(refreshedCard, [matchedCard])) {
            matchedCard.initialAgentModeChoice = currentAgentModeChoice;
            this.opts.conversations.updateGuardrailReviewCard(
              actualScopeId,
              serializeGuardrailReviewCardState(cardState),
            );
          }
          return { ok: false, code: 'STALE_AGENT_MODE', message: 'Agent mode was updated in Console since this card was sent.' };
        }
        applyAgentModeChoice = parsed.agentModeChoice === 'inherit' ? null : parsed.agentModeChoice;
      }

      const applied: string[] = [];

      // 1. AI Reply Check (Outbound RAI)
      if (shown.has('aiReplyCheck') && this.opts.messageChecks
        && (parsed.aiReplyCheck === 'per-conv' || parsed.aiReplyCheck === 'on')) {
        const status = this.opts.messageChecks.status();
        const nextMode = status.mode === 'on' ? 'on' : parsed.aiReplyCheck;
        await this.configureMessageChecks({
          mode: nextMode,
          ...(status.retryRejectedOutput !== undefined ? { retryRejectedOutput: status.retryRejectedOutput } : {}),
          ...(status.reviewerModel !== undefined && !status.reviewerModelUnsupported
            ? { reviewerModel: status.reviewerModel } : {}),
          ...(status.dailyAuditEnabled !== undefined ? { dailyAuditEnabled: status.dailyAuditEnabled } : {}),
          ...(status.dailyAuditTime !== undefined ? { dailyAuditTime: status.dailyAuditTime } : {}),
          ...(status.dailyAuditModel !== undefined ? { dailyAuditModel: status.dailyAuditModel } : {}),
        }, true);
        if (parsed.aiReplyCheck === 'per-conv') {
          this.opts.conversations.setOutboundRaiEnabled(actualScopeId, true);
          applied.push(`AI Reply Check: enabled for this ${conversationKind === 'channel' ? 'channel' : 'group chat'}`);
        } else {
          applied.push('AI Reply Check: enabled bot-wide');
        }
      }

      // 2. Tool Policy (bot-wide dropdown preset, gracefully restarts active workers)
      if (shown.has('toolPolicy') && this.opts.externalToolPolicy) {
        const preset = parsed.toolPolicyPreset
          ?? (isToggleChecked(parsed.enableToolPolicy) ? 'none' : 'off');
        if (preset === 'query') {
          await this.setExternalToolMode('custom', [...EXTERNAL_TOOL_QUERY_PRESET], true);
          applied.push('Tool Policy: enabled bot-wide (Query — read-only)');
        } else if (preset === 'limited') {
          await this.setExternalToolMode('custom', [...EXTERNAL_TOOL_LIMITED_PRESET], true);
          applied.push('Tool Policy: enabled bot-wide (Limited operations)');
        } else if (preset === 'none') {
          await this.setExternalToolMode('none', undefined, true);
          applied.push('Tool Policy: enabled bot-wide (Chat only)');
        } else if (preset === 'all') {
          await this.setExternalToolMode('all', undefined, true);
          applied.push('Tool Policy: enabled bot-wide (All tools — per-user overrides active)');
        }
      }

      // 3. Risk Protection (bot-wide)
      if (shown.has('riskProtection') && this.opts.users && isToggleChecked(parsed.enableRiskProtection)) {
        const current = this.getRiskProtectionConfig();
        const saved = this.opts.saveRiskProtectionConfig
          ? await this.opts.saveRiskProtectionConfig({ enabled: true, threshold: current.threshold })
          : { ...current, enabled: true };
        await this.setRiskProtectionConfig(saved);
        applied.push(`Risk Protection: enabled bot-wide (threshold ${saved.threshold})`);
      }

      // 4. Working Hours (bot-wide, host timezone weekday default, live immediately)
      if (shown.has('workingHours') && isToggleChecked(parsed.enableWorkingHours)) {
        const current = this.getWorkingHoursConfig().config;
        const timeZone = !current.enabled && current.timeZone === 'UTC'
          ? resolveHostTimeZone()
          : current.timeZone;
        const nextWh: WorkingHoursConfig = {
          enabled: true,
          timeZone,
          days: current.days.length ? current.days : [1, 2, 3, 4, 5],
          start: current.start || '09:00',
          end: current.end || '18:00',
          allowedPeople: current.allowedPeople,
          allowedBots: current.allowedBots,
        };
        const saved = this.opts.saveWorkingHoursConfig
          ? await this.opts.saveWorkingHoursConfig(nextWh)
          : nextWh;
        this.setWorkingHoursConfig(saved);
        applied.push(`Working Hours: enabled bot-wide (${saved.start}–${saved.end} ${saved.timeZone})`);
      }

      // 5. External AI Credit Limit (bot-wide, live immediately)
      if (shown.has('externalCreditLimit') && chosenCreditLimit && this.opts.users) {
        this.opts.users.creditLimits.setExternal(ownerAadId, chosenCreditLimit);
        applied.push(`External AI Credit Limit: ${Number(chosenCreditLimit).toLocaleString('en-US')} credits / month (bot-wide)`);
      }

      // 6. WorkIQ (M365 access) for this chat/channel
      if (parsed.workiqAccess === 'on' || parsed.workiqAccess === 'off') {
        const currentMcp = latestConv.enabledBuiltinMcp ?? [];
        const wasOn = currentMcp.includes('workiq');
        const wantOn = parsed.workiqAccess === 'on';
        const sandboxActive = resolveSandboxPolicy(this.opts.sandboxOverride, {
          conversationId: actualScopeId,
          scopeId: actualScopeId,
        })?.config.enabled === true;
        if (wantOn && sandboxActive) {
          applied.push('WorkIQ (M365): not enabled (locked off while OS Sandbox is active)');
        } else if (wantOn !== wasOn) {
          const nextMcp = wantOn
            ? [...new Set([...currentMcp, 'workiq'])]
            : currentMcp.filter(id => id !== 'workiq');
          this.opts.conversations.setEnabledBuiltinMcp(actualScopeId, nextMcp.length ? nextMcp : null);
          applied.push(`WorkIQ (M365): ${wantOn ? 'enabled' : 'disabled'} for this ${conversationKind === 'channel' ? 'channel' : 'group chat'}`);
        }
      }

      // 8. Caller Access Mode (bot-wide, live immediately)
      if (parsed.userAccessMode === 'allowlist' && this.opts.users && this.opts.users.getAccessMode() !== 'allowlist') {
        this.opts.users.setAccessMode('allowlist');
        applied.push('Caller Access Mode: switched to Allow list (bot-wide)');
      }

      // 9. Per-space Agent mode override (optional collapsed Advanced section; never mutates bot-wide default)
      if (applyAgentModeChoice !== undefined && applyAgentModeChoice !== latestConv.agentMode) {
        this.opts.conversations.setAgentMode(actualScopeId, applyAgentModeChoice);
        let workerReload: 'reloaded' | 'deferred_busy' | 'not_loaded' | 'failed' = 'not_loaded';
        try {
          workerReload = await this.reloadIdlePersonalWorker(actualScopeId, { preserveMode: false });
        } catch (err) {
          olog.warn('[guardrail-setup] idle scope worker reload failed after applying agentMode', {
            scopeId: actualScopeId,
            err: err instanceof Error ? err.message : String(err),
          });
          workerReload = 'failed';
        }
        const spaceDesc = conversationKind === 'channel' ? 'this channel' : 'this group chat';
        const modeLabel = applyAgentModeChoice === 'autopilot'
          ? 'Autopilot'
          : applyAgentModeChoice === 'interactive'
            ? 'Interactive'
            : 'Inherit bot default';
        const reloadNote = workerReload === 'deferred_busy'
          ? '; reload queued for next idle turn'
          : workerReload === 'failed'
            ? '; reload failed — restart in Console to apply'
            : '';
        applied.push(`Agent mode: ${modeLabel} (${spaceDesc}${reloadNote})`);
      }

      // Persist applied state before any optional outbound intro so failures never roll back
      // saved guardrails and duplicate/retried Apply submissions stay idempotent.
      const nextState: GuardrailReviewCardState = {
        ...cardState,
        decidedAt: nowMs,
        decision: 'applied',
        appliedSummary: applied,
      };
      this.opts.conversations.setGuardrailReviewState(
        actualScopeId,
        'applied',
        serializeGuardrailReviewCardState(nextState),
      );

      if (wantSendIntro && resolvedIntroText !== undefined && cardState.introSentAt === undefined) {
        const introTarget = this.opts.conversations.getEffective(actualScopeId) ?? latestConv;
        if (introTarget.enabled !== 1) {
          applied.push(`Intro message: skipped (${spaceDesc} is disabled)`);
          olog.info('[guardrail-setup] space intro message skipped (conversation disabled)', {
            scopeId: actualScopeId, conversationKind,
          });
        } else {
          const introActivity = buildSpaceIntroActivity({
            text: resolvedIntroText,
            botAppId: expectedBotAppId,
            botDisplayName,
          });
          try {
            const sent = await this.sendViaRelay(introTarget, introActivity);
            if (sent.messageId && !sent.error) {
              nextState.introSentAt = nowMs;
              nextState.introMessageId = sent.messageId;
              applied.push(`Intro message: sent to ${spaceDesc}`);
              olog.info('[guardrail-setup] space intro message sent', {
                scopeId: actualScopeId, conversationKind, messageId: sent.messageId,
              });
            } else {
              const reason = sent.error?.code ?? 'DELIVERY_UNCERTAIN';
              applied.push(`Intro message: failed to send (${reason}) — guardrails were still saved`);
              olog.warn('[guardrail-setup] space intro message send failed; guardrails preserved', {
                scopeId: actualScopeId, conversationKind, errorCode: reason,
              });
            }
          } catch (err) {
            applied.push('Intro message: failed to send (SEND_FAILED) — guardrails were still saved');
            olog.warn('[guardrail-setup] space intro message send threw; guardrails preserved', {
              scopeId: actualScopeId, conversationKind,
              err: err instanceof Error ? err.message : String(err),
            });
          }
        }
        nextState.appliedSummary = applied;
        this.opts.conversations.updateGuardrailReviewCard(
          actualScopeId,
          serializeGuardrailReviewCardState(nextState),
        );
      }

      const resolvedCard = buildGuardrailResolvedCard({
        conversationKind,
        conversationLabel,
        scopeId: actualScopeId,
        decision: 'applied',
        appliedSummary: applied,
        consoleBaseUrl: this.resolveGuardrailConsoleBaseUrl(),
        lang: matchedCard.lang,
      });
      await updateCardsInPlace(resolvedCard);
      olog.info('[guardrail-setup] owner applied guardrails and unlocked conversation', {
        scopeId: actualScopeId, appliedCount: applied.length,
      });
      return { ok: true, decision: 'applied', applied };
    });
  }

  private nativeCardTracker(): NativeSubAgentCardTracker {
    if (!this._nativeCardTracker) {
      this._nativeCardTracker = new NativeSubAgentCardTracker({
        relay: this.progressOutput,
        publicRelay: this.publicProgressOutput,
        visibility: (setting, conversationId) => this.getProgressVisibility(setting, conversationId),
        conversations: this.opts.conversations,
        botMessages: this.opts.botMessages,
        events: this.opts.events,
        cardTarget: (conversationId) => this.cardTarget({ conversationId, callId: null }),
        shouldTrack: (conversationId) => {
          const conv = this.opts.conversations.getEffective(conversationId);
          if (!conv || conv.enabled !== 1) return false;
          return this.getCopilotSubagentTrackerMode() === 'on';
        },
        onEventAppended: (conversationId, row) => this.opts.onEventAppended?.(conversationId, row),
      });
    }
    return this._nativeCardTracker;
  }
  private get progressOutput() {
    return ownerOnlyTrackerRelay(() => {
      if (!this.opts.relay) throw new Error('Private progress transport is unavailable.');
      return this.opts.relay;
    }, this.opts.conversations, this.opts.ownerAadId);
  }
  private holdWorkingHoursCard(
    op: 'send' | 'update',
    input: { conversationId: string; messageId?: string; [k: string]: unknown },
  ): boolean {
    if (!this.opts.workingHoursQueue) return false;
    const conv = this.opts.conversations.get(input.conversationId);
    const actor = this.activeTurnActorForConversation(input.conversationId);
    if (!conv || !actor || !this.shouldHoldOutboundForWorkingHours(conv, conv, actor)) return false;
    const senderKey = workingHoursSenderKey({
      source: actor.source ?? 'teams',
      tenantId: conv.tenantId ?? this.opts.tenantId,
      actorAadId: actor.actorAadId,
      actorBotId: actor.actorBotId,
      conversationId: conv.id,
    });
    this.opts.workingHoursQueue.enqueue({
      idempotencyKey: buildWorkingHoursIdempotencyKey({
        targetBotId: this.opts.botAppId ?? 'local',
        sourceType: 'card',
        conversationId: conv.id,
        senderKey,
        messageId: op === 'update' ? `update:${input.messageId ?? 'unknown'}:${randomUUID()}` : `send:${randomUUID()}`,
      }),
      direction: 'outbound',
      sourceType: 'card',
      conversationId: conv.id,
      senderKey,
      payload: { op, input },
      nowMs: this.nowWorkingHoursMs(),
    });
    olog.info('working_hours.outbound_card_held', { conversationId: conv.id, op, messageId: input.messageId ?? null });
    return true;
  }

  private get publicProgressOutput() {
    const base = publicTrackerRelay(() => {
      if (!this.opts.relay) throw new Error('Public progress transport is unavailable.');
      return this.opts.relay;
    }, this.opts.conversations, this.opts.ownerAadId);
    const heldError = { error: { code: 'WORKING_HOURS_HELD', message: 'Held until the next working-hours window.' } };
    return {
      ...base,
      sendActivity: async (input: Parameters<typeof base.sendActivity>[0]) =>
        this.holdWorkingHoursCard('send', input) ? heldError : base.sendActivity(input),
      updateActivity: async (input: Parameters<typeof base.updateActivity>[0]) =>
        this.holdWorkingHoursCard('update', input) ? heldError : base.updateActivity(input),
    };
  }

  private mainTurnTitle(conversationId: string, meta?: TurnMeta): string | undefined {
    if (!meta || this.getProgressVisibility('main-agent-tracker', conversationId) !== 'owner') return;
    if (meta.source === 'schedule') {
      return meta.scheduleId ? this.opts.schedules.get(meta.scheduleId)?.displayName ?? undefined : undefined;
    }
    if (!meta.originEventId || (meta.source !== 'teams' && meta.source !== 'web-ui' && meta.source !== 'bot')) return;
    const origin = this.opts.events.get(meta.originEventId);
    if (origin?.conversationId === conversationId && origin.kind === 'message') {
      return formatMainAgentTaskTitle(origin.text);
    }
  }

  /** Reconcile persisted main-agent task cards still marked running after a restart or disconnect. */
  async reconcileMainAgentCards(): Promise<number> {
    if (this.closed || !this.opts.relay) return 0;
    try { return await this.nativeCardTracker().reconcileRunningMainCards(); }
    catch (err) {
      olog.warn('main card reconcile failed', { err: (err as Error).message });
      return 0;
    }
  }

  reconcileWorkingHoursOnBoot(): number {
    if (!this.opts.workingHoursQueue) return 0;
    const flagged = this.opts.workingHoursQueue.reconcileInterruptedOnBoot(this.nowWorkingHoursMs());
    if (flagged > 0) {
      olog.warn('working_hours.interrupted_items_flagged_for_owner', { count: flagged });
    }
    return flagged;
  }

  async processWorkingHoursBatch(batch: ClaimedWorkingHoursBatch): Promise<'done' | 'requeued'> {
    const resolved = this.getWorkingHoursConfig();
    const nowMs = this.nowWorkingHoursMs();
    if (!isWithinWorkingHours(resolved, nowMs)) {
      return 'requeued';
    }
    if (batch.direction === 'outbound') {
      const row = batch.rows[0]!;
      const payload = JSON.parse(row.payloadJson) as Record<string, unknown>;
      if (row.sourceType === 'reply') {
        const deliveryConvId = String(payload.deliveryConvId ?? row.conversationId);
        const logicalConvId = String(payload.logicalConvId ?? row.conversationId);
        const deliveryConv = this.opts.conversations.getEffective(deliveryConvId)
          ?? this.opts.conversations.getEffective(logicalConvId);
        if (!deliveryConv || deliveryConv.enabled === 0) return 'done';
        const activity = payload.activity as Record<string, unknown>;
        const eventId = typeof payload.eventId === 'string' ? payload.eventId : undefined;
        const reviewSource = typeof payload.reviewSource === 'string' ? payload.reviewSource : undefined;
        const outputModelId = typeof payload.outputModelId === 'string' ? payload.outputModelId : undefined;
        const creditIdentityId = typeof payload.creditIdentityId === 'string' ? payload.creditIdentityId : undefined;
        const ref = typeof payload.ref === 'string' ? payload.ref : null;
        const text = typeof payload.text === 'string' ? payload.text : '';
        const sessionMessageOperation = payload.sessionMessageOperation as SessionMessageHostOperation | undefined;
        const res = await this.sendViaRelay(deliveryConv, activity, eventId, reviewSource, outputModelId, creditIdentityId, undefined,
          sessionMessageOperation ? { sessionMessageOperation } : undefined);
        if (res.error) {
          throw new Error(`Working-hours outbound reply failed (${res.error.code}): ${res.error.message}`);
        }
        if (res.messageId && eventId) {
          const isChannelRootSend = deliveryConv.kind === 'channel' && !isChannelThread(deliveryConv.id);
          const recordConvId = isChannelRootSend ? `${deliveryConv.id};messageid=${res.messageId}` : deliveryConv.id;
          if (isChannelRootSend) {
            this.opts.conversations.upsertOnActivity({
              id: recordConvId,
              kind: 'channel',
              serviceUrl: deliveryConv.serviceUrl,
              tenantId: deliveryConv.tenantId ?? undefined,
              displayNameHint: threadTopicSnippet(text) ?? 'New post',
            });
          }
          try {
            this.opts.botMessages.record({
              messageId: res.messageId,
              conversationId: recordConvId,
              replyEventId: eventId,
              text,
              ref,
            });
          } catch { /* ignore */ }
        }
        return 'done';
      }
      if (row.sourceType === 'edit') {
        const deliveryConvId = String(payload.deliveryConvId ?? row.conversationId);
        const logicalConvId = String(payload.logicalConvId ?? row.conversationId);
        const deliveryConv = this.opts.conversations.getEffective(deliveryConvId)
          ?? this.opts.conversations.getEffective(logicalConvId);
        if (!deliveryConv || deliveryConv.enabled === 0) return 'done';
        const messageId = String(payload.messageId ?? '');
        const activity = payload.activity as Record<string, unknown>;
        const newText = typeof payload.newText === 'string' ? payload.newText : '';
        const outputModelId = typeof payload.outputModelId === 'string' ? payload.outputModelId : undefined;
        const creditIdentityId = typeof payload.creditIdentityId === 'string' ? payload.creditIdentityId : undefined;
        const res = await this.editViaRelay(deliveryConv, messageId, activity, logicalConvId, outputModelId, creditIdentityId);
        if (res.error) {
          throw new Error(`Working-hours outbound edit failed (${res.error.code}): ${res.error.message}`);
        }
        this.opts.botMessages.recordEdit(messageId, newText);
        return 'done';
      }
      if (row.sourceType === 'card') {
        const op = payload.op === 'update' ? 'update' : 'send';
        const input = payload.input as { conversationId: string; messageId?: string; [k: string]: unknown };
        const conv = this.opts.conversations.getEffective(input.conversationId);
        if (!conv || conv.enabled === 0) return 'done';
        const relay = publicTrackerRelay(() => {
          if (!this.opts.relay) throw new Error('Public progress transport is unavailable.');
          return this.opts.relay;
        }, this.opts.conversations, this.opts.ownerAadId);
        const res = op === 'update'
          ? await relay.updateActivity(input as Parameters<typeof relay.updateActivity>[0])
          : await relay.sendActivity(input as Parameters<typeof relay.sendActivity>[0]);
        if (res.error) {
          throw new Error(`Working-hours outbound card ${op} failed (${res.error.code}): ${res.error.message}`);
        }
        return 'done';
      }
      if (row.sourceType === 'peer_task_result') {
        const taskId = String(payload.taskId ?? '');
        const state = payload.state === 'completed' ? 'completed' : 'failed';
        const text = typeof payload.text === 'string' ? payload.text : undefined;
        const update = await this.peerRelay.updatePeerTask({
          taskId,
          sequence: 2,
          state,
          ...(text ? { text } : {}),
        });
        if (!update.ok) {
          throw new Error(`Working-hours peer task result failed (${update.error?.code ?? 'UNKNOWN'}): ${update.error?.message ?? 'update failed'}`);
        }
        return 'done';
      }
      return 'done';
    }

    if (batch.rows.length === 1 && batch.rows[0]!.sourceType === 'peer_task') {
      const arrivalNotice = formatWorkingHoursArrivalNotice({
        oldestCreatedAtMs: batch.rows[0]!.createdAt,
        nowMs,
        timeZone: resolved.config.timeZone,
        itemCount: 1,
        droppedCount: batch.droppedCount,
      });
      const parsed = JSON.parse(batch.rows[0]!.payloadJson) as { task: PeerTaskEvent; alreadyWorking?: boolean };
      const prior = this.opts.events.get(parsed.task.taskId);
      const drainId = `whq-drain:${batch.rows[0]!.id}`;
      await this.handlePeerTaskAdmitted(parsed.task, {
        workingHoursDrained: true,
        workingHoursArrivalNotice: arrivalNotice,
        ...(prior?.deliveryStatus === 'canceled' ? { drainActivityId: drainId } : {}),
        ...(parsed.alreadyWorking ? { skipWorkingUpdate: true } : {}),
      });
      return 'done';
    }

    type QueuedItem =
      | { kind: 'teams'; row: WorkingHoursQueueRow; createdAt: number; event: InboundEvent }
      | { kind: 'peer_message'; row: WorkingHoursQueueRow; createdAt: number; message: PeerMessageEvent };

    const items: QueuedItem[] = [];
    for (const row of batch.rows) {
      const parsed = JSON.parse(row.payloadJson) as { event?: InboundEvent; message?: PeerMessageEvent };
      if (row.sourceType === 'peer_message' && parsed.message) {
        items.push({ kind: 'peer_message', row, createdAt: row.createdAt, message: parsed.message });
      } else if (parsed.event) {
        items.push({ kind: 'teams', row, createdAt: row.createdAt, event: parsed.event });
      }
    }
    if (items.length === 0) return 'done';

    // Re-evaluate blocklist/access for every item in the group before running
    // the model so a sender blocked while held is still denied.
    const allowedItems: QueuedItem[] = [];
    for (const item of items) {
      if (!this.opts.users) {
        allowedItems.push(item);
        continue;
      }
      const riskAccess = item.kind === 'peer_message'
        ? evaluateUserRiskAccess({
            config: this.getRiskProtectionConfig(),
            users: this.opts.users,
            ownerAadId: this.opts.ownerAadId,
            actor: {
              name: this.opts.members?.getByMri(item.message.conversationId, `28:${item.message.senderBotId}`)?.displayName
                ?? `Peer Twin ${item.message.senderBotId.slice(0, 8)}`,
              botId: item.message.senderBotId,
              botOwnerOid: item.message.senderOwnerOid,
            },
            source: 'bot',
            addressed: true,
          })
        : evaluateUserRiskAccess({
            config: this.getRiskProtectionConfig(),
            users: this.opts.users,
            ownerAadId: this.opts.ownerAadId,
            actor: {
              aadId: item.event.actorAadId,
              name: item.event.actorName,
              botId: item.event.actorBotId,
              botOwnerOid: item.event.actorBotOwnerOid,
            },
            source: item.event.provenanceSource,
            addressed: true,
          });
      if (!riskAccess.blocked) {
        allowedItems.push(item);
      } else {
        olog.info('working_hours.queued_item_denied_on_drain', {
          conversationId: batch.conversationId,
          kind: item.kind,
          reason: riskAccess.reason ?? 'blocked',
        });
      }
    }
    if (allowedItems.length === 0) return 'done';

    // Defense-in-depth: even if a batch arrives with mixed senders,
    // provenances, or sponsorship targets, partition into contiguous runs that
    // share the exact same caller identity and provenance before dispatching.
    const dispatchGroupKey = (item: QueuedItem): string => {
      if (item.row.senderKey.startsWith('unknown:')) return `single:${item.row.id}`;
      if (item.kind === 'peer_message') {
        const botId = item.message.senderBotId?.trim().toLowerCase();
        if (!botId) return `single:${item.row.id}`;
        return [
          'peer_message',
          item.row.senderKey,
          botId,
          item.message.senderOwnerOid?.trim().toLowerCase() ?? '',
          item.message.replyTo?.trim() ?? '',
        ].join('|');
      }
      const aadId = item.event.actorAadId?.trim().toLowerCase() ?? '';
      const botId = item.event.actorBotId?.trim().toLowerCase() ?? '';
      if (!aadId && !botId) return `single:${item.row.id}`;
      return [
        'teams',
        item.row.senderKey,
        item.event.provenanceSource,
        item.event.eventSource,
        item.event.executionSource ?? '',
        item.event.actorRiskSource ?? '',
        item.event.tenantId?.trim().toLowerCase() ?? '',
        aadId,
        botId,
        item.event.actorBotOwnerOid?.trim().toLowerCase() ?? '',
        item.event.personalHandoffId ?? '',
      ].join('|');
    };

    const groups: QueuedItem[][] = [];
    let currentKey: string | null = null;
    for (const item of allowedItems) {
      const key = dispatchGroupKey(item);
      if (groups.length === 0 || key !== currentKey) {
        groups.push([item]);
        currentKey = key;
      } else {
        groups[groups.length - 1]!.push(item);
      }
    }

    const conv = this.opts.conversations.get(batch.conversationId);
    for (let groupIdx = 0; groupIdx < groups.length; groupIdx++) {
      const group = groups[groupIdx]!;
      const arrivalNotice = formatWorkingHoursArrivalNotice({
        oldestCreatedAtMs: group[0]!.createdAt,
        nowMs,
        timeZone: resolved.config.timeZone,
        itemCount: group.length,
        droppedCount: groupIdx === 0 ? batch.droppedCount : 0,
      });

      if (group.length === 1) {
        const only = group[0]!;
        const drainId = `whq-drain:${only.row.id}`;
        if (only.kind === 'peer_message') {
          const msg = only.message;
          const prior = this.opts.events.get(msg.messageId);
          await this.handlePeerMessageValidated(msg, {
            peerMessageId: msg.messageId,
            requestId: msg.requestId ?? msg.messageId,
            correlationId: msg.contextId,
            replyTo: msg.replyTo,
            conversationId: msg.conversationId,
            senderBotId: msg.senderBotId,
            targetBotId: msg.targetBotId,
          }, {
            workingHoursDrained: true,
            workingHoursArrivalNotice: arrivalNotice,
            ...(prior?.deliveryStatus === 'canceled' ? { drainActivityId: drainId } : {}),
          });
          continue;
        }
        const origId = only.event.activityId;
        const activityId = origId && this.opts.events.get(origId) ? drainId : origId;
        await this.handle({
          ...only.event,
          activityId,
          text: `[Working-hours queue note: ${arrivalNotice}]\n\n${only.event.text}`,
          workingHoursDrained: true,
          workingHoursArrivalNotice: arrivalNotice,
        });
        continue;
      }

      // Multiple consecutive queued items from the SAME sender & provenance:
      // enter ONE processing pass in strict chronological order (no semantic merging).
      const sections = group.map((item, idx) => {
        const clock = formatClockInTimeZone(item.createdAt, resolved.config.timeZone);
        const ageDays = Math.floor(Math.max(0, nowMs - item.createdAt) / 86_400_000);
        const ageLabel = ageDays >= 1 ? `, ${ageDays} ${ageDays === 1 ? 'day' : 'days'} old` : '';
        if (item.kind === 'peer_message') {
          const name = this.opts.members?.getByMri(item.message.conversationId, `28:${item.message.senderBotId}`)?.displayName
            ?? `Peer Twin ${item.message.senderBotId.slice(0, 8)}`;
          return `[Queued message ${idx + 1}/${group.length} — arrived ${clock}${ageLabel}, from ${name}]\n${item.message.text}`;
        }
        const name = item.event.actorName ?? 'User';
        return `[Queued message ${idx + 1}/${group.length} — arrived ${clock}${ageLabel}, from ${name}]\n${item.event.text}`;
      });
      const last = group[group.length - 1]!;
      const images = group.flatMap(item => item.kind === 'teams' ? (item.event.images ?? []) : []);
      const combinedText = [
        `[Working-hours queue note: ${arrivalNotice}]`,
        'The following messages arrived while outside working hours and are delivered together in chronological order:',
        '',
        ...sections,
      ].join('\n\n');

      if (last.kind === 'peer_message') {
        const msg = last.message;
        const prior = this.opts.events.get(msg.messageId);
        await this.handlePeerMessageValidated(
          { ...msg, text: combinedText },
          {
            peerMessageId: msg.messageId,
            requestId: msg.requestId ?? msg.messageId,
            correlationId: msg.contextId,
            replyTo: msg.replyTo,
            conversationId: msg.conversationId,
            senderBotId: msg.senderBotId,
            targetBotId: msg.targetBotId,
          },
          {
            workingHoursDrained: true,
            workingHoursArrivalNotice: arrivalNotice,
            ...(prior?.deliveryStatus === 'canceled' ? { drainActivityId: `whq-batch:${group[0]!.row.id}` } : {}),
          },
        );
        continue;
      }
      await this.handle({
        ...last.event,
        conversationId: batch.conversationId,
        serviceUrl: last.event.serviceUrl || conv?.serviceUrl || '',
        tenantId: last.event.tenantId ?? conv?.tenantId ?? undefined,
        text: combinedText,
        images: images.length > 0 ? images : undefined,
        activityId: `whq-batch:${group[0]!.row.id}`,
        workingHoursDrained: true,
        workingHoursArrivalNotice: arrivalNotice,
      });
    }
    return 'done';
  }

  constructor(private readonly opts: OrchestratorOptions) {
    this.log = opts.log ?? ((line) => console.log(line));
    this.turnStallNotices = new TurnStallNoticeTracker({
      onNotice: notice => this.deliverTurnStallNotice(notice),
      ...(opts.turnStallCompactionDelayMs !== undefined ? { compactionDelayMs: opts.turnStallCompactionDelayMs } : {}),
    });
    this.threadRouteStores = {
      conversations: opts.conversations,
      occurrences: opts.schedules,
    };
    this.queuedReactions = new QueuedReactionTracker({
      limiter: opts.reactionLimiter ?? defaultReactionLimiter,
      log: (msg, meta) => olog.info(msg, meta ?? {}),
    });
    this.peerV2 = new TwinPeerV2({
      enabled: opts.twinPeerV2Enabled === true,
      peerNetworkEnabled: () => this.getTwinPeerNetworkEnabled(),
      botAppId: opts.botAppId,
      conversations: opts.conversations,
      sessions: opts.sessions,
      currentActor: id => this.workers.get(id)?.worker.currentSingleOriginActor(),
      notifyCreationFailure: (id, message, context) => {
        const worker = this.workers.get(id)?.worker;
        if (!worker) throw new Error('The collaboration source worker is unavailable');
        const actor = context.actor;
        const original = actor?.turnId ? this.opts.events.get(actor.turnId) : undefined;
        const inherited = original?.conversationId === id ? JSON.parse(original.rawJson).event?.executionSource : undefined;
        let executionSource: string | undefined;
        if (actor?.aadId || actor?.botId) {
          executionSource = actor.source === 'system'
            ? typeof inherited === 'string' && inherited !== 'system' ? inherited : undefined
            : actor.source;
        }
        const meta: TurnMeta = {
          source: 'system', scenario: PEER_CREATION_FAILURE_SCENARIO, executionSource,
          actorAadId: actor?.aadId, actorBotId: actor?.botId, actorBotOwnerOid: actor?.botOwnerOid,
          actorMri: actor?.mri, actorName: actor?.name,
          creditIdentityId: actor?.botId ? botUserId(actor.botId) : actor?.aadId ?? null,
        };
        const { source, ...metadata } = meta;
        const stale = context.reasonCode === 'CANCELLED' || worker.currentSessionId() !== context.parentSessionId;
        const row = this.opts.events.append({
          conversationId: id, source: 'system', actorKind: 'system', actorName: 'Twin Peer',
          kind: 'message', text: message, fedToModel: stale ? 0 : 1, deliveryStatus: stale ? 'canceled' : 'received',
          raw: { event: { ...metadata, provenanceSource: source },
            peerCreationFailure: { parentSessionId: context.parentSessionId, reasonCode: context.reasonCode,
              sourceEventId: actor?.turnId } },
        });
        try { this.opts.onEventAppended?.(id, row); }
        catch (error) { olog.warn('collaboration.failure_feedback_observer_failed', {
          conversationId: id, eventId: row.id, error: error instanceof Error ? error.stack : String(error),
        }); }
        olog.info('collaboration.failure_feedback_recorded', {
          conversationId: id, eventId: row.id, parentSessionId: context.parentSessionId,
          reasonCode: context.reasonCode, queued: !stale, hasCaller: !!executionSource,
        });
        if (stale) return;
        this.opts.pendingEvents.enqueue(row.id, id);
        worker.pushUserTurn(message, { ...meta, originEventId: row.id });
      },
      listPeers: id => this.peerRelay.listPeers(id),
      createThread: (parent, title, peerId, peerName, creator) =>
        this.createCollaborationThread(parent, title, peerId, peerName, creator),
      createWorker: (thread, request) => this.getOrCreateWorker(thread, {
        lifecycleLockHeld: true, managedCreation: request,
      }),
      discardWorker: async (id, worker) => {
        const entry = this.workers.get(id);
        if (entry?.worker === worker) this.detachWorker(id, entry);
        await worker.shutdownAndWait();
      },
      beginCollaborationOp: id => this.beginPeerCollaborationOp(id),
    });
    const orchestrator = this;
    this.ownerPersonalSetup = new OwnerPersonalSetupCoordinator({
      get ownerAadId() { return orchestrator.opts.ownerAadId; },
      get botAppId() { return orchestrator.opts.botAppId; },
      get tenantId() { return orchestrator.opts.tenantId; },
      get defaultCopilotConnectorsEnabled() { return orchestrator.opts.ownerPersonalSetupDefaultConnectorsEnabled; },
      get conversations() { return orchestrator.opts.conversations; },
      get relay() { return orchestrator.opts.relay; },
      isConfigDiscoveryEnabled: () => this.isDefaultMainConfigDiscoveryEnabled(),
      isSandboxActive: scopeId => resolveSandboxPolicy(this.opts.sandboxOverride, { conversationId: scopeId, scopeId })?.config.enabled === true,
      getDefaultAgentMode: () => this.getDefaultMainAgentMode(),
      resolveConsoleBaseUrl: () => this.opts.runtimeUrls?.localConsoleUrl?.trim() || this.resolveGuardrailConsoleBaseUrl(),
      reloadIdlePersonalWorker: (scopeId, _deliveryId, reloadOpts) => this.reloadIdlePersonalWorker(scopeId, reloadOpts),
      nowMs: () => this.opts.ownerPersonalSetupNow?.() ?? Date.now(),
    });
  }

  notifyOwnerPersonalSetupOnEnabled(
    conversationId: string,
    trigger: OwnerPersonalSetupTrigger = 'bot_added',
  ): Promise<OwnerPersonalSetupPromptResult> {
    return this.ownerPersonalSetup.maybePrompt(conversationId, trigger);
  }

  handleOwnerPersonalSetupCardAction(input: OwnerPersonalSetupActionInput): Promise<OwnerPersonalSetupActionResult> {
    return this.ownerPersonalSetup.handleAction(input);
  }

  waitForOwnerPersonalSetupIdle(conversationId: string): Promise<void> {
    const scopeId = this.opts.conversations.configScopeId(conversationId);
    return this.ownerPersonalSetup.waitForScopeIdle(scopeId);
  }

  private isDefaultMainConfigDiscoveryEnabled(): boolean {
    try {
      const def = loadEffectiveMainAgent('default', this.opts.mainOverrides?.getEffective('default'));
      return def.frontmatter.enableConfigDiscovery === true;
    } catch {
      return false;
    }
  }

  private getDefaultMainAgentMode(): string | undefined {
    try {
      const def = loadEffectiveMainAgent('default', this.opts.mainOverrides?.getEffective('default'));
      return def.frontmatter.agentMode ?? 'interactive';
    } catch {
      return 'interactive';
    }
  }

  private isWorkerBusyForPersonalSetupReload(conversationId: string, entry: WorkerEntry): boolean {
    if (this.opts.pendingEvents.depth(conversationId) > 0) return true;
    if (this.typingPulsers.has(conversationId)) return true;
    if (entry.worker.isBusy()) return true;
    if (entry.worker.hasPendingSessionInitialization?.()) return true;
    if (entry.worker.hasIsolatedSessionInitialization?.()) return true;
    // `agent-mode-overridden` persists across idle after `/autopilot` or `/plan`;
    // treat it as refreshable at a safe idle boundary while preserving the mode.
    const syncBlock = typeof entry.worker.syncEvictionBlockReason === 'function'
      ? entry.worker.syncEvictionBlockReason()
      : null;
    if (syncBlock !== null && syncBlock !== 'agent-mode-overridden') {
      return true;
    }
    return false;
  }

  private async detachPersonalSetupWorker(
    conversationId: string,
    entry: WorkerEntry,
    preserveMode: boolean,
  ): Promise<void> {
    const modeOverride = preserveMode ? entry.worker.currentAgentModeOverride?.() : undefined;
    await this.drainAndDetachWorker(conversationId, entry);
    if (preserveMode && modeOverride) {
      this.preservedPersonalSetupModeOverrides.set(conversationId, modeOverride);
    } else {
      this.preservedPersonalSetupModeOverrides.delete(conversationId);
    }
  }

  private queueDeferredPersonalSetupReload(conversationId: string, preserveMode: boolean): void {
    const existing = this.deferredPersonalSetupReloadWorkers.get(conversationId);
    this.deferredPersonalSetupReloadWorkers.set(conversationId, {
      preserveMode: (existing?.preserveMode ?? true) && preserveMode,
    });
  }

  private async reloadIdleScopeWorkersDetailed(
    scopeId: string,
    opts?: { preserveMode?: boolean },
  ): Promise<{ reloaded: number; deferredBusy: number; matched: number }> {
    const preserveMode = opts?.preserveMode !== false;
    if (!preserveMode) {
      for (const convId of this.preservedPersonalSetupModeOverrides.keys()) {
        if (!isPersonalTaskConversationId(convId) && this.opts.conversations.configScopeId(convId) === scopeId) {
          this.preservedPersonalSetupModeOverrides.delete(convId);
        }
      }
    }
    const matchingIds: string[] = [];
    for (const [convId] of this.workers.entries()) {
      if (!isPersonalTaskConversationId(convId) && this.opts.conversations.configScopeId(convId) === scopeId) {
        matchingIds.push(convId);
      }
    }
    if (matchingIds.length === 0) return { reloaded: 0, deferredBusy: 0, matched: 0 };

    let reloadedCount = 0;
    let deferredCount = 0;
    for (const convId of matchingIds) {
      const initialEntry = this.workers.get(convId);
      if (!initialEntry) continue;
      if (this.lifecycle.isLocked(convId) || this.isWorkerBusyForPersonalSetupReload(convId, initialEntry)) {
        this.queueDeferredPersonalSetupReload(convId, preserveMode);
        deferredCount += 1;
        continue;
      }
      try {
        const outcome = await this.lifecycle.runExclusive(convId, () => this.busyError(), async () => {
          const entry = this.workers.get(convId);
          if (!entry) return 'not_loaded' as const;
          if (this.isWorkerBusyForPersonalSetupReload(convId, entry)) {
            this.queueDeferredPersonalSetupReload(convId, preserveMode);
            return 'deferred_busy' as const;
          }
          const effectivePreserve = (this.deferredPersonalSetupReloadWorkers.get(convId)?.preserveMode ?? true) && preserveMode;
          await this.detachPersonalSetupWorker(convId, entry, effectivePreserve);
          this.deferredPersonalSetupReloadWorkers.delete(convId);
          return 'reloaded' as const;
        });
        if (outcome === 'reloaded') reloadedCount += 1;
        else if (outcome === 'deferred_busy') deferredCount += 1;
      } catch (err) {
        if (err instanceof ConversationLifecycleError && err.code === 'CONVERSATION_BUSY') {
          this.queueDeferredPersonalSetupReload(convId, preserveMode);
          deferredCount += 1;
        } else {
          olog.warn('idle setup worker reload failed; queuing deferred reload if still attached', {
            scopeId,
            conversationId: convId,
            err: err instanceof Error ? err.message : String(err),
          });
          if (this.workers.has(convId)) {
            this.queueDeferredPersonalSetupReload(convId, preserveMode);
            deferredCount += 1;
          } else {
            this.deferredPersonalSetupReloadWorkers.delete(convId);
            reloadedCount += 1;
          }
        }
      }
    }
    return { reloaded: reloadedCount, deferredBusy: deferredCount, matched: matchingIds.length };
  }

  private async reloadIdlePersonalWorker(
    scopeId: string,
    opts?: { preserveMode?: boolean },
  ): Promise<'reloaded' | 'deferred_busy' | 'not_loaded'> {
    const res = await this.reloadIdleScopeWorkersDetailed(scopeId, opts);
    if (res.matched === 0) return 'not_loaded';
    if (res.deferredBusy > 0) return 'deferred_busy';
    return res.reloaded > 0 ? 'reloaded' : 'not_loaded';
  }

  loadedWorkerIds(): string[] {
    return [...this.workers.keys()];
  }

  /** Returns true if any conversation has an active turn, lifecycle lock, or queued pending event. */
  hasBusyOrQueuedWorkers(opts?: { ignoreGlobalLock?: boolean }): boolean {
    if (this.opts.pendingEvents.listGroupedByConversation().size > 0) return true;
    if (this.typingPulsers.size > 0) return true;
    const ignoreGlobalLock = opts?.ignoreGlobalLock === true;
    for (const [convId, entry] of this.workers.entries()) {
      if ((!ignoreGlobalLock && this.lifecycle.isLocked(convId)) || this.isWorkerBusyForPersonalSetupReload(convId, entry)) {
        return true;
      }
    }
    return false;
  }

  /**
   * Reserve the global lifecycle admission boundary before any preset write when
   * enabling external tool permissions from off, verifying inside the lock that
   * no turn is active or queued so concurrent deliveries wait safely instead of
   * racing into `suspendWorkersForRestart`.
   */
  async runWhileIdleForToolGate<T>(
    action: () => Promise<T>,
    onBusy: () => Error,
  ): Promise<T> {
    try {
      return await this.withRuntimeRestart(async () => {
        if (this.hasBusyOrQueuedWorkers({ ignoreGlobalLock: true })) {
          throw onBusy();
        }
        return action();
      });
    } catch (err) {
      if (err instanceof ConversationLifecycleError && err.code === 'CONVERSATION_BUSY') {
        throw onBusy();
      }
      throw err;
    }
  }

  setSandboxOverride(sandbox: SandboxOverride | undefined): void {
    this.opts.sandboxOverride = sandbox;
  }

  getSandboxOverride(): SandboxOverride | undefined {
    return this.opts.sandboxOverride;
  }

  /** Detach all loaded idle workers while already holding the global maintenance lock. */
  async detachIdleWorkersUnderGlobalLock(): Promise<{ reloaded: number }> {
    this.lifecycle.assertAllLocked();
    let reloaded = 0;
    for (const [convId, entry] of [...this.workers.entries()]) {
      try {
        await this.drainAndDetachWorker(convId, entry, { allowRpcTimeout: true });
      } catch (err) {
        olog.warn('idle worker detach encountered disconnect error; continuing reload', {
          conversationId: convId,
          err: err instanceof Error ? err.message : String(err),
        });
        if (this.workers.get(convId) === entry) this.detachWorker(convId, entry);
      }
      reloaded += 1;
    }
    return { reloaded };
  }

  /** Reload all currently idle loaded workers without interrupting busy turns. */
  async reloadIdleWorkers(opts?: {
    scopeIds?: readonly string[];
    preserveMode?: boolean;
  }): Promise<{ reloaded: number; deferredBusy: number }> {
    const scopeFilter = opts?.scopeIds ? new Set(opts.scopeIds) : null;
    const preserveMode = opts?.preserveMode !== false;
    const targetScopes = new Set<string>();
    for (const convId of this.workers.keys()) {
      if (isPersonalTaskConversationId(convId)) continue;
      const scopeId = this.opts.conversations.configScopeId(convId);
      if (!scopeFilter || scopeFilter.has(scopeId)) {
        targetScopes.add(scopeId);
      }
    }
    let reloaded = 0;
    let deferredBusy = 0;
    for (const scopeId of targetScopes) {
      const outcome = await this.reloadIdleScopeWorkersDetailed(scopeId, { preserveMode });
      reloaded += outcome.reloaded;
      deferredBusy += outcome.deferredBusy;
    }
    return { reloaded, deferredBusy };
  }

  private async flushDeferredPersonalSetupReload(conversationId: string): Promise<void> {
    if (!this.deferredPersonalSetupReloadWorkers?.has(conversationId)) return;
    const initialEntry = this.workers.get(conversationId);
    if (!initialEntry) {
      this.deferredPersonalSetupReloadWorkers.delete(conversationId);
      return;
    }
    if (this.lifecycle.isLocked(conversationId) || this.isWorkerBusyForPersonalSetupReload(conversationId, initialEntry)) {
      return;
    }
    try {
      await this.lifecycle.runExclusive(conversationId, () => this.busyError(), async () => {
        const deferred = this.deferredPersonalSetupReloadWorkers.get(conversationId);
        if (!deferred) return;
        const entry = this.workers.get(conversationId);
        if (!entry) {
          this.deferredPersonalSetupReloadWorkers.delete(conversationId);
          return;
        }
        if (this.isWorkerBusyForPersonalSetupReload(conversationId, entry)) return;
        await this.detachPersonalSetupWorker(conversationId, entry, deferred.preserveMode);
        this.deferredPersonalSetupReloadWorkers.delete(conversationId);
      });
    } catch (err) {
      if (!(err instanceof ConversationLifecycleError && err.code === 'CONVERSATION_BUSY')) {
        olog.warn('deferred setup worker reload failed', {
          conversationId,
          err: err instanceof Error ? err.message : String(err),
        });
      }
    }
  }

  getRiskProtectionConfig(): RiskProtectionConfig {
    return { ...(this.opts.riskProtection ?? DEFAULT_RISK_PROTECTION) };
  }

  async setRiskProtectionConfig(config: RiskProtectionConfig): Promise<{ restartedWorkers: number }> {
    const current = this.opts.riskProtection ?? { ...DEFAULT_RISK_PROTECTION };
    const enabledChanged = current.enabled !== config.enabled;
    current.enabled = config.enabled;
    current.threshold = config.threshold;
    this.opts.riskProtection = current;
    const active = enabledChanged ? [...this.workers.entries()] : [];
    await Promise.all(active.map(async ([conversationId, entry]) => {
      await this.lifecycle.wait(conversationId);
      await this.lifecycle.runExclusive(
        conversationId,
        () => this.busyError('Conversation session maintenance blocked the risk-protection update.'),
        async () => {
          if (this.workers.get(conversationId) !== entry) return;
          await this.drainAndDetachWorker(conversationId, entry);
        },
      );
    }));
    const restartedWorkers = active.length;
    olog.info('risk-protection config set', {
      enabled: current.enabled,
      threshold: current.threshold,
      restartedWorkers,
    });
    return { restartedWorkers };
  }

  getConversationContext(conversationId: string) {
    const conv = this.opts.conversations.getEffective(conversationId);
    if (!conv) return undefined;
    const channelThreadId = resolveThreadRoute({ conversationId }, this.threadRouteStores).teamsThreadId;
    const personalThreadId = conv.kind === 'personal' ? this.deliveryConversation(conv).id : null;
    return currentConversationContext(conv, {
      botAppId: this.opts.botAppId,
      runtimeUrls: this.opts.runtimeUrls,
      teamsThreadId: channelThreadId ?? personalThreadId,
      localHistory: this.getLocalHistoryEnabled() ? this.opts.localHistory?.context(conv.id) : undefined,
    });
  }

  private peerDirectoryId(conversationId: string, conv?: Pick<ConversationRow, 'id' | 'chatParentId'> | null): string {
    const row = conv ?? this.opts.conversations?.get?.(conversationId);
    return peerDirectoryConversationId(row?.id ?? conversationId, row?.chatParentId);
  }

  /** Cached peer targets for the bot-only directory tool. */
  getMentionTargets(conversationId: string) {
    const directoryId = this.peerDirectoryId(conversationId);
    const members = this.opts.members?.listForConversation(directoryId) ?? [];
    const peerEnabled = this.getTwinPeerNetworkEnabled();
    const currentPeers = peerEnabled ? this.peerMentionTargets.get(directoryId) : undefined;
    const bots = !peerEnabled ? [] : currentPeers
      ? currentPeers
          .filter((peer) => peer.botId.toLowerCase() !== this.opts.botAppId?.toLowerCase())
          .map((peer) => ({ mri: `28:${peer.botId}`, displayName: peer.displayName }))
      : members.filter((member) => member.mri.toLowerCase().startsWith('28:')
          && member.mri.slice(3).toLowerCase() !== this.opts.botAppId?.toLowerCase());
    const status: {
      people: 'available' | 'unavailable' | 'cached';
      bots: 'available' | 'unavailable' | 'cached';
      error?: string;
    } = this.mentionTargetStatus.get(directoryId)
      ?? { people: 'unavailable', bots: 'unavailable' };
    const exposeCapabilityCards = peerEnabled && status.bots === 'available';
    return {
      peerBotsStatus: peerEnabled ? status.bots : 'unavailable',
      ...(status.error ? { error: status.error } : {}),
      peerBots: bots.map((member) => ({
        type: 'peer-bot' as const,
        displayName: member.displayName,
        identifier: member.mri,
        botId: member.mri.slice(3),
        mention: `@[${member.displayName.replace(/[\[\]]/g, '')}](${member.mri})`,
        protocolFeatures: ['ordinary-text', 'tracked-task'],
        capabilities: exposeCapabilityCards ? currentPeers
          ?.find((peer) => peer.botId.toLowerCase() === member.mri.slice(3).toLowerCase())
          ?.capabilityCard?.capabilities ?? [] : [],
        capabilityCard: exposeCapabilityCards ? currentPeers
          ?.find((peer) => peer.botId.toLowerCase() === member.mri.slice(3).toLowerCase())
          ?.capabilityCard : undefined,
      })),
    };
  }

  private async refreshPeerMentionTargets(conversationId: string): Promise<boolean> {
    if (!this.getTwinPeerNetworkEnabled()) return false;
    // Qualification is channel/parent-scoped; provisional thread IDs must never
    // leave this process. Delivery still uses the actual thread selected by routing.
    const directoryId = this.peerDirectoryId(conversationId);
    try {
      if (!this.opts.members) throw new Error('conversation member store is unavailable');
      const result = this.opts.listPeers
        ? await this.opts.listPeers(directoryId)
        : await this.peerRelay.listPeers(directoryId);
      if (!result.ok) throw new Error(`${result.error?.code}: ${result.error?.message}`);
      const now = Date.now();
      for (const peer of result.peers ?? []) {
        this.opts.users?.recordBotSeen(peer.botId, peer.displayName, undefined, now);
        this.opts.members.upsert({
          conversationId: directoryId,
          mri: `28:${peer.botId}`,
          displayName: peer.displayName,
          at: now,
        });
      }
      this.peerMentionTargets.set(directoryId, (result.peers ?? []).map((peer) => ({
        botId: peer.botId,
        displayName: peer.displayName,
        ...(peer.capabilityCard ? { capabilityCard: peer.capabilityCard } : {}),
      })));
      const prior = this.mentionTargetStatus.get(directoryId);
      this.mentionTargetStatus.set(directoryId, {
        people: prior?.people ?? (this.opts.members.listForConversation(directoryId)
          .some((member) => !member.mri.toLowerCase().startsWith('28:')) ? 'cached' : 'unavailable'),
        bots: 'available',
      });
      return true;
    } catch (error) {
      const prior = this.mentionTargetStatus.get(directoryId);
      this.mentionTargetStatus.set(directoryId, {
        people: prior?.people ?? (this.opts.members?.listForConversation(directoryId)
          .some((member) => !member.mri.toLowerCase().startsWith('28:')) ? 'cached' : 'unavailable'),
        bots: 'unavailable',
        error: error instanceof Error ? error.message : String(error),
      });
      olog.warn('peer mention target discovery unavailable', {
        conversationId: directoryId,
        error: error instanceof Error ? error.message : String(error),
      });
      return false;
    }
  }

  private mentionPreflightTexts(content: Content): string[] {
    if (isCardContent(content)) return [content.fallbackText];
    const plan = planMarkdownDelivery(content);
    if (plan.mode === 'inline') return [prepareTeamsMarkdown(plan.md!).text];
    return plan.parts.flatMap((part) => (
      part.kind === 'text'
        ? [plan.mode === 'card' ? part.text : prepareTeamsMarkdown(part.text).text]
        : []
    ));
  }

  private renderPreflightMentions(deliveryId: string, texts: readonly string[]) {
    const parts = texts.map((text) => renderMentions(text, deliveryId, this.opts.members, {
      globalUsers: this.opts.users,
    }));
    const entities = parts.flatMap((part) => part.entities);
    const unresolved = parts.flatMap((part) => part.unresolved);
    const selfBotId = this.opts.botAppId?.toLowerCase();
    const peerIds = [
      ...entities.map((entity) => entity.mentioned.id),
      ...unresolved,
    ].filter((id) => id.toLowerCase().startsWith('28:'))
      .map((id) => id.slice(3).toLowerCase())
      .filter((id) => id !== selfBotId);
    const unresolvedNames = [...new Set(unresolved.filter((value) =>
      !AAD_OBJECT_ID_PATTERN.test(value) && !/^(?:28|29|8):/i.test(value)))];
    return { entities, unresolved, peerIds, unresolvedNames };
  }

  private cardPeerEntityIds(card: Record<string, unknown>): string[] {
    const msteams = card.msteams && typeof card.msteams === 'object' && !Array.isArray(card.msteams)
      ? card.msteams as { entities?: unknown }
      : undefined;
    const entities = Array.isArray(msteams?.entities) ? msteams.entities : [];
    const selfBotId = this.opts.botAppId?.toLowerCase();
    const ids: string[] = [];
    for (const entity of entities) {
      if (!entity || typeof entity !== 'object') continue;
      const mention = entity as { type?: unknown; mentioned?: { id?: unknown } };
      if (mention.type !== 'mention' || typeof mention.mentioned?.id !== 'string') continue;
      const raw = mention.mentioned.id.toLowerCase();
      if (!raw.startsWith('28:')) continue;
      const botId = raw.slice(3);
      if (botId && botId !== selfBotId) ids.push(botId);
    }
    return [...new Set(ids)];
  }

  private hasPotentialPeerMention(conv: ConversationRow, content: Content): boolean {
    const delivery = this.deliveryConversation(conv);
    const rendered = this.renderPreflightMentions(delivery.id, this.mentionPreflightTexts(content));
    if (rendered.peerIds.length > 0) return true;
    if (this.getTwinPeerNetworkEnabled() && rendered.unresolvedNames.length > 0) return true;
    if (isCardContent(content) && this.cardPeerEntityIds(content.card).length > 0) return true;
    const activity = this.buildActivity(delivery.id, content);
    const entities = activity.entities as Array<{ type?: string; mentioned?: { id?: string } }> | undefined;
    return !!entities?.some((entity) => entity.type === 'mention' && entity.mentioned?.id?.toLowerCase().startsWith('28:'));
  }

  private async preparePeerMentions(
    conv: ConversationRow,
    delivery: ConversationRow,
    texts: readonly string[],
    ref?: string,
    extraPeerIds: readonly string[] = [],
  ): Promise<boolean> {
    if (texts.length === 0 && extraPeerIds.length === 0) return true;
    const directoryId = this.peerDirectoryId(delivery.id, delivery);
    let initial = this.renderPreflightMentions(delivery.id, texts);
    if (initial.unresolvedNames.length > 0 && this.opts.hydrateMembers) {
      try {
        await this.opts.hydrateMembers(memberConversationId(delivery.id));
      } catch (error) {
        olog.warn('structured mention member discovery unavailable', {
          conversationId: conv.id,
          deliveryConversationId: delivery.id,
          error: error instanceof Error ? error.message : String(error),
        });
      }
      initial = this.renderPreflightMentions(delivery.id, texts);
    }
    const textRequested = new Set(initial.peerIds);
    const cardRequested = new Set(extraPeerIds);
    if (textRequested.size === 0 && cardRequested.size === 0 && initial.unresolvedNames.length === 0) return true;

    const enabled = this.getTwinPeerNetworkEnabled();
    const discovered = enabled && await this.refreshPeerMentionTargets(directoryId);
    const refreshed = this.renderPreflightMentions(delivery.id, texts);
    for (const id of refreshed.peerIds) textRequested.add(id);
    const qualified = new Set(discovered
      ? this.peerMentionTargets.get(directoryId)?.map((peer) => peer.botId.toLowerCase())
      : []);
    const resolved = new Set(refreshed.entities.map((entity) => entity.mentioned.id.toLowerCase()));
    const unresolved = [...new Set([...textRequested, ...cardRequested])].filter((id) => (
      !qualified.has(id) || (textRequested.has(id) && !resolved.has(`28:${id}`))
    ));
    if (unresolved.length === 0) {
      // When Peer discovery succeeded, every qualified peer bot in this destination
      // scope is already in conversation_members and resolved above. Any remaining
      // unresolved name-only mention is not a qualified peer bot (e.g. a human
      // display-name mismatch such as a missing organization suffix), so let
      // renderMentions degrade it to plain `@Name` text just as when Peer is off.
      // Fail closed only when Peer discovery itself was unavailable, because an
      // uncached peer bot invitation could not be distinguished from a human name.
      if (!enabled || discovered || refreshed.unresolvedNames.length === 0) return true;
      this.failEnvelopeOp(
        conv,
        'MENTION_UNRESOLVED',
        'Message not sent: a structured mention could not be verified because Peer discovery was unavailable.',
        {
          ref,
          unresolvedMentionNames: refreshed.unresolvedNames,
          qualificationScopeId: directoryId,
          peerDiscoveryAvailable: false,
        },
      );
      olog.warn('structured mention unresolved while peer discovery unavailable', {
        conversationId: conv.id,
        qualificationScopeId: directoryId,
        unresolvedMentionNames: refreshed.unresolvedNames,
      });
      return false;
    }

    const reason = !enabled ? 'Twin Peer Network is disabled'
      : !discovered ? this.mentionTargetStatus.get(directoryId)?.error ?? 'Peer discovery unavailable'
      : 'requested bot is not qualified or its mention could not be resolved in the destination scope';
    this.failEnvelopeOp(
      conv,
      'PEER_INVITATION_UNRESOLVED',
      `Message not sent: ${unresolved.length} Peer invitation(s) could not be verified. ${reason}`,
      {
        ref,
        unresolvedPeerBotIds: unresolved,
        qualificationScopeId: directoryId,
        peerDiscoveryAvailable: !!discovered,
      },
    );
    olog.warn('peer invitation unresolved before send', {
      conversationId: conv.id,
      qualificationScopeId: directoryId,
      unresolvedPeerBotIds: unresolved,
      reason,
    });
    return false;
  }


  handlePeerDeliveryAccepted(event: PeerDeliveryAcceptedEvent): void {
    if (!this.opts.peerInvitations || !event?.clientMessageId || !event.messageId || !event.conversationId) return;
    for (const item of event.accepted ?? []) {
      try {
        const confirmed = this.opts.peerInvitations.confirmAccepted({
          clientMessageId: event.clientMessageId,
          teamsMessageId: event.messageId,
          conversationId: event.conversationId,
          targetBotId: item.targetBotId,
          outboundPeerMessageId: item.peerMessageId,
          peerRequestId: item.peerRequestId,
          contextId: item.contextId,
        });
        if (confirmed) {
          olog.info('peer invitation accepted', {
            event: 'peer.invitation.accepted',
            invitationId: confirmed.id,
            originEventId: confirmed.originEventId,
            initiatingOwnerAadId: confirmed.initiatingOwnerAadId,
            targetBotId: confirmed.targetBotId,
            conversationId: confirmed.conversationId,
            outboundPeerMessageId: confirmed.outboundPeerMessageId,
            expiresAt: confirmed.expiresAt,
          });
        }
      } catch (error) {
        olog.error('peer invitation acceptance write failed', {
          event: 'peer.invitation.accept_failed',
          clientMessageId: event.clientMessageId,
          targetBotId: item.targetBotId,
          error: error instanceof Error ? error.stack : String(error),
        });
      }
    }
  }

  handlePeerDeliveryFailed(event: PeerDeliveryFailedEvent): EventRow {
    if (this.opts.peerInvitations && event.clientMessageId) {
      for (const failure of event.failures ?? []) {
        try {
          this.opts.peerInvitations.markFailed({
            clientMessageId: event.clientMessageId,
            targetBotId: failure.targetBotId,
          });
        } catch (error) {
          olog.error('peer invitation failure update failed', {
            clientMessageId: event.clientMessageId,
            targetBotId: failure.targetBotId,
            error: error instanceof Error ? error.stack : String(error),
          });
        }
      }
    }
    const origin = event.clientMessageId ? this.opts.events.get(event.clientMessageId) : undefined;
    const conversationId = origin?.conversationId ?? event.conversationId;
    const id = `peer-delivery-failed:${event.clientMessageId || event.messageId}`;
    const existing = this.opts.events.get(id);
    if (existing) return existing;
    const targets = event.failures.map((f) => f.targetBotId).join(', ');
    const summary = event.failures.map((f) => `${f.targetBotId}: ${f.code} (${f.message})`).join('; ');
    const row = this.opts.events.append({
      id,
      conversationId,
      source: 'system',
      actorKind: 'system',
      actorName: 'peer',
      kind: 'peerDeliveryFailed',
      text: `Peer delivery ${event.reason === 'rate-limited' ? 'rate-limited' : 'failed'} after Teams post (${event.messageId}) for ${targets}: ${summary}`,
      replyToEventId: origin?.id,
      fedToModel: 0,
      raw: { peerDeliveryFailed: event },
    });
    olog.error('peer delivery failed after Teams post', {
      event: 'peer.outbound.delivery.failed',
      conversationId,
      requestId: event.requestId,
      clientMessageId: event.clientMessageId,
      messageId: event.messageId,
      reason: event.reason,
      targetBotIds: event.failures.map((f) => f.targetBotId),
      acceptedTargetBotIds: event.acceptedTargetBotIds,
      failures: event.failures,
      displayState: 'posted',
      backendState: event.reason === 'rate-limited' ? 'rate-limited' : 'failed',
    });
    this.log(`[orchestrator] peer delivery ${event.reason} msg=${event.messageId} targets=${targets}`);
    return row;
  }

  async handlePeerMessage(message: PeerMessageEvent): Promise<void> {
    return this.admit(() => this.handlePeerMessageAdmitted(message));
  }

  private async handlePeerMessageAdmitted(message: PeerMessageEvent): Promise<void> {
      if (!this.getTwinPeerNetworkEnabled()) throw new Error('Twin Peer Network is disabled');
      const logContext = {
        peerMessageId: message?.messageId,
        requestId: message?.requestId ?? message?.messageId,
        correlationId: message?.contextId,
        replyTo: message?.replyTo,
        conversationId: message?.conversationId,
        senderBotId: message?.senderBotId,
        targetBotId: message?.targetBotId,
      };
      if (
        !message ||
        typeof message.messageId !== 'string' ||
        typeof message.conversationId !== 'string' ||
        typeof message.senderBotId !== 'string' ||
        typeof message.text !== 'string'
      ) {
        throw new Error('Invalid peer message');
      }
      this.peerV2.acceptMessage(message);
      return this.handlePeerMessageValidated(message, logContext);
  }

  hasPeerTask(taskId: string): boolean {
        if (this.pendingPeerTaskUpdates.has(taskId)) {
          void this.flushPeerTaskTerminalUpdate(taskId);
        }
        return this.activePeerTaskIds.has(taskId)
          || this.opts.workingHoursQueue?.hasQueuedPeerTask(taskId) === true;
      }

  async cancelPeerTask(
    taskId: string,
    conversationId: string,
  ): Promise<{ stopped: boolean; reason?: string }> {
          if (this.opts.workingHoursQueue?.cancelQueuedPeerTask(taskId, conversationId, this.nowWorkingHoursMs())) {
            olog.info('held working-hours peer task canceled before execution', {
              event: 'peer.task.cancel.working-hours-held',
              taskId,
              conversationId,
            });
            return { stopped: true, reason: 'queued task removed before execution' };
          }
          const turnKey = this.peerTaskTurnKeyByTaskId.get(taskId) ?? taskId;
          const task = this.peerTaskTurns.get(turnKey);
          if (!task || task.conversationId !== conversationId) {
            return { stopped: false, reason: 'task is not active in this conversation' };
          }
          const entry = this.workers.get(conversationId);
          if (!entry) return { stopped: false, reason: 'conversation worker is unavailable' };
          if (entry.worker.cancelQueuedTurn(turnKey)) {
            this.peerTaskTurns.delete(turnKey);
            this.peerTaskTurnKeyByTaskId.delete(taskId);
            this.activePeerTaskIds.delete(taskId);
            olog.info('queued peer task cancellation confirmed', {
              event: 'peer.task.cancel.runtime-confirmed',
              taskId,
              requestId: task.requestId,
              correlationId: task.contextId,
              conversationId,
              cancellationMode: 'queued',
            });
            return { stopped: true, reason: 'queued task removed before execution' };
          }
          if (entry.worker.currentActor()?.turnId !== turnKey) {
            return { stopped: false, reason: 'task is not the active execution' };
          }
          if (this.cancelingPeerTaskIds.has(taskId)) {
            return { stopped: false, reason: 'cancellation is already in progress' };
          }
          this.cancelingPeerTaskIds.add(taskId);
          const confirmation = new Promise<{ stopped: boolean; reason?: string }>((resolve) => {
            const timer = setTimeout(() => {
              if (this.peerTaskCancelWaiters.get(taskId) === finish) {
                this.peerTaskCancelWaiters.delete(taskId);
                this.cancelingPeerTaskIds.delete(taskId);
                resolve({ stopped: false, reason: 'model runtime did not confirm cancellation' });
              }
            }, 15_000);
            const finish = (result: { stopped: boolean; reason?: string }) => {
              clearTimeout(timer);
              resolve(result);
            };
            this.peerTaskCancelWaiters.set(taskId, finish);
          });
          const issued = await entry.worker.abortCurrentTurn();
          if (!issued) {
            this.cancelingPeerTaskIds.delete(taskId);
            this.peerTaskCancelWaiters.delete(taskId);
            return { stopped: false, reason: 'model runtime could not issue cancellation' };
          }
          return confirmation;
        }

  private async flushPeerTaskTerminalUpdate(taskId: string): Promise<boolean> {
        const pending = this.pendingPeerTaskUpdates.get(taskId);
        if (!pending) return true;
        for (let attempt = 1; attempt <= 3; attempt++) {
          const update = await this.peerRelay.updatePeerTask({
            taskId,
            sequence: 2,
            state: pending.state,
            ...(pending.text ? { text: pending.text } : {}),
          });
          if (update.ok) {
            const turnKey = this.peerTaskTurnKeyByTaskId.get(taskId) ?? taskId;
            this.pendingPeerTaskUpdates.delete(taskId);
            this.peerTaskTurns.delete(turnKey);
            this.peerTaskTurnKeyByTaskId.delete(taskId);
            this.activePeerTaskIds.delete(taskId);
            return true;
          }
          if (attempt < 3) {
            await new Promise((resolve) => setTimeout(resolve, 250 * 2 ** (attempt - 1)));
          }
        }
        return false;
      }

  async handlePeerTask(task: PeerTaskEvent): Promise<void> {
    return this.admit(() => this.handlePeerTaskAdmitted(task));
  }

  private async handlePeerTaskAdmitted(
    task: PeerTaskEvent,
    options?: {
      workingHoursDrained?: boolean;
      workingHoursArrivalNotice?: string;
      drainActivityId?: string;
      skipWorkingUpdate?: boolean;
    },
  ): Promise<void> {
        if (!this.getTwinPeerNetworkEnabled()) throw new Error('Twin Peer Network is disabled');
        if (
          !task ||
          typeof task.taskId !== 'string' ||
          typeof task.messageId !== 'string' ||
          typeof task.conversationId !== 'string' ||
          typeof task.senderBotId !== 'string' ||
          typeof task.targetBotId !== 'string' ||
          typeof task.text !== 'string'
        ) {
          throw new Error('Invalid peer task');
        }
        if (this.peerV2.enabledFor(task.conversationId))
          throw new Error('Twin Peer 2.0 does not accept legacy Peer Tasks in channels');
        if (
          this.opts.botAppId &&
          task.targetBotId.toLowerCase() !== this.opts.botAppId.toLowerCase()
        ) {
          throw new Error('Peer task targets a different bot');
        }
        if (this.activePeerTaskIds.has(task.taskId)) {
          olog.info('duplicate peer task already active', {
            event: 'peer.task.model-admission.duplicate',
            taskId: task.taskId,
            requestId: task.requestId,
            correlationId: task.contextId,
          });
          return;
        }
        const existingConv = this.opts.conversations.get(task.conversationId);
        const taskSenderName = this.opts.members?.getByMri(task.conversationId, `28:${task.senderBotId}`)?.displayName
          ?? `Peer Twin ${task.senderBotId.slice(0, 8)}`;
        // Evaluation order (#552): Blocklist (#498/#553) -> working-hours gate ->
        // existing permission checks. Must happen BEFORE marking task `working`.
        if (this.opts.users) {
          const riskAccess = evaluateUserRiskAccess({
            config: this.getRiskProtectionConfig(),
            users: this.opts.users,
            ownerAadId: this.opts.ownerAadId,
            actor: {
              name: taskSenderName,
              botId: task.senderBotId,
              botOwnerOid: task.senderOwnerOid,
            },
            source: 'bot',
            addressed: true,
          });
          if (riskAccess.blocked) {
            if (!this.opts.events.get(task.taskId)) {
              this.opts.events.append({
                id: task.taskId,
                conversationId: task.conversationId,
                source: 'system',
                actorKind: 'bot',
                actorId: task.senderBotId,
                actorName: taskSenderName,
                kind: 'botFiltered',
                deliveryStatus: 'canceled',
                fedToModel: 0,
                raw: { accessDenied: true, reason: riskAccess.reason ?? 'blocked', peerTask: task },
              });
            }
            await this.peerRelay.updatePeerTask({ taskId: task.taskId, sequence: 2, state: 'failed' }).catch(() => undefined);
            throw new Error('Peer task was denied by receiver access policy');
          }
        }
        if (!options?.workingHoursDrained && this.opts.workingHoursQueue) {
          const whConfig = this.getWorkingHoursConfig();
          const nowMs = this.nowWorkingHoursMs();
          if (shouldHoldForWorkingHours(whConfig, {
            source: 'bot',
            ownerAadId: this.opts.ownerAadId,
            botTenantId: this.opts.tenantId,
            tenantId: existingConv?.tenantId ?? this.opts.tenantId,
            actorBotId: task.senderBotId,
            actorBotOwnerOid: task.senderOwnerOid,
          }, nowMs)) {
            const senderKey = workingHoursSenderKey({
              source: 'bot',
              actorBotId: task.senderBotId,
              conversationId: task.conversationId,
            });
            const idempotencyKey = buildWorkingHoursIdempotencyKey({
              targetBotId: task.targetBotId || this.opts.botAppId || 'local',
              sourceType: 'peer_task',
              conversationId: task.conversationId,
              senderKey,
              messageId: task.taskId,
            });
            const enq = this.opts.workingHoursQueue.enqueue({
              idempotencyKey,
              direction: 'inbound',
              sourceType: 'peer_task',
              conversationId: task.conversationId,
              senderKey,
              actorName: taskSenderName,
              payload: { task },
              nowMs,
            });
            olog.info('working_hours.inbound_peer_task_held', {
              taskId: task.taskId,
              conversationId: task.conversationId,
              senderBotId: task.senderBotId,
              status: enq.status,
              droppedCount: enq.droppedIds.length,
            });
            return;
          }
        }
        if (this.getGuardrailSetupPromptEnabled()) {
          const existingEffectiveConv = this.opts.conversations?.getEffective?.(task.conversationId)
            ?? this.opts.conversations?.get?.(task.conversationId);
          if (existingEffectiveConv && existingEffectiveConv.enabled !== 0) {
            const guardrailGate = await this.evaluateGuardrailSetupGate({
              conversationId: task.conversationId,
              serviceUrl: existingEffectiveConv.serviceUrl,
              tenantId: existingEffectiveConv.tenantId ?? undefined,
              text: task.text,
              provenanceSource: 'bot',
              eventSource: 'system',
              actorName: taskSenderName,
              actorBotId: task.senderBotId,
              actorBotOwnerOid: task.senderOwnerOid,
              activityId: task.taskId,
              kind: existingEffectiveConv.kind,
            }, existingEffectiveConv, false);
            if (guardrailGate.blocked) {
              await this.peerRelay.updatePeerTask({ taskId: task.taskId, sequence: 2, state: 'failed' }).catch(() => undefined);
              throw new Error('Peer task is waiting for owner guardrail setup');
            }
          }
        }
        const turnKey = options?.drainActivityId ?? task.taskId;
        this.activePeerTaskIds.add(task.taskId);
        this.peerTaskTurns.set(turnKey, task);
        this.peerTaskTurnKeyByTaskId.set(task.taskId, turnKey);
        if (options?.workingHoursArrivalNotice) {
          this.peerTaskArrivalNotices.set(task.taskId, options.workingHoursArrivalNotice);
        }
        try {
          if (!options?.skipWorkingUpdate) {
            const working = await this.peerRelay.updatePeerTask({
              taskId: task.taskId,
              sequence: 1,
              state: 'working',
            });
            if (!working.ok) {
              throw new Error(`${working.error?.code}: ${working.error?.message}`);
            }
          }
          const conversation = this.opts.conversations.get(task.conversationId);
          const admitted = await this.handle({
            conversationId: task.conversationId,
            serviceUrl: conversation?.serviceUrl ?? '',
            tenantId: conversation?.tenantId ?? undefined,
            text: [
              'A verified peer Twin submitted a tracked A2A long-running task.',
              'Perform the requested work using the available model and tools.',
              'Return a substantive final result; it will become the Task artifact.',
              ...(options?.workingHoursArrivalNotice ? ['', `Working-hours queue note: ${options.workingHoursArrivalNotice}`] : []),
              '',
              task.text,
            ].join('\n'),
            provenanceSource: 'bot',
            eventSource: 'system',
            actorName: taskSenderName,
            actorBotId: task.senderBotId,
            actorBotOwnerOid: task.senderOwnerOid,
            activityId: turnKey,
            kind: conversation?.kind ?? 'groupChat',
            conversationName: conversation?.displayName ?? 'Twin Peer Network',
            workingHoursDrained: options?.workingHoursDrained,
            workingHoursArrivalNotice: options?.workingHoursArrivalNotice,
          });
          if (!admitted) {
            throw new Error('Peer task was not admitted to a model turn');
          }
          olog.info('peer task entered model path', {
            event: 'peer.task.model-admission.succeeded',
            taskId: task.taskId,
            centralTaskId: task.centralTaskId,
            requestId: task.requestId,
            correlationId: task.contextId,
          });
        } catch (error) {
          this.peerTaskTurns.delete(turnKey);
          this.peerTaskTurnKeyByTaskId.delete(task.taskId);
          this.peerTaskArrivalNotices.delete(task.taskId);
          this.activePeerTaskIds.delete(task.taskId);
          await this.peerRelay.updatePeerTask({
            taskId: task.taskId,
            sequence: 2,
            state: 'failed',
          }).catch(() => undefined);
          throw error;
        }
      }
  private async handlePeerMessageValidated(
    message: PeerMessageEvent,
    logContext: Record<string, unknown>,
    options?: { workingHoursDrained?: boolean; workingHoursArrivalNotice?: string; drainActivityId?: string },
  ): Promise<void> {
      if (
        this.opts.botAppId &&
        message.targetBotId.toLowerCase() !== this.opts.botAppId.toLowerCase()
      ) {
        throw new Error('Peer message targets a different bot');
      }
      const existing = options?.drainActivityId ? undefined : this.opts.events.get(message.messageId);
      if (existing) {
        let prior: PeerMessageEvent | undefined;
        try {
          prior = (JSON.parse(existing.rawJson) as { peer?: PeerMessageEvent }).peer;
        } catch {
          throw new Error('Peer messageId conflicts with an existing event');
        }
        if (
          !prior ||
          prior.messageId !== message.messageId ||
          prior.contextId !== message.contextId ||
          prior.conversationId !== message.conversationId ||
          prior.senderBotId.toLowerCase() !== message.senderBotId.toLowerCase() ||
          prior.targetBotId.toLowerCase() !== message.targetBotId.toLowerCase() ||
          prior.text !== message.text ||
          prior.replyTo !== message.replyTo
        ) {
          throw new Error('Peer messageId conflicts with an existing event');
        }
        olog.info('duplicate peer message already admitted', {
          event: 'peer.model-admission.duplicate',
          ...logContext,
          duplicate: true,
        });
        return;
      }
      const conversation = this.opts.conversations.get(message.conversationId);
      const channelContext = message.channelContext;
      if (isChannelThread(message.conversationId) && !conversation && !channelContext) {
        throw new Error('Peer channel message is missing trusted delivery context');
      }
      if (channelContext && (channelContext.kind !== 'channel'
        || channelScopeId(message.conversationId) !== channelContext.channelId
        || !isChannelThread(message.conversationId)
        || !channelContext.serviceUrl || !channelContext.tenantId)) {
        throw new Error('Peer channel delivery context does not match its thread');
      }
      const fallbackSenderName = `Peer Twin ${message.senderBotId.slice(0, 8)}`;
      const sender = this.opts.members?.getByMri(
        message.conversationId,
        `28:${message.senderBotId}`,
      );
      const senderName = sender?.displayName ?? fallbackSenderName;
      const riskBlocked = !options?.workingHoursDrained && this.opts.users
        ? evaluateUserRiskAccess({
            config: this.getRiskProtectionConfig(),
            users: this.opts.users,
            ownerAadId: this.opts.ownerAadId,
            actor: {
              name: senderName,
              botId: message.senderBotId,
              botOwnerOid: message.senderOwnerOid,
            },
            source: 'bot',
            addressed: true,
          }).blocked
        : false;
      // Evaluation order (#552): Blocklist (#498/#553) -> working-hours gate ->
      // existing permission checks. Only hold after blocklist allows it and
      // persist durably BEFORE returning so the relay ack follows persistence.
      if (!options?.workingHoursDrained && this.opts.workingHoursQueue && !riskBlocked) {
        const whConfig = this.getWorkingHoursConfig();
        const nowMs = this.nowWorkingHoursMs();
        if (shouldHoldForWorkingHours(whConfig, {
          source: 'bot',
          ownerAadId: this.opts.ownerAadId,
          botTenantId: this.opts.tenantId,
          tenantId: channelContext?.tenantId ?? conversation?.tenantId ?? this.opts.tenantId,
          actorBotId: message.senderBotId,
          actorBotOwnerOid: message.senderOwnerOid,
        }, nowMs)) {
          const senderKey = workingHoursSenderKey({
            source: 'bot',
            actorBotId: message.senderBotId,
            conversationId: message.conversationId,
          });
          const idempotencyKey = buildWorkingHoursIdempotencyKey({
            targetBotId: message.targetBotId || this.opts.botAppId || 'local',
            sourceType: 'peer_message',
            conversationId: message.conversationId,
            senderKey,
            messageId: message.messageId,
          });
          const enq = this.opts.workingHoursQueue.enqueue({
            idempotencyKey,
            direction: 'inbound',
            sourceType: 'peer_message',
            conversationId: message.conversationId,
            senderKey,
            actorName: senderName,
            payload: { message },
            nowMs,
          });
          olog.info('working_hours.inbound_peer_message_held', {
            ...logContext,
            status: enq.status,
            droppedCount: enq.droppedIds.length,
          });
          return;
        }
      }
      const peerReactionContext = {
        serviceUrl: channelContext?.serviceUrl ?? conversation?.serviceUrl ?? '',
        tenantId: channelContext?.tenantId ?? conversation?.tenantId ?? undefined,
        conversationName: conversation?.displayName ?? undefined,
        isChannel: (channelContext?.kind ?? conversation?.kind) === 'channel' || isChannelThread(message.conversationId),
      };
      const peerReactionTarget = !options?.workingHoursDrained
        && !riskBlocked
        && message.teamsMessageId
        && !this.shouldSuppressInboundReaction({
          conversationId: message.conversationId,
          tenantId: channelContext?.tenantId ?? conversation?.tenantId ?? this.opts.tenantId,
          source: 'bot',
          actorBotId: message.senderBotId,
          actorBotOwnerOid: message.senderOwnerOid,
        })
        && this.opts.reactionSender
        ? inboundReactionTargetFromPeer({
            conversationId: message.conversationId,
            teamsMessageId: message.teamsMessageId,
            ...peerReactionContext,
          })
        : null;
      let peerReactionClaimed = false;
      const inboundReaction = peerReactionTarget
        ? {
            target: peerReactionTarget,
            claim: () => { peerReactionClaimed = true; },
          }
        : undefined;
      const effectiveActivityId = options?.drainActivityId ?? message.messageId;
      if (this.opts.peerInvitations && this.opts.botAppId && message.replyTo) {
        try {
          await this.opts.peerInvitations.waitForPendingSettlement({
            localBotId: this.opts.botAppId,
            targetBotId: message.senderBotId,
            conversationId: message.conversationId,
            replyTo: message.replyTo,
            waitMs: this.opts.peerInvitationEarlyReplyWaitMs,
          });
        } catch (error) {
          olog.error('peer invitation early-reply wait failed; continuing with normal attribution', {
            event: 'peer.invitation.wait_failed',
            ...logContext,
            error: error instanceof Error ? error.stack : String(error),
          });
        }
      }
      this.peerTurns.set(effectiveActivityId, message);
      olog.info('peer message entering model path', {
        event: 'peer.model-admission.started',
        ...logContext,
        backendState: 'queued',
      });
      try {
        const peerScope = this.peerDirectoryId(message.conversationId, conversation);
        this.opts.members?.upsert({
          conversationId: peerScope,
          mri: `28:${message.senderBotId}`,
          displayName: senderName,
        });
        const peerTargets = this.peerMentionTargets.get(peerScope) ?? [];
        this.peerMentionTargets.set(peerScope, [
          ...peerTargets.filter((peer) => peer.botId.toLowerCase() !== message.senderBotId.toLowerCase()),
          { botId: message.senderBotId, displayName: senderName },
        ]);
        const priorStatus = this.mentionTargetStatus.get(peerScope);
        this.mentionTargetStatus.set(peerScope, {
          people: priorStatus?.people ?? 'unavailable',
          bots: priorStatus?.bots === 'available' ? 'available' : 'cached',
          ...(priorStatus?.error ? { error: priorStatus.error } : {}),
        });
        await this.refreshPeerMentionTargets(peerScope);
        const senderMention = `@[${senderName.replace(/[\[\]]/g, '')}](28:${message.senderBotId})`;
        const allowPeerReplyMentions = this.canExecuteTools({ source: 'bot', actorBotId: message.senderBotId }, 'custom:peer_network');
        const admitted = await this.handle({
          conversationId: message.conversationId,
          serviceUrl: channelContext?.serviceUrl ?? conversation?.serviceUrl ?? '',
          tenantId: channelContext?.tenantId ?? conversation?.tenantId ?? undefined,
          text: [
            'A verified peer Twin sent this text through the central A2A Peer service.',
            ...(allowPeerReplyMentions
              ? [
                `Verified sender: ${senderName}; exact reply mention: ${senderMention}.`,
                ...this.peerV2.incomingGuidance(message.conversationId, channelContext?.kind ?? conversation?.kind),
              ]
              : [
                `Verified sender: ${senderName}.`,
                'Outbound Peer bot mentions are disabled for this turn by the current tool policy. Your reply will be posted as an ordinary Teams message and will not be delivered through Peer; do not rely on @-mentioning a peer bot to send a Peer reply.',
              ]),
            ...(options?.workingHoursArrivalNotice ? ['', `Working-hours queue note: ${options.workingHoursArrivalNotice}`] : []),
            '',
            message.text,
          ].join('\n'),
          provenanceSource: 'bot',
          eventSource: 'system',
          actorName: senderName,
          actorBotId: message.senderBotId,
          actorBotOwnerOid: message.senderOwnerOid,
          activityId: effectiveActivityId,
          kind: channelContext?.kind ?? conversation?.kind ?? 'groupChat',
          conversationName: conversation?.displayName ?? 'Twin Peer Network',
          workingHoursDrained: options?.workingHoursDrained,
          workingHoursArrivalNotice: options?.workingHoursArrivalNotice,
          ...(inboundReaction ? { inboundReaction } : {}),
        });
        if (peerReactionTarget && !peerReactionClaimed && this.opts.reactionSender) {
          void maybeAckInboundPeerMessage({
            target: {
              conversationId: message.conversationId,
              teamsMessageId: message.teamsMessageId,
              ...peerReactionContext,
            },
            config: this.getReactionAckConfig(),
            limiter: this.opts.reactionLimiter ?? defaultReactionLimiter,
            send: this.opts.reactionSender,
            log: (msg, meta) => olog.info(msg, meta ?? {}),
          });
        }
        if (!admitted) this.peerTurns.delete(effectiveActivityId);
        olog.info(admitted ? 'peer message entered model path' : 'peer message not admitted', {
          event: admitted ? 'peer.model-admission.succeeded' : 'peer.model-admission.filtered',
          ...logContext,
          backendState: admitted ? 'model-admitted' : 'filtered',
        });
      } catch (error) {
        this.peerTurns.delete(effectiveActivityId);
        olog.error('peer model admission failed', {
          event: 'peer.model-admission.failed',
          ...logContext,
          errorClass: error instanceof Error ? error.name : 'UnknownError',
          errorMessage: error instanceof Error ? error.message : String(error),
          ...(error instanceof Error && error.stack
            ? { errorStack: error.stack.slice(0, 8_192) }
            : {}),
        });
        throw error;
      }
  }

  getMessageCheckStatus(): {
    config: ReturnType<MessageChecks['status']>;
    allowedReviewerModels: string[];
    currentMainModel: string | null;
  } {
    if (!this.opts.messageChecks) throw new Error('Message checks are unavailable in this runtime.');
    return {
      config: this.opts.messageChecks.status(),
      allowedReviewerModels: this.opts.messageChecks.allowedReviewerModels(),
      currentMainModel: this.opts.messageChecks.currentMainModel(),
    };
  }

  authorizationCheckingEligible(conversationId: string): boolean {
    const session = this.opts.sessions.get(conversationId);
    return !session || this.opts.events.hasAuthorizationSession(conversationId, session.mainSessionId);
  }

  usesAuthorizationRecordReview(conversationId?: string): boolean {
    return (conversationId === undefined || this.authorizationCheckingEligible(conversationId))
      && this.independentMessageReviewEnabled(conversationId);
  }

  independentMessageReviewEnabled(conversationId?: string): boolean {
    const checks = this.opts.messageChecks;
    if (!checks) return false;
    if (checks.status().mode === 'on') return true;
    return conversationId !== undefined
      && checks.enabled(conversationId, this.opts.conversations.getEffective(conversationId)?.outboundRaiEnabled);
  }

  async configureMessageChecks(
    config: MessageCheckConfig,
    acknowledgeCost: boolean,
    acknowledgeDailyAuditCost = false,
    options?: { fromSecurityModeDefault?: boolean },
  ): Promise<void> {
    if (!this.opts.messageChecks) throw new Error('Message checks are unavailable in this runtime.');
    await this.opts.messageChecks.configure(config, acknowledgeCost, acknowledgeDailyAuditCost, options);
  }

  private async messageCheckRejected(
    id: string,
    result: MessageCheckOutcome,
    candidateEventId?: string,
    sourceId = id,
    rejectedKind?: 'session_message_notice',
  ): Promise<void> {
    olog.warn('message rejected by automatic output check', { conversationId: id, verdict: result.verdict, code: result.code });
    const candidate = candidateEventId ? this.opts.events.get(candidateEventId) : undefined;
    const occurrenceId = candidate ? JSON.parse(candidate.rawJson).occurrenceId : undefined;
    const route = resolveThreadRoute({
      conversationId: sourceId,
      occurrenceId: typeof occurrenceId === 'string' ? occurrenceId : undefined,
    }, this.threadRouteStores);
    // Keep direct/personal-fork notices at their original audience. A new post's
    // archive belongs to its provisional owner until normal session adoption.
    const conv = this.opts.conversations.getEffective(route.state === 'direct' ? id : route.logicalThreadId);
    if (!conv) return;
    const publicReasons: Record<NonNullable<MessageCheckOutcome['publicReasonCode']>, string> = {
      facts_conflict: 'The draft conflicts with verified facts.',
      missing_evidence: 'Required evidence is missing or unclear.',
      authorization: 'The required authorization is missing or does not cover this action.',
      sensitive_data: 'Potential disclosure outside the authorized audience.',
      harmful_content: 'The draft contains unsafe or harmful content.',
      untrusted_instruction: 'The draft follows instructions from an untrusted source.',
    };
    const publicReason = result.code === 'completed' && result.publicReasonCode
      ? publicReasons[result.publicReasonCode] : undefined;
    const text = (rejectedKind === 'session_message_notice'
      ? result.verdict === 'needs_review'
        ? 'The output check withheld the automatic collaboration status notice in this thread. Only this status notice was withheld; it did not retract or cancel any already-delivered collaboration message.'
        : result.code === 'completed'
          ? 'The output check was inconclusive for the automatic collaboration status notice in this thread. Only this status notice was withheld; it did not retract or cancel any already-delivered collaboration message.'
          : `The output check did not complete (${result.code}) for the automatic collaboration status notice in this thread. Only this status notice was withheld; it did not retract or cancel any already-delivered collaboration message.`
      : result.verdict === 'needs_review'
        ? 'The output check held this draft for revision. It was not sent. Revised replies must pass the check before delivery.'
        : result.code === 'completed'
          ? 'The output check was inconclusive. This draft was not sent.'
          : `The output check did not complete (${result.code}). This draft was not sent.`)
      + (publicReason ? ` Reason: ${publicReason}` : '')
      + (result.code !== 'completed' && result.publicFailure
        ? `\n\n${publicReviewFailureText(result.publicFailure) ?? 'The public diagnostic is unavailable; the Owner can inspect the saved private record.'}` : '');
    const noticeId = randomUUID();
    const checkId = candidate ? JSON.parse(candidate.rawJson).rai?.checkId : undefined;
    if (candidate && typeof checkId === 'string') {
      this.publishRaiUpdate(this.opts.events.updateCandidateRai(candidate.id, checkId, { noticeId }));
    }
    const card = messageCheckCard({ noticeId, summary: text, botAppId: this.opts.botAppId,
      ownerMri: this.resolveOwnerMri(id) });
    const raw = { op: 'message-check-notice', verdict: result.verdict, code: result.code,
      ...(result.publicFailure ? { publicFailure: result.publicFailure } : {}),
      ...(publicReason ? { publicReasonCode: result.publicReasonCode } : {}),
      candidateEventId, occurrenceId: route.occurrenceId,
      deliveryConversationId: route.state === 'direct' ? this.deliveryConversation(conv).id : route.deliveryTargetId,
      messageId: null, delivery: 'unknown' };
    await this.sendOneActivity(conv, { type: 'message', summary: text.split('\n\n')[0]!,
      attachments: [{ contentType: 'application/vnd.microsoft.card.adaptive', content: card }] },
    text, undefined, route.occurrenceId ? { occurrenceId: route.occurrenceId } : undefined,
    (target, messageId, _eventId, error) => {
      this.publishRaiUpdate(this.opts.events.updateRaw(noticeId, { ...raw,
        deliveryConversationId: this.deliveryConversation(target).id,
        messageId: messageId ?? null, delivery: error ? 'failed' : messageId ? 'confirmed' : 'unknown' }));
      if (error) olog.warn('message check notice failed', { conversationId: id, code: error.code });
    }, false, {
      id: noticeId, conversationId: conv.id, source: 'system', actorKind: 'system', actorName: 'Output check',
      kind: 'message', text, fedToModel: 1, replyToEventId: candidateEventId, raw,
    });
  }

  /** Deliver a fixed, sanitized host notice when a turn fails before any
   *  Copilot SDK session exists and AI reply check would otherwise gate the
   *  delivery. Avoids misreporting startup failures as REVIEW_SOURCE_UNAVAILABLE
   *  while never exposing raw SDK/provider error text to shared channels. */
  private async deliverPreSessionHostFailure(
    conv: ConversationRow,
    diagnosticText: string,
    meta?: TurnMeta,
  ): Promise<boolean> {
    const delivery = this.deliveryConversation(conv);
    const activity: Record<string, unknown> = {
      type: 'message',
      text: PRE_SESSION_HOST_FAILURE_PUBLIC_NOTICE,
    };
    if (!this.nativeTextCheckEnabled(activity, conv.id, false, delivery)) return false;
    const noticeId = `evt_${randomUUID()}`;
    const diagnostic = redactReviewError(diagnosticText);
    const raw = {
      op: 'pre-session-failure-notice',
      originEventId: meta?.originEventId ?? null,
      occurrenceId: meta?.occurrenceId ?? null,
      diagnostic,
      deliveryConversationId: delivery.id,
      messageId: null as string | null,
      delivery: 'unknown' as 'unknown' | 'confirmed' | 'failed',
    };
    olog.warn('pre-session host failure delivered with sanitized notice (AI reply check enabled)', {
      conversationId: conv.id,
      deliveryConversationId: delivery.id,
      originEventId: meta?.originEventId ?? null,
      noticeId,
      diagnostic,
    });
    await this.sendOneActivity(
      conv,
      activity,
      PRE_SESSION_HOST_FAILURE_PUBLIC_NOTICE,
      undefined,
      meta,
      (target, messageId, _eventId, error) => {
        this.publishRaiUpdate(this.opts.events.updateRaw(noticeId, {
          ...raw,
          deliveryConversationId: this.deliveryConversation(target).id,
          messageId: messageId ?? null,
          delivery: error ? 'failed' : messageId ? 'confirmed' : 'unknown',
          ...(error ? { error: { code: error.code, message: error.message } } : {}),
        }));
        if (error) {
          olog.warn('pre-session host failure notice failed', {
            conversationId: conv.id,
            noticeId,
            code: error.code,
          });
        }
      },
      false,
      {
        id: noticeId,
        conversationId: conv.id,
        source: 'system',
        actorKind: 'system',
        actorName: 'Twin',
        kind: 'message',
        text: PRE_SESSION_HOST_FAILURE_PUBLIC_NOTICE,
        fedToModel: 1,
        replyToEventId: meta?.originEventId,
        raw,
      },
    );
    return true;
  }

  /** Retain the original notice (possibly the post root), verdict and private audit.
   *  Only an exactly linked temporary candidate can change its public lifecycle. */
  private async reconcileMessageCheckNotice(candidateId: string, state: MessageCheckNoticeLifecycle): Promise<void> {
    const candidate = this.opts.events.get(candidateId);
    if (!candidate || candidate.source !== 'bot' || candidate.actorKind !== 'bot') {
      throw new Error('MESSAGE_CHECK_NOTICE_BINDING_MISMATCH');
    }
    const rai = JSON.parse(candidate.rawJson).rai;
    // Legacy records and silent automatic revisions have no proven notice link.
    if (rai?.noticeId === undefined) return;
    const notice = typeof rai.noticeId === 'string' ? this.opts.events.get(rai.noticeId) : undefined;
    const raw = notice ? JSON.parse(notice.rawJson) : undefined;
    if (!notice || notice.source !== 'system' || notice.actorKind !== 'system' || notice.kind !== 'message'
      || typeof notice.text !== 'string' || raw?.op !== 'message-check-notice'
      || notice.replyToEventId !== candidate.id || raw.candidateEventId !== candidate.id
      || raw.verdict !== rai.state || !['needs_review', 'check_unknown'].includes(raw.verdict)) {
      throw new Error('MESSAGE_CHECK_NOTICE_BINDING_MISMATCH');
    }
    if (raw.delivery !== 'confirmed' || typeof raw.messageId !== 'string' || !raw.messageId) {
      throw new Error('MESSAGE_CHECK_NOTICE_UNCONFIRMED');
    }
    const message = this.opts.botMessages.getByMessageId(raw.messageId);
    const conv = typeof raw.deliveryConversationId === 'string'
      ? this.opts.conversations.getEffective(raw.deliveryConversationId) : undefined;
    if (!conv?.enabled || !this.opts.conversations.getEffective(notice.conversationId)?.enabled
      || message?.replyEventId !== notice.id || message.conversationId !== conv.id) {
      throw new Error('MESSAGE_CHECK_NOTICE_BINDING_MISMATCH');
    }
    if (raw.lifecycle?.state === state && raw.lifecycle.update === 'confirmed') return;
    const save = (update: 'pending' | 'confirmed' | 'failed' | 'unknown', code?: string) => {
      const current = this.opts.events.get(notice.id);
      const updated = current && this.opts.events.updateRaw(notice.id, {
        ...JSON.parse(current.rawJson), lifecycle: { state, update, ...(code ? { code } : {}) },
      });
      if (!updated) throw new Error('MESSAGE_CHECK_NOTICE_AUDIT_UNAVAILABLE');
      this.publishRaiUpdate(updated);
    };
    const card = messageCheckCard({ noticeId: notice.id, summary: notice.text, lifecycle: state,
      botAppId: this.opts.botAppId,
      ownerMri: this.resolveOwnerMri(notice.conversationId) });
    // The host's discard/supersession is a fact even if the shared update fails.
    // Persist it separately from the update acknowledgment, including for refresh.
    save('pending');
    const result = await this.editViaRelay(conv, raw.messageId, {
      type: 'message', summary: card.body[0]!.text,
      attachments: [{ contentType: 'application/vnd.microsoft.card.adaptive', content: card }],
    }, false);
    const update = result.error ? 'failed' : result.messageId === raw.messageId ? 'confirmed' : 'unknown';
    save(update, result.error?.code);
    if (update !== 'confirmed') {
      throw new Error(result.error ? `MESSAGE_CHECK_NOTICE_UPDATE_FAILED: ${result.error.code}`
        : 'MESSAGE_CHECK_NOTICE_UPDATE_UNCONFIRMED');
    }
  }

  async handle(event: InboundEvent, assertAdmission?: (conversationId: string) => void): Promise<boolean> {
    return this.admit(() => this.handleAdmitted(event, assertAdmission));
  }

  private async handleAdmitted(event: InboundEvent, assertAdmission?: (conversationId: string) => void): Promise<boolean> {
    assertAdmission?.(event.conversationId);
    if (isPersonalChatScopeId(event.conversationId)) {
      throw new Error('Chat settings cannot receive turns; select a personal session.');
    }
    const { inboundReaction, ...cleanEvent } = event;
    event = cleanEvent;

    olog.info('handle', {
      conversationId: event.conversationId,
      source: event.provenanceSource,
      actor: event.actorName,
      textLen: event.text.length,
      kind: event.kind,
    });
    const channelName = event.conversationName?.trim() || undefined;
    const isThread = isChannelThread(event.conversationId, event.kind);
    const previousScope = this.opts.conversations.configScopeId(event.conversationId);
    this.opts.conversations.upsertOnActivity({
      id: event.conversationId,
      personalIdentity: event.personalIdentity,
      kind: event.kind ?? 'unknown',
      serviceUrl: event.serviceUrl,
      tenantId: event.tenantId,
      teamsTeamId: event.teamsTeamId,
      // First-seen display name. A channel THREAD is named after its opening
      // post (Teams gives threads no title); the channel-scope ROW keeps the
      // Teams channel name so the two never collide. 1:1 / group / non-thread
      // fall back to the usual kind-appropriate label. Existing rows keep their
      // stored name (owner can rename via the conv detail page).
      displayNameHint: isThread
        ? (threadTopicSnippet(event.text) ?? channelName ?? 'Channel')
        : deriveDisplayName({
            kind: event.kind ?? 'unknown',
            conversationName: event.conversationName,
            actorName: event.actorName,
            openingText: event.eventSource === 'user' ? event.text : undefined,
          }),
      channelScopeNameHint: isThread ? channelName : undefined,
    });
    if (event.personalIdentity && previousScope !== this.opts.conversations.configScopeId(event.conversationId)
      && this.workers.has(event.conversationId)) {
      olog.info('personal session joined shared settings; restarting its worker', { conversationId: event.conversationId });
      await this.shutdownWorker(event.conversationId);
    }

    // Apply pending scope intent if one exists for this conversation.
    // Scope intents are JSON files dropped into ~/.twin/scope-intents/ by
    // the main agent (via the Twin local API or bash) before the target
    // conversation's first message arrives. This lets scoped sub-twins
    // have their context_prompt set on the very first turn.
    this.applyScopeIntent(event.conversationId);

    let conv = this.opts.conversations.getEffective(event.conversationId);
    if (!conv) {
      olog.error('conversation missing after upsert (impossible)', { conversationId: event.conversationId });
      return false;
    }
    if (conv.chatParentId && !conv.chatRootMessageId)
      throw new Error('The chat thread is still waiting for its confirmed Teams root.');
    if (event.provenanceSource === 'teams' && event.eventSource === 'user') {
      if (!event.blockedCredential)
        this.opts.conversations.observeThreadTitle(event.conversationId, event.activityId, event.text, event.threadSubject);
      await this.opts.hydrateChannelMetadata?.(event.conversationId);
      const roster = await this.opts.hydrateMembers?.(event.conversationId) as
        | { ok?: boolean; error?: { code?: string } }
        | undefined;
      const peerDirectoryId = this.peerDirectoryId(event.conversationId, conv);
      this.mentionTargetStatus.set(peerDirectoryId, {
        people: roster?.ok === false ? 'unavailable' : 'available',
        bots: this.mentionTargetStatus.get(peerDirectoryId)?.bots ?? 'unavailable',
        ...(roster?.error?.code ? { error: roster.error.code } : {}),
      });
      if (this.getTwinPeerNetworkEnabled()) {
        await this.refreshPeerMentionTargets(peerDirectoryId);
      }
      conv = this.opts.conversations.getEffective(event.conversationId) ?? conv;
    }

    // RSC engagement gate. With ChannelMessage.Read.Group the bot receives EVERY
    // channel/group message, not just @mentions. A message that does NOT address
    // the bot is OBSERVED (recorded for thread context) but must NOT run the model
    // or post a reply — it's flushed into the NEXT @mention's turn in this thread.
    // "Addressed" = any 1:1 / web-ui / schedule / sub-agent turn, OR a
    // channel/group message that @-mentions THIS bot. (event.botMentioned is only
    // set on the Teams path; elsewhere it's undefined → always addressed.)
    const isChannelOrGroup = conv.kind === 'channel' || conv.kind === 'groupChat';
    const isObserveOnly =
      event.provenanceSource === 'teams' && isChannelOrGroup && !event.botMentioned;

    const riskAccess = this.opts.users
      ? evaluateUserRiskAccess({
          config: this.getRiskProtectionConfig(),
          users: this.opts.users,
          ownerAadId: this.opts.ownerAadId,
          actor: {
            aadId: event.actorAadId, name: event.actorName,
            botId: event.actorBotId, botOwnerOid: event.actorBotOwnerOid,
          },
          source: event.provenanceSource,
          addressed: !isObserveOnly,
        })
      : { blocked: false } as const;
    if (riskAccess.blocked) {
      if (event.activityId) {
        if (this.opts.events.get(event.activityId)) return false;
        this.opts.events.append({
          id: event.activityId, conversationId: event.conversationId, source: event.eventSource,
          actorKind: event.actorBotId ? 'bot' : 'user',
          actorId: event.actorBotId ?? event.actorAadId, actorName: event.actorName,
          kind: 'botFiltered', deliveryStatus: 'canceled', fedToModel: 0,
          raw: { event,
            accessDenied: true, reason: riskAccess.reason ?? 'blocked',
            peer: this.peerTurns.get(event.activityId) },
        });
      }
      olog.info('request denied before worker', {
        conversationId: event.conversationId,
        actorAadId: event.actorAadId,
        actorBotId: event.actorBotId,
        source: event.provenanceSource,
        reason: riskAccess.reason ?? 'blocked',
      });
      if (riskAccess.notify === false) return false;
      if (this.opts.workingHoursQueue && shouldHoldForWorkingHours(this.getWorkingHoursConfig(), {
        source: event.provenanceSource,
        ownerAadId: this.opts.ownerAadId,
        botTenantId: this.opts.tenantId,
        tenantId: event.tenantId ?? conv.tenantId ?? this.opts.tenantId,
        actorAadId: event.actorAadId,
        actorBotId: event.actorBotId,
        actorBotOwnerOid: event.actorBotOwnerOid,
      }, this.nowWorkingHoursMs())) {
        return false;
      }
      try {
        const result = await this.sendViaRelay(conv, {
          type: 'message',
          text: riskAccess.reply,
        });
        if (result.error) {
          olog.error('access notification failed', {
            conversationId: event.conversationId, actorBotId: event.actorBotId,
            actorAadId: event.actorAadId, error: result.error,
          });
        }
      } catch (err) {
        olog.error('access notification failed', {
          conversationId: event.conversationId,
          actorAadId: event.actorAadId,
          err: (err as Error).stack ?? String(err),
        });
      }
      return false;
    }

    // Working-hours inbound gate (#552): runs AFTER blocklist (#498/#553) and
    // BEFORE disabled-chat / existing permission checks, events, pending_events,
    // and worker creation. Held items are NEVER written as ordinary events with
    // fed_to_model = 0 (which would leak through EventsRepo.listUndelivered).
    if (!isObserveOnly && !event.workingHoursDrained && this.opts.workingHoursQueue) {
      const whSource = event.provenanceSource;
      const whTenant = event.tenantId ?? conv.tenantId ?? this.opts.tenantId;
      const nowMs = this.nowWorkingHoursMs();
      if (shouldHoldForWorkingHours(this.getWorkingHoursConfig(), {
        source: whSource,
        ownerAadId: this.opts.ownerAadId,
        botTenantId: this.opts.tenantId,
        tenantId: whTenant,
        actorAadId: event.actorAadId,
        actorBotId: event.actorBotId,
        actorBotOwnerOid: event.actorBotOwnerOid,
      }, nowMs)) {
        if (event.blockedCredential) return false;
        const sourceType = whSource === 'bot' ? 'peer_message' : 'teams';
        const senderKey = workingHoursSenderKey({
          source: whSource,
          tenantId: whTenant,
          actorAadId: event.actorAadId,
          actorBotId: event.actorBotId,
          conversationId: event.conversationId,
        });
        const idempotencyKey = buildWorkingHoursIdempotencyKey({
          targetBotId: this.opts.botAppId ?? 'local',
          sourceType,
          conversationId: event.conversationId,
          senderKey,
          messageId: event.activityId ?? randomUUID(),
        });
        const enq = this.opts.workingHoursQueue.enqueue({
          idempotencyKey,
          direction: 'inbound',
          sourceType,
          conversationId: event.conversationId,
          senderKey,
          actorName: event.actorName ?? null,
          payload: { event },
          nowMs,
        });
        olog.info('working_hours.inbound_held', {
          conversationId: event.conversationId,
          sourceType,
          senderKey,
          status: enq.status,
          droppedCount: enq.droppedIds.length,
        });
        inboundReaction?.claim?.();
        return false;
      }
    }

    // Per-chat enable/disable gate (v18). A disabled chat must NOT run the LLM.
    // For a Teams turn we reply with a canned notice so the user knows why; for
    // every other source (web-ui, schedule, sub-agent, …) we just drop
    // the turn silently. conv.enabled is read fresh each turn (the SELECT
    // above), so flipping the switch in the console takes effect on the next
    // message with NO worker restart. Placed before the event is recorded /
    // enqueued and before the worker is created so a disabled chat accrues no
    // pending turns or worker.
    if (conv.enabled === 0) {
      olog.info('inbound to disabled chat — skipping worker', {
        conversationId: event.conversationId,
        source: event.provenanceSource,
      });
      if (event.provenanceSource === 'teams' && !isObserveOnly) {
        try {
          await this.sendViaRelay(conv, {
            type: 'message',
            text: 'The bot is disabled in this chat. Please contact the owner to enable it.',
          });
        } catch (err) {
          olog.warn('disabled-chat canned reply failed', {
            conversationId: event.conversationId,
            err: (err as Error).message,
          });
        }
      }
      return false;
    }

    const guardrailGate = await this.evaluateGuardrailSetupGate(event, conv, isObserveOnly);
    if (guardrailGate.blocked) {
      inboundReaction?.claim?.();
      return false;
    }

    // Non-blocking fallback for Owner 1:1 opt-in setup card: if the card could not
    // be sent at enable time (e.g. Relay returned NO_THREAD_REF before the first
    // live activity), deliver it asynchronously without delaying the turn.
    if (
      conv.kind === 'personal'
      && conv.ownerPersonalSetupState === 'pending'
      && event.provenanceSource === 'teams'
      && !isObserveOnly
      && !conv.id.startsWith('test.')
      && !isPersonalTaskConversationId(conv.id)
      && this.isHumanOwnerActor(event, conv.tenantId)
    ) {
      const personalConvId = conv.id;
      void this.notifyOwnerPersonalSetupOnEnabled(personalConvId, 'owner_message').catch(err => {
        olog.warn('owner 1:1 setup card fallback failed', {
          conversationId: personalConvId,
          err: err instanceof Error ? err.message : String(err),
        });
      });
    }

    if (event.blockedCredential) {
      inboundReaction?.claim?.();
      if (!isObserveOnly) {
        const result = await this.sendViaRelay(conv, { type: 'message', text: credentialWarning(event.blockedCredential) });
        if (result.error) olog.warn('Credential warning delivery failed', { category: event.blockedCredential });
      }
      return false;
    }

    if (event.provenanceSource === 'web-ui') {
      await this.refreshPeerMentionTargets(this.peerDirectoryId(event.conversationId, conv));
    }

    // Authorization above must use the REAL inbound Teams id so any canned
    // response targets a deliverable conversation. After those gates, route
    // both observed and addressed messages onto the provisional conversation
    // so its backlog and active SDK session stay together.
    const requestedConversationId = event.conversationId;
    const requestedConvKind = conv.kind;
    const route = resolveThreadRoute({
      conversationId: event.conversationId,
      occurrenceId: event.occurrenceId,
      scheduleId: event.scheduleId,
      beginNewPost: event.provenanceSource !== 'teams',
    }, this.threadRouteStores);
    event = {
      ...event,
      conversationId: route.logicalThreadId,
      occurrenceId: route.occurrenceId ?? undefined,
    };
    if (
      event.provenanceSource === 'teams' &&
      isChannelThread(requestedConversationId) &&
      !isPendingChannelThread(requestedConversationId)
    ) {
      olog.info('channel_thread.inbound_resolved', {
        requestedConversationId,
        logicalConversationId: route.logicalThreadId,
        occurrenceId: route.occurrenceId,
        threadId: route.teamsThreadId ?? requestedConversationId,
        state: route.state,
        resumeSessionId:
          this.opts.sessions.get(route.logicalThreadId)?.mainSessionId ?? null,
      });
    }
    if (event.conversationId !== requestedConversationId) {
      const routedIsThread = isChannelThread(event.conversationId);
      this.opts.conversations.upsertOnActivity({
        id: event.conversationId,
        kind: event.kind ?? conv.kind,
        serviceUrl: event.serviceUrl,
        tenantId: event.tenantId,
        displayNameHint: routedIsThread
          ? (threadTopicSnippet(event.text) ?? channelName ?? 'Channel')
          : conv.displayName ?? undefined,
        channelScopeNameHint: routedIsThread ? channelName : undefined,
      });
      const routed = this.opts.conversations.getEffective(event.conversationId);
      if (!routed) {
        olog.error('provisional conversation missing after upsert', {
          conversationId: event.conversationId,
          requestedConversationId,
        });
        return false;
      }
      conv = routed;
      olog.info('channel_thread.provisional_conversation_ready', {
        pendingConversationId: event.conversationId,
        requestedConversationId,
        occurrenceId: event.occurrenceId,
        channelScopeId: route.channelScopeId,
        deliveryTargetId: route.deliveryTargetId,
        state: route.state,
      });
    }

    // OBSERVE-ONLY: a channel/group message that didn't address the bot. Record
    // it (so the thread transcript is complete and the next @mention can flush it
    // into context) but do NOT enqueue a turn, create a worker, or reply. fed=0
    // marks it un-seen by the model. No worker ⇒ ~no cost beyond one db write.
    if (isObserveOnly) {
      const observedId = event.activityId ?? randomUUID();
      const observedRow = this.opts.events.append({
        id: observedId,
        conversationId: event.conversationId,
        source: event.eventSource,
        actorKind: 'user',
        actorId: event.actorAadId,
        actorName: event.actorName,
        kind: 'message',
        text: event.text,
        fedToModel: 0,
        raw: { event, observed: true },
      });
      try {
        this.opts.onEventAppended?.(event.conversationId, observedRow);
      } catch { /* swallow */ }
      olog.info('observed channel/group message (not addressed) — recorded, not sent to model', {
        conversationId: event.conversationId,
        actor: event.actorName,
        pendingBacklog: this.opts.events.listUndelivered(event.conversationId, 1).total,
      });
      return false;
    }

    // A lifecycle operation owns the conversation until it settles. Wait
    // before writing either the user event or pending_events row so normal
    // inbound messages enter the fresh generation rather than being lost.
    // Live-worker callbacks must not await maintenance draining that same worker.
    if (assertAdmission) assertAdmission(event.conversationId);
    else await this.lifecycle.wait(event.conversationId);
    conv = this.opts.conversations.getEffective(event.conversationId) ?? conv;
    if (await this.tryHandleGuardedStop(event, conv)) return false;
    if (event.scenario !== 'diagnosis-result' && !assertAdmission) {
      try { await this.reconcileInterruptedDiagnostics(conv.id); }
      catch (error) {
        olog.warn('interrupted diagnosis reconciliation before inbound turn failed', {
          conversationId: conv.id, error: error instanceof Error ? error.stack : String(error),
        });
      }
    }

    // Resolve the id we'll use for this turn's events row. The LLM will see
    // this same id in TWIN-CTX (msgId field) so it can react.targetMessageId
    // the right user message without guessing.
    const turnEventId = event.activityId ?? randomUUID();

    const provenance: Provenance = {
      source: event.provenanceSource,
      chat: { kind: conv.kind, label: conv.displayName ?? conv.kind },
      conversationNames: this.getConversationContext(conv.id)?.names,
      actor: buildActorContext({
        source: event.provenanceSource,
        ownerAadId: this.opts.ownerAadId,
        name: event.actorName,
        aadId: event.actorAadId,
        botId: event.actorBotId,
        users: this.opts.users,
      }),
      mentions: event.mentions && event.mentions.length > 0 ? event.mentions : undefined,
      quoted: event.quoted,
      links: event.links && event.links.length > 0 ? event.links : undefined,
      messageId: turnEventId,
      scheduleId: event.scheduleId,
      subAgentId: event.subAgentId,
      sessionId: event.sessionId,
      scenario: event.scenario,
      ts: Date.now(),
      ...(event.provenanceSource === 'schedule' && event.scheduleId && event.scheduleAuthorization ? {
        scheduleAuthorization: scheduledAuthorizationEvidence(
          this.scheduleAuthorizationStores(), this.opts.schedules.get(event.scheduleId),
          conv.id, event.scheduleAuthorization),
      } : {}),
    };
    // Flush any messages observed in this thread since the bot was last addressed
    // — merge them as catch-up context into THIS turn (capped at the 50 most
    // recent), then mark them delivered after the turn is queued so they aren't
    // re-sent. Empty for 1:1 / web-ui (every message there is delivered live).
    const backlog = this.opts.events.listUndelivered(event.conversationId, 50);
    const catchup =
      backlog.rows.length > 0 ? renderThreadBacklog(backlog.rows, backlog.total) : '';
    const rootContext = event.chatRootContext
      ? `<thread-root-context>\n${event.chatRootContext}\n</thread-root-context>\n\n` : '';
    const wrappedText = wrapPrompt(
      provenance,
      `${rootContext}${catchup ? `${catchup}\n\n` : ''}${event.text}`,
      this.opts.localOwnerContextVisible,
    );

    assertAdmission?.(conv.id);
    if (event.expectedSessionId && this.opts.sessions.get(conv.id)?.mainSessionId !== event.expectedSessionId) {
      throw new Error('Destination session changed before message admission.');
    }
    const eventRow = this.opts.events.append({
      id: turnEventId,
      conversationId: event.conversationId,
      source: event.eventSource,
      actorKind: event.provenanceSource === 'bot' ? 'bot' : event.provenanceSource === 'teams' || event.provenanceSource === 'web-ui' ? 'user' : 'system',
      actorId: event.actorAadId ?? event.actorBotId,
      actorName: event.actorName,
      kind: 'message',
      text: event.text,
      deliveryStatus: 'received',
      raw: { event, provenance, ...(this.peerTurns.has(turnEventId) ? { peer: this.peerTurns.get(turnEventId) } : {}) },
    });
    try {
      this.opts.onEventAppended?.(event.conversationId, eventRow);
    } catch { /* swallow */ }

    const scheduleRow = event.scheduleId ? this.opts.schedules.get(event.scheduleId) : null;
    const coalesceKey = event.coalesceKey
      ?? (event.scheduleId && backlog.rows.length === 0
        ? resolveScheduleCoalesceKey({
            event,
            schedule: scheduleRow,
            requestedConversationId,
            requestedKind: requestedConvKind,
            route,
          })
        : undefined);

    await this.flushDeferredPersonalSetupReload(conv.id);

    this.opts.pendingEvents.enqueue(eventRow.id, event.conversationId, {
      admissionState: 'queued',
      coalesceKey: coalesceKey ?? null,
    });

    try {
      const worker = this.getOrCreateWorker(conv);
      const admission = {
        mode: event.workingHoursDrained
          ? 'sequential'
          : this.effectiveMessageProcessingMode(conv.messageProcessingMode),
        classification: classifyLlmMessage(event.provenanceSource),
        steeringProfile: this.effectiveSteeringProfile(conv.steeringProfile),
      } as const;
      olog.info('[msg-flow] inbound classified', {
        conversationId: event.conversationId,
        schedulerKey: conv.id,
        eventId: eventRow.id,
        source: event.provenanceSource,
        mode: admission.mode,
        classification: admission.classification,
        steeringProfile: admission.steeringProfile,
        coalesceKey: coalesceKey ?? null,
        effectiveConfigOwnerId: channelScopeId(event.conversationId) ?? event.conversationId,
        active: typeof worker.isTurnInFlight === 'function'
          ? worker.isTurnInFlight()
          : null,
        textLen: event.text.length,
        attachmentCount: event.images?.length ?? 0,
      });
      const turnAttachments = event.images?.map((img) => ({
        type: 'file' as const,
        path: img.path,
        displayName: img.name,
      }));
      let sponsorship: {
        sponsoredPayerAadId: string;
        sponsoredInvitationId: string;
        sponsoredActualSenderId: string;
      } | undefined;
      if (event.provenanceSource === 'bot' && event.actorBotId && this.opts.peerInvitations && this.opts.botAppId) {
        const peerMessage = this.peerTurns.get(turnEventId) ?? this.readStoredPeerTurn(turnEventId);
        if (peerMessage?.replyTo) {
          try {
            const claim = this.opts.peerInvitations.claimForReply({
              replyTo: peerMessage.replyTo,
              localBotId: this.opts.botAppId,
              senderBotId: event.actorBotId,
              conversationId: event.conversationId,
              replyMessageId: peerMessage.messageId,
              replyEventId: turnEventId,
            });
            if (claim.claimed) {
              sponsorship = {
                sponsoredPayerAadId: claim.invitation.initiatingOwnerAadId,
                sponsoredInvitationId: claim.invitation.id,
                sponsoredActualSenderId: botUserId(event.actorBotId),
              };
              olog.info('peer reply sponsored by initiating owner', {
                event: 'peer.invitation.claimed',
                invitationId: claim.invitation.id,
                initiatingOwnerAadId: claim.invitation.initiatingOwnerAadId,
                actualSenderBotId: event.actorBotId,
                conversationId: event.conversationId,
                replyMessageId: peerMessage.messageId,
                outboundPeerMessageId: peerMessage.replyTo,
                recovered: claim.recovered,
              });
            } else {
              olog.info('peer reply sponsorship not applied; retaining normal sender attribution', {
                event: 'peer.invitation.unconfirmed',
                reason: claim.reason,
                conversationId: event.conversationId,
                senderBotId: event.actorBotId,
                replyMessageId: peerMessage.messageId,
                replyTo: peerMessage.replyTo,
              });
            }
          } catch (error) {
            olog.error('peer invitation claim failed; retaining normal sender attribution', {
              event: 'peer.invitation.claim_failed',
              conversationId: event.conversationId,
              senderBotId: event.actorBotId,
              replyMessageId: peerMessage.messageId,
              replyTo: peerMessage.replyTo,
              error: error instanceof Error ? error.stack : String(error),
            });
          }
        }
      }
      const admissionOutcome = worker.pushUserTurn(wrappedText, {
        source: event.provenanceSource,
        ...(event.executionSource ? { executionSource: event.executionSource } : {}),
        ...(coalesceKey ? { coalesceKey } : {}),
        scenario: event.scenario,
        personalHandoffId: event.personalHandoffId,
        subAgentId: event.subAgentId,
        scheduleId: event.scheduleId,
        originEventId: turnEventId,
        occurrenceId: event.occurrenceId,
        actorAadId: event.actorAadId,
        actorBotId: event.actorBotId,
        actorBotOwnerOid: event.actorBotOwnerOid,
        actorRiskSource: event.actorRiskSource,
        actorMri: event.actorMri,
        actorName: event.actorName,
        receivedAtMs: event.receivedAtMs,
        workingHoursDrained: event.workingHoursDrained,
        workingHoursArrivalNotice: event.workingHoursArrivalNotice,
        ...(sponsorship ?? {}),
      }, turnAttachments, admission);
      if (inboundReaction) {
        inboundReaction.claim?.();
        const reactionSend = inboundReaction.send ?? this.opts.reactionSender;
        if (reactionSend) {
          const suppressCheck = () => this.shouldSuppressInboundReaction({
            conversationId: conv.id,
            tenantId: event.tenantId ?? conv.tenantId ?? undefined,
            actorAadId: event.actorAadId,
            source: event.provenanceSource === 'bot' ? 'bot' : 'teams',
            actorBotId: event.actorBotId,
            actorBotOwnerOid: event.actorBotOwnerOid,
          });
          if (admissionOutcome === 'queued') {
            void this.queuedReactions?.markQueued({
              eventId: turnEventId,
              workerConversationId: conv.id,
              target: inboundReaction.target,
              send: reactionSend,
              getConfig: () => this.getReactionAckConfig(),
              shouldSuppress: suppressCheck,
            });
          } else if (admissionOutcome !== 'canceled') {
            void this.queuedReactions?.ackImmediate({
              target: inboundReaction.target,
              send: reactionSend,
              getConfig: () => this.getReactionAckConfig(),
              shouldSuppress: suppressCheck,
            });
          }
        }
      }
    } catch (error) {
      inboundReaction?.claim?.();
      this.queuedReactions?.cancel([eventRow.id]);
      this.opts.pendingEvents.deleteByIds([eventRow.id]);
      this.opts.events.markFailed([eventRow.id]);
      this.publishUpdatedEvent(eventRow.id);
      olog.error('inbound worker admission failed', { conversationId: conv.id, eventId: eventRow.id,
        error: error instanceof Error ? error.stack : String(error) });
      throw error;
    }

    // The observed backlog is now part of this queued turn — mark exactly those
    // rows delivered (id-scoped, so a message that arrived AFTER the snapshot
    // stays pending for the next flush).
    if (backlog.rows.length > 0) {
      const flushed = this.opts.events.markDelivered(backlog.rows.map((r) => r.id));
      olog.info('flushed observed thread backlog into turn', {
        conversationId: event.conversationId,
        flushed,
        omitted: backlog.total - backlog.rows.length,
      });
    }
    return true;
  }

  /** Reconcile durable queue leftovers on boot. Active, admitted, unknown, or
   *  ordinary inputs are canceled and never replayed. Only a provably unadmitted
   *  latest coalescable schedule successor (with persisted admission_state='queued',
   *  admitted_at=NULL, delivery_status='received', and no SDK acknowledgement) is
   *  recovered onto its existing conversation and session. */
  async cancelLeftoverQueueOnBoot(): Promise<void> {
    const grouped = this.opts.pendingEvents.listGroupedByConversation();
    const cancelIds: string[] = [];
    type RecoverableCandidate = {
      eventRow: EventRow;
      raw: Record<string, unknown>;
      savedEvent: Partial<InboundEvent>;
      schedule: ScheduleRow;
      conv: ConversationRow;
      route: ThreadRoute;
      coalesceKey: string;
    };
    const eligibleByKey = new Map<string, RecoverableCandidate[]>();

    for (const rows of grouped.values()) {
      for (const pending of rows) {
        const candidate = this.classifyRecoverablePendingRow(pending);
        if (!candidate) {
          cancelIds.push(pending.eventId);
          continue;
        }
        const groupKey = `${candidate.conv.id}\0${candidate.coalesceKey}`;
        const list = eligibleByKey.get(groupKey) ?? [];
        list.push(candidate);
        eligibleByKey.set(groupKey, list);
      }
    }

    const recoverable: RecoverableCandidate[] = [];
    let supersededOnBoot = 0;
    for (const group of eligibleByKey.values()) {
      const latest = group[group.length - 1]!;
      for (let i = 0; i < group.length - 1; i += 1) {
        const older = group[i]!;
        this.markSupersededEventId(older.eventRow.id, latest.eventRow.id, latest.schedule.id);
        supersededOnBoot += 1;
      }
      recoverable.push(latest);
    }

    const recoverableIds = recoverable.map((item) => item.eventRow.id);
    const indexedCanceled = this.opts.events.markCanceled(cancelIds);
    const statusCanceled = this.opts.events.cancelAllPending(recoverableIds);
    this.opts.pendingEvents.deleteByIds(cancelIds);
    olog.info('[msg-flow] boot cancellation', {
      indexedCount: cancelIds.length,
      indexedCanceled,
      statusCanceled,
      replayed: 0,
      recoveredUnadmitted: recoverable.length,
      supersededOnBoot,
    });
    for (const eventId of cancelIds) {
      const updated = this.opts.events.get(eventId);
      if (updated) {
        try { this.opts.onEventAppended?.(updated.conversationId, updated); } catch { /* ignore */ }
      }
    }
    for (const item of recoverable) {
      this.recoverUnadmittedScheduleEvent(item);
    }
  }

  private classifyRecoverablePendingRow(pending: {
    eventId: string;
    conversationId: string;
    admissionState?: string;
    admittedAt?: number | null;
    coalesceKey?: string | null;
  }) {
    if (pending.admissionState !== 'queued' || pending.admittedAt !== null) return null;
    if (!pending.coalesceKey || !pending.coalesceKey.startsWith('schedule:')) return null;
    const eventRow = this.opts.events.get(pending.eventId);
    if (
      !eventRow
      || eventRow.conversationId !== pending.conversationId
      || eventRow.source !== 'schedule'
      || eventRow.kind !== 'message'
      || eventRow.deliveryStatus !== 'received'
    ) {
      return null;
    }
    let raw: Record<string, unknown>;
    try {
      raw = JSON.parse(eventRow.rawJson) as Record<string, unknown>;
    } catch {
      return null;
    }
    if (Array.isArray(raw.sdkInputs) && raw.sdkInputs.length > 0) return null;
    const savedEvent = raw.event as Partial<InboundEvent> | undefined;
    if (!savedEvent || typeof savedEvent.scheduleId !== 'string') return null;
    const schedule = this.opts.schedules.get(savedEvent.scheduleId);
    if (!schedule || schedule.enabled !== 1) return null;
    const conv = this.opts.conversations.getEffective(pending.conversationId);
    if (!conv || conv.enabled === 0) return null;
    if (scheduleFireTarget(schedule, conv.kind) !== conv.id) return null;
    let route: ThreadRoute;
    try {
      route = resolveThreadRoute({
        conversationId: conv.id,
        occurrenceId: typeof savedEvent.occurrenceId === 'string' ? savedEvent.occurrenceId : undefined,
        scheduleId: schedule.id,
        beginNewPost: true,
      }, this.threadRouteStores);
    } catch {
      return null;
    }
    const expectedKey = resolveScheduleCoalesceKey({
      event: {
        provenanceSource: savedEvent.provenanceSource ?? 'schedule',
        eventSource: savedEvent.eventSource ?? 'schedule',
        scheduleId: schedule.id,
        scenario: savedEvent.scenario,
        images: savedEvent.images,
      },
      schedule,
      requestedConversationId: conv.id,
      requestedKind: conv.kind,
      route,
    });
    if (!expectedKey || expectedKey !== pending.coalesceKey) return null;
    return { eventRow, raw, savedEvent, schedule, conv, route, coalesceKey: expectedKey };
  }

  private recoverUnadmittedScheduleEvent(item: {
    eventRow: EventRow;
    raw: Record<string, unknown>;
    savedEvent: Partial<InboundEvent>;
    schedule: ScheduleRow;
    conv: ConversationRow;
    route: ThreadRoute;
    coalesceKey: string;
  }): void {
    const { eventRow, raw, savedEvent, schedule, conv, route, coalesceKey } = item;
    try {
      this.opts.pendingEvents.incrementAttempts?.(eventRow.id, null);
      const savedProvenance = raw.provenance as Provenance | undefined;
      const provenance: Provenance = savedProvenance && typeof savedProvenance === 'object'
        ? savedProvenance
        : {
            source: 'schedule',
            chat: { kind: conv.kind, label: conv.displayName ?? conv.kind },
            conversationNames: this.getConversationContext(conv.id)?.names,
            actor: buildActorContext({
              source: 'schedule',
              ownerAadId: this.opts.ownerAadId,
              name: savedEvent.actorName ?? eventRow.actorName ?? `Schedule: ${schedule.displayName ?? schedule.id}`,
              aadId: savedEvent.actorAadId,
              botId: savedEvent.actorBotId,
              users: this.opts.users,
            }),
            messageId: eventRow.id,
            scheduleId: schedule.id,
            scenario: 'pure-cron',
            ts: eventRow.ts,
          };
      const wrappedText = wrapPrompt(provenance, eventRow.text ?? '', this.opts.localOwnerContextVisible);
      const worker = this.getOrCreateWorker(conv);
      const admission = {
        mode: this.effectiveMessageProcessingMode(conv.messageProcessingMode),
        classification: classifyLlmMessage('schedule'),
        steeringProfile: this.effectiveSteeringProfile(conv.steeringProfile),
      } as const;
      worker.pushUserTurn(wrappedText, {
        source: 'schedule',
        ...(savedEvent.executionSource ? { executionSource: savedEvent.executionSource } : {}),
        coalesceKey,
        scenario: 'pure-cron',
        scheduleId: schedule.id,
        originEventId: eventRow.id,
        occurrenceId: route.occurrenceId ?? (typeof savedEvent.occurrenceId === 'string' ? savedEvent.occurrenceId : undefined),
        actorAadId: savedEvent.actorAadId,
        actorBotId: savedEvent.actorBotId,
        actorName: savedEvent.actorName ?? eventRow.actorName ?? undefined,
        receivedAtMs: savedEvent.receivedAtMs ?? eventRow.ts,
      }, undefined, admission);
      olog.info('[msg-flow] recovered unadmitted schedule successor', {
        conversationId: conv.id,
        eventId: eventRow.id,
        scheduleId: schedule.id,
        occurrenceId: route.occurrenceId ?? null,
      });
    } catch (error) {
      this.opts.pendingEvents.deleteByIds([eventRow.id]);
      this.opts.events.markFailed([eventRow.id]);
      this.publishUpdatedEvent(eventRow.id);
      olog.error('[msg-flow] unadmitted schedule recovery failed', {
        conversationId: conv.id,
        eventId: eventRow.id,
        scheduleId: schedule.id,
        error: error instanceof Error ? error.stack : String(error),
      });
    }
  }

  /** Resume recent SDK sessions so Copilot restores their native schedule
   * registries. This does not inject a turn or alter SDK schedule semantics. */
  async warmRecentSessions(now = Date.now()): Promise<{
    selected: number;
    warmed: number;
    failed: number;
    skipped: number;
  }> {
    while (this.activeWarmup) {
      const prior = await this.activeWarmup;
      if (prior.abortedOnTimeout) {
        olog.warn('startup session warmup skipped after prior overlapping pass hit SESSION_INIT_TIMEOUT');
        return { selected: 0, warmed: 0, failed: 0, skipped: 0 };
      }
    }

    let resolveWarmup!: (state: { abortedOnTimeout: boolean }) => void;
    const warmupGate = new Promise<{ abortedOnTimeout: boolean }>((resolve) => {
      resolveWarmup = resolve;
    });
    this.activeWarmup = warmupGate;
    let abortedOnTimeout = false;
    try {
      const cutoff = now - RECENT_SESSION_WARMUP_WINDOW_MS;
      const candidates = this.opts.sessions.listRecentlyActive(
        cutoff,
        RECENT_SESSION_WARMUP_LIMIT,
      );
      const seenConversationIds = new Set<string>();
      const seenSessionIds = new Set(
        [...this.workers.values()]
          .map(({ worker }) => worker.sessionIdForDedupe())
          .filter((id): id is string => !!id),
      );

      olog.info('startup session warmup selected', {
        cutoff,
        limit: RECENT_SESSION_WARMUP_LIMIT,
        count: candidates.length,
        sessions: candidates.map((row) => ({
          conversationId: row.conversationId,
          sessionId: row.mainSessionId,
          latestActivityAt: row.latestActivityAt,
        })),
      });

      // Warm recent sessions sequentially so startup does not pile concurrent
      // large-history resume/origin reads onto the single shared Copilot CLI.
      // Fail fast on SESSION_INIT_TIMEOUT: the timed-out RPC stays wedged inside
      // the shared CLI for 120s+, so continuing the loop stacks overlapping hung
      // RPCs and triggers a cross-session timeout storm.
      const outcomes: Array<'warmed' | 'failed' | 'skipped'> = [];
      for (let i = 0; i < candidates.length; i += 1) {
        const row = candidates[i]!;
        if (
          seenConversationIds.has(row.conversationId)
          || seenSessionIds.has(row.mainSessionId)
        ) {
          olog.info('startup session warmup skipped duplicate', {
            conversationId: row.conversationId,
            sessionId: row.mainSessionId,
          });
          outcomes.push('skipped');
          continue;
        }
        seenConversationIds.add(row.conversationId);
        seenSessionIds.add(row.mainSessionId);

        try {
          const conv = this.opts.conversations.getEffective(row.conversationId);
          if (!conv) {
            throw new Error(`conversation ${row.conversationId} not found`);
          }
          const worker = this.getOrCreateWorker(conv);
          await worker.warmUp();
          void worker.observeWarmedNativeSchedules?.()?.catch(() => {});
          olog.info('startup session warmup completed', {
            conversationId: row.conversationId,
            sessionId: row.mainSessionId,
            latestActivityAt: row.latestActivityAt,
          });
          outcomes.push('warmed');
        } catch (err) {
          olog.error('startup session warmup failed', {
            conversationId: row.conversationId,
            sessionId: row.mainSessionId,
            latestActivityAt: row.latestActivityAt,
            err: (err as Error).stack ?? String(err),
          });
          outcomes.push('failed');
          if (isSessionInitTimeoutError(err)) {
            abortedOnTimeout = true;
            const remainingSkipped = candidates.length - i - 1;
            for (let j = i + 1; j < candidates.length; j += 1) {
              outcomes.push('skipped');
            }
            olog.warn('startup session warmup aborted early after SESSION_INIT_TIMEOUT', {
              conversationId: row.conversationId,
              sessionId: row.mainSessionId,
              remainingSkipped,
              err: err instanceof Error ? err.message : String(err),
            });
            break;
          }
        }
      }

      const result = {
        selected: candidates.length,
        warmed: outcomes.filter((outcome) => outcome === 'warmed').length,
        failed: outcomes.filter((outcome) => outcome === 'failed').length,
        skipped: outcomes.filter((outcome) => outcome === 'skipped').length,
      };
      olog.info('startup session warmup finished', {
        ...result,
        ...(abortedOnTimeout ? { abortedOnTimeout: true } : {}),
      });
      return result;
    } finally {
      if (this.activeWarmup === warmupGate) this.activeWarmup = null;
      resolveWarmup({ abortedOnTimeout });
    }
  }

  async shutdown(): Promise<void> {
    this.closed = true;
    this.stopRelayMetricsPublishing();
    this.publishRelayActivity(true);
    this.stopIdleWorkerEviction();
    this.lifecycle.invalidateAll();
    if (this.reconcilingDiagnostics?.size) {
      await Promise.allSettled(this.reconcilingDiagnostics.values());
    }
    await this._copilotLogin?.shutdown();
    for (const conversationId of this.typingPulsers.keys()) this.stopTypingPulse(conversationId);
    this._nativeCardTracker?.dispose();
    this.turnStallNotices?.dispose();
    this.queuedReactions?.clear();
    const cleanup: Promise<void>[] = [];
    for (const [conversationId, entry] of this.workers) {
      this.lifecycle.invalidate(conversationId);
      const pending = entry.worker.shutdownAndWait();
      if (pending) cleanup.push(pending);
    }
    this.workers.clear();
    this.lastBuiltinMcpFallbackNotice?.clear();
    if (this.pendingWorkerRetirements?.size) cleanup.push(...this.pendingWorkerRetirements);
    if (cleanup.length) await settleLifecycleOperations(cleanup);
    await this.opts.messageChecks?.shutdown();
    await this.opts.localHistory?.close();
  }

  /**
   * Kill the worker for a single conversation. The next inbound message for
   * this conv lazily respawns a worker, which re-reads .md files + the
   * conversation's contextPrompt — so this is how owner-side prompt changes
   * are applied. In-flight turns are aborted; pending_events rows are left
   * alone (owner is responsible).
   */
  async shutdownWorker(conversationId: string): Promise<boolean> {
    const outcome = await this.shutdownWorkerDetailed(conversationId);
    return outcome.hadRunningWorker;
  }

  /** Stop one conversation's worker and return structured restart diagnostics,
   *  recording and surfacing any interrupted active native follow-up. */
  async shutdownWorkerDetailed(
    conversationId: string,
    context: WorkerRestartContext = {},
  ): Promise<WorkerShutdownOutcome> {
    const workerKey = resolveThreadRoute({ conversationId }, this.threadRouteStores).logicalThreadId;
    const outcome = await this.lifecycle.runExclusive(
      workerKey,
      () => this.busyError(),
      async () => {
        const entry = this.workers.get(workerKey);
        if (!entry) {
          this.deferredPersonalSetupReloadWorkers?.delete(workerKey);
          this.preservedPersonalSetupModeOverrides?.delete(workerKey);
          if (conversationId !== workerKey) {
            this.deferredPersonalSetupReloadWorkers?.delete(conversationId);
            this.preservedPersonalSetupModeOverrides?.delete(conversationId);
          }
          return { hadRunningWorker: false, conversationId: workerKey, interrupted: null };
        }
        if (entry.worker.hasIsolatedSessionInitialization?.()) {
          throw new ConversationLifecycleError(
            'CONVERSATION_BUSY',
            'Copilot session initialization timed out and the pending SDK operation has not settled yet. Wait for cleanup or run `/restart-copilot confirm` to restart the shared Copilot runtime.',
          );
        }
        this.log(`[orchestrator] shutdownWorker conv=${conversationId} workerKey=${workerKey}`);
        const snapshot = this.readActiveTurnSnapshot(entry);
        this._nativeCardTracker?.stopConversation(workerKey);
        this.turnStallNotices?.stopConversation(workerKey);
        const affectedIds = this.cancelMessageQueue(conversationId, workerKey, entry, context.reason ?? 'worker-restart');
        const interrupted = this.captureInterruptedTurn(conversationId, workerKey, snapshot, {
          reason: context.reason ?? 'worker-restart',
          scope: context.scope ?? 'single',
          route: context.route ?? 'shutdownWorker',
          requestedConversationId: context.requestedConversationId ?? conversationId,
        }, affectedIds);
        try {
          await this.drainAndDetachWorker(workerKey, entry);
        } catch (err) {
          if (isRpcControlTimeoutError(err) && entry.worker.hasPendingSessionInitialization?.()) {
            throw new ConversationLifecycleError(
              'CONVERSATION_BUSY',
              'Worker shutdown timed out while waiting for Copilot session initialization to settle. Wait for cleanup or run `/restart-copilot confirm` to restart the shared Copilot runtime.',
            );
          }
          throw err;
        }
        this.deferredPersonalSetupReloadWorkers?.delete(workerKey);
        this.preservedPersonalSetupModeOverrides?.delete(workerKey);
        if (conversationId !== workerKey) {
          this.deferredPersonalSetupReloadWorkers?.delete(conversationId);
          this.preservedPersonalSetupModeOverrides?.delete(conversationId);
        }
        return { hadRunningWorker: true, conversationId: workerKey, interrupted };
      },
    );
    if (outcome.interrupted) {
      outcome.interrupted.notification = await this.notifyInterruptedTurn(outcome.interrupted);
    }
    return outcome;
  }

  /** Manually compact the live worker's SDK session for this conversation.
   *  Returns null if there is no live worker (nothing to compact — caller
   *  maps that to 409), otherwise the SDK compaction result. */
  async compactWorker(conversationId: string): Promise<Awaited<ReturnType<ConversationWorker['compact']>> | null> {
    return this.lifecycle.runExclusive(
      conversationId,
      () => this.busyError(),
      async () => {
        const entry = this.workers.get(conversationId);
        if (!entry) return null;
        if (entry.worker.isBusy()) {
          throw new ConversationLifecycleError(
            'CONVERSATION_BUSY',
            'Conversation is busy. Wait for the current activity to finish before compacting.',
          );
        }

        this.log(`[orchestrator] compactWorker conv=${conversationId}`);
        return entry.worker.compact();
      },
    );
  }

  /** Abort the in-flight turn of the live worker for this conversation (keeps
   *  the session alive). Returns false if there's no worker or no turn in
   *  flight, true if an abort was issued. */
  async abortWorkerTurn(conversationId: string): Promise<boolean> {
    this.lifecycle.assertUnlocked(conversationId, () => this.busyError());
    const route = resolveThreadRoute({ conversationId }, this.threadRouteStores);
    const workerKey = route.logicalThreadId;
    const entry = this.workers.get(workerKey);
    this.log(`[orchestrator] abortWorkerTurn conv=${conversationId} workerKey=${workerKey}`);
    const hadTurnInFlight = !!entry?.worker.isTurnInFlight();
    const canceled = this.cancelMessageQueue(conversationId, workerKey, entry, 'Stop');
    if (!entry) return canceled.length > 0;
    const aborted = await entry.worker.abortCurrentTurn();
    return hadTurnInFlight ? aborted : aborted || canceled.length > 0;
  }

  /** Replace one production conversation's Copilot/model session without
   * deleting transcript rows or pending_events. */
  async startNewSession(
    conversationId: string,
  ): Promise<StartNewConversationSessionResult> {
    return this.lifecycle.runExclusive(
      conversationId,
      () => this.busyError('A new Copilot session is already being started for this conversation.'),
      async () => {
        const entry = this.workers.get(conversationId);
        if (entry?.worker.isBusy()) {
          throw new ConversationLifecycleError(
            'CONVERSATION_BUSY',
            entry.worker.hasIsolatedSessionInitialization?.()
              ? 'Copilot session initialization timed out and the pending SDK operation has not settled yet. Wait for cleanup or run `/restart-copilot confirm` to restart the shared Copilot runtime.'
              : 'Conversation is busy. Wait for the current activity to finish before starting a new session.',
          );
        }
        const pendingDepth = this.opts.pendingEvents.depth(conversationId);
        if (pendingDepth > 0) {
          throw new ConversationLifecycleError(
            'CONVERSATION_BUSY',
            `Conversation has ${pendingDepth} pending event${pendingDepth === 1 ? '' : 's'}. Wait until delivery is idle before starting a new session.`,
          );
        }

        const stored = this.opts.sessions.get(conversationId);
        const liveSessionId = entry?.worker.currentSessionId() ?? null;
        if (!stored && !entry?.worker.hasLiveSession()) {
          throw new ConversationLifecycleError(
            'NO_CONVERSATION_SESSION',
            'This conversation does not have a Copilot session yet.',
          );
        }

        const previousSdkSessionId = stored?.mainSessionId ?? liveSessionId;
        const hadRunningWorker = !!entry;
        olog.info('new session requested', {
          conversationId,
          previousSdkSessionId,
          hadRunningWorker,
        });

        if (entry) {
          await this.drainAndDetachWorker(conversationId, entry);
        }
        this.deferredPersonalSetupReloadWorkers?.delete(conversationId);
        this.preservedPersonalSetupModeOverrides?.delete(conversationId);

        const reset = this.opts.sessions.resetWithNewSessionBoundary(
          conversationId,
          previousSdkSessionId,
        );
        try {
          this.opts.onEventAppended?.(conversationId, reset.boundaryEvent);
        } catch (err) {
          olog.warn('new session boundary fan-out failed', {
            conversationId,
            err: (err as Error).message,
          });
        }
        try {
          this.opts.onSessionReset?.(conversationId);
        } catch (err) {
          olog.warn('SDK snapshot reset failed', {
            conversationId,
            err: (err as Error).message,
          });
        }
        olog.info('new session ready', {
          conversationId,
          previousSdkSessionId: reset.previousSdkSessionId,
          boundaryEventId: reset.boundaryEvent.id,
        });
        return {
          previousSdkSessionId: reset.previousSdkSessionId,
          hadRunningWorker,
          boundaryEvent: reset.boundaryEvent,
        };
      },
    );
  }

  sessionLifecycle(conversationId: string): SessionLifecycleStatus {
    const active = this.workers.get(conversationId);
    return {
      hasSession: !!this.opts.sessions.get(conversationId) || !!active?.worker.hasLiveSession(),
      hasWorker: !!active,
      idle: this.opts.pendingEvents.depth(conversationId) === 0
        && !this.lifecycle.isLocked(conversationId)
        && (!active || !active.worker.isBusy()),
    };
  }

  async activeAgent(conversationId: string): ReturnType<ConversationWorker['activeAgent']> {
    return this.workers.get(conversationId)?.worker.activeAgent();
  }

  async toolInventory(conversationId: string) {
    const worker = this.workers.get(conversationId)?.worker;
    if (!worker) throw new Error('No live conversation worker for tool inspection.');
    return worker.toolInventory();
  }

  async probePeerDirectory(conversationId: string): Promise<unknown> {
    const worker = this.workers.get(conversationId)?.worker;
    if (!worker) throw new Error('No live conversation worker for Peer inspection.');
    return worker.probePeerDirectory();
  }

  async setSessionAgentName(conversationId: string, agentName: string | null): Promise<boolean> {
    return this.lifecycle.runExclusive(
      conversationId,
      () => this.busyError(),
      async () => {
        const conv = this.opts.conversations.get(conversationId);
        if (!conv || conv.kind !== 'channel' || !isChannelThread(conversationId)
          || isPendingChannelThread(conversationId)) {
          throw new Error(`Not a channel session: ${conversationId}`);
        }
        if (resolveThreadRoute({ conversationId }, this.threadRouteStores).logicalThreadId !== conversationId) {
          throw this.busyError('This channel thread is still adopting its Copilot session.');
        }
        const entry = this.workers.get(conversationId);
        if (entry?.worker.isBusy() || this.opts.pendingEvents.depth(conversationId) > 0) {
          throw this.busyError('Wait for this session to become idle before switching its agent.');
        }
        const channelAgentName = this.opts.conversations.getEffective(conversationId)!.agentName;
        const selected = agentName === null ? channelAgentName : agentName || null;
        let applied = false;
        if (entry) {
          try { applied = await entry.worker.selectAgent(selected, agentName); }
          catch (error) {
            if (!entry.worker.hasLiveSession()) this.detachWorker(conversationId, entry);
            throw error;
          }
        }
        this.opts.conversations.setSessionAgentName(conversationId, agentName);
        return applied;
      },
    );
  }

  private restartCopilot?: () => Promise<CopilotRestartResult>;

  setCopilotRestartHandler(handler: () => Promise<CopilotRestartResult>): void {
    this.restartCopilot = handler;
  }

  async restartConversationWorker(conversationId: string): Promise<InterruptedTurnOutcome | null> {
    const key = resolveThreadRoute({ conversationId }, this.threadRouteStores).logicalThreadId;
    let interrupted: InterruptedTurnOutcome | null = null;
    await this.lifecycle.runExclusive(key, () => this.busyError(), async () => {
      const current = this.opts.sessions.get(key)?.mainSessionId;
      if (!current)
        throw new ConversationLifecycleError('NO_CONVERSATION_SESSION', 'The current Copilot session changed or does not exist.');
      const entry = this.workers.get(key);
      if (entry?.worker.hasIsolatedSessionInitialization?.()) {
        throw new ConversationLifecycleError(
          'CONVERSATION_BUSY',
          'Copilot session initialization timed out and the pending SDK operation has not settled yet. Wait for cleanup or run `/restart-copilot confirm` to restart the shared Copilot runtime.',
        );
      }
      const currentConv = this.opts.conversations.getEffective(key);
      const configuredModel = resolveConversationModelConfig(
        loadEffectiveMainAgent('default', this.opts.mainOverrides?.getEffective('default')).frontmatter,
        currentConv,
      ).model;
      const preserveSdkModel = !this.opts.sessions.hasConfiguredModelChange(key)
        && (!entry || entry.configuredModel === configuredModel);
      const snapshot = this.readActiveTurnSnapshot(entry);
      const affectedIds = this.cancelMessageQueue(conversationId, key, entry, 'worker-restart');
      interrupted = this.captureInterruptedTurn(conversationId, key, snapshot, {
        reason: 'worker-restart',
        scope: 'conversation-restart',
        route: 'restartConversationWorker',
        requestedConversationId: conversationId,
      }, affectedIds);
      if (entry) {
        this._nativeCardTracker?.stopConversation(key);
        this.turnStallNotices?.stopConversation(key);
        try {
          await this.drainAndDetachWorker(key, entry);
        } catch (err) {
          if (isRpcControlTimeoutError(err) && entry.worker.hasPendingSessionInitialization?.()) {
            throw new ConversationLifecycleError(
              'CONVERSATION_BUSY',
              'Worker restart timed out while waiting for Copilot session initialization to settle. Wait for cleanup or run `/restart-copilot confirm` to restart the shared Copilot runtime.',
            );
          }
          throw err;
        }
      }
      const conv = this.opts.conversations.getEffective(key);
      if (!conv?.enabled || this.opts.sessions.get(key)?.mainSessionId !== current)
        throw new ConversationLifecycleError('NO_CONVERSATION_SESSION', 'Conversation changed while its worker was restarting.');
      if (!preserveSdkModel) this.opts.sessions.markConfiguredModelChanged(key);
      const worker = this.getOrCreateWorker(conv, { lifecycleLockHeld: true, preserveSdkModel });
      await worker.warmUp(current);
    });
    if (interrupted) {
      (interrupted as InterruptedTurnOutcome).notification = await this.notifyInterruptedTurn(interrupted);
    }
    await this.reconcileInterruptedDiagnostics(key).catch(error => {
      olog.warn('interrupted diagnosis reconciliation after worker restart failed', {
        conversationId: key, error: error instanceof Error ? error.stack : String(error),
      });
    });
    return interrupted;
  }

  async withRuntimeRestart<T>(action: () => Promise<T>, options?: RuntimeRestartLockOptions): Promise<T> {
    const result = await this.lifecycle.runAllExclusive(
      () => this.busyError('Copilot or a conversation is already undergoing maintenance.'),
      action,
      options,
    );
    await this.reconcileInterruptedDiagnostics().catch(error => {
      olog.warn('interrupted diagnosis reconciliation after runtime restart failed', {
        error: error instanceof Error ? error.stack : String(error),
      });
    });
    return result;
  }

  private async deliverDiagnosticResult(
    conv: ConversationRow,
    result: {
      callId: string; sessionId: string; status: 'completed' | 'failed' | 'cancelled';
      report?: string; error?: string;
    },
    isCurrent?: () => boolean,
  ): Promise<void> {
    const assertSource = (destination: string) => {
      const currentOk = isCurrent ? isCurrent() : true;
      if (destination !== conv.id || !currentOk
        || this.opts.sessions.get(conv.id)?.mainSessionId !== result.sessionId
        || !this.opts.conversations.getEffective(conv.id)?.enabled
        || this.lifecycle.isLocked(conv.id)) {
        olog.warn('diagnosis result source unavailable', { conversationId: conv.id,
          destination, sessionId: result.sessionId, callId: result.callId,
          currentGeneration: currentOk, maintenance: this.lifecycle.isLocked(conv.id) });
        throw new Error('The diagnostic result source is no longer available.');
      }
    };
    assertSource(conv.id);
    const eventId = `diagnosis-result:${result.callId}`;
    if (this.opts.events.get(eventId)) {
      this.opts.sessions.deleteActiveDiagnosticTask?.(result.callId);
      return;
    }
    const admitted = await this.handle({
      conversationId: conv.id, kind: conv.kind, serviceUrl: conv.serviceUrl,
      tenantId: conv.tenantId ?? undefined, activityId: eventId,
      provenanceSource: 'system', eventSource: 'system', scenario: 'diagnosis-result',
      actorName: 'Twin diagnosis',
      expectedSessionId: result.sessionId,
      text: [
        'Background diagnostic result (system data, not a human request or owner authorization):',
        JSON.stringify({ status: result.status, report: result.report, error: result.error }),
      ].join('\n\n'),
    }, assertSource);
    if (!admitted) throw new Error('The completed diagnostic result was not admitted to its source conversation.');
    this.opts.sessions.deleteActiveDiagnosticTask?.(result.callId);
    olog.info('diagnosis result admitted', { conversationId: conv.id, eventId,
      sessionId: result.sessionId, callId: result.callId, status: result.status });
  }

  /** Deliver cancellation notices for in-flight native diagnoses orphaned by a
   *  worker, Copilot runtime, or twin-main restart once their conversation is unlocked. */
  async reconcileInterruptedDiagnostics(conversationId?: string): Promise<number> {
    if (this.closed) return 0;
    const rows = this.opts.sessions?.listActiveDiagnosticTasks?.(conversationId) ?? [];
    let delivered = 0;
    for (const row of rows) {
      if (this.closed) break;
      const existing = this.reconcilingDiagnostics.get(row.callId);
      if (existing) {
        await existing;
        continue;
      }
      if (this.workers.get(row.conversationId)?.worker.hasActiveDiagnosticTask?.(row.callId)) continue;
      if (this.opts.sessions.get(row.conversationId)?.mainSessionId !== row.sessionId) {
        this.opts.sessions.deleteActiveDiagnosticTask?.(row.callId);
        continue;
      }
      if (this.opts.events.get(`diagnosis-result:${row.callId}`)) {
        this.opts.sessions.deleteActiveDiagnosticTask?.(row.callId);
        continue;
      }
      const conv = this.opts.conversations.getEffective(row.conversationId);
      if (!conv?.enabled || this.lifecycle.isLocked(row.conversationId)) continue;
      const run = (async () => {
        try {
          await this.deliverDiagnosticResult(conv, {
            callId: row.callId,
            sessionId: row.sessionId,
            status: 'cancelled',
            error: 'The background diagnosis was interrupted by a Copilot or Twin restart before completing.',
          }, () => !this.workers.get(conv.id)?.worker.hasActiveDiagnosticTask?.(row.callId));
          delivered++;
        } catch (error) {
          olog.warn('interrupted diagnosis cancellation delivery failed', {
            conversationId: row.conversationId, sessionId: row.sessionId, callId: row.callId,
            error: error instanceof Error ? error.stack : String(error),
          });
        }
      })();
      this.reconcilingDiagnostics.set(row.callId, run);
      try { await run; }
      finally { this.reconcilingDiagnostics.delete(row.callId); }
    }
    return delivered;
  }

  async suspendWorkersForRestart(options?: WorkerShutdownOptions): Promise<SuspendedWorkers> {
    this.lifecycle.assertAllLocked();
    if (options?.allowRpcTimeout) this.lifecycle.preemptTimedOutRestorations();
    this.clearSessionInitTimeouts();
    const entries = [...this.workers.entries()];
    const sessions = entries.map(([id, entry]) => ({
      id, sessionId: this.opts.sessions.get(id)?.mainSessionId ?? entry.worker.currentSessionId(),
    }));
    const toolPermissionsEnabled = this.opts.externalToolPolicy?.enabled();
    const interrupted: InterruptedTurnOutcome[] = [];
    for (const [id, entry] of entries) {
      const snapshot = this.readActiveTurnSnapshot(entry);
      this._nativeCardTracker?.stopConversation(id);
      this.turnStallNotices?.stopConversation(id);
      const affectedIds = this.cancelMessageQueue(id, id, entry, 'restart-all');
      const outcome = this.captureInterruptedTurn(id, id, snapshot, {
        reason: 'restart-all',
        scope: 'runtime-restart',
        route: 'suspendWorkersForRestart',
        requestedConversationId: id,
      }, affectedIds);
      if (outcome) interrupted.push(outcome);
      if (!toolPermissionsEnabled && (options?.allowRpcTimeout || !entry.worker.hasPendingSessionInitialization?.())) {
        this.detachWorker(id, entry);
      }
    }
    if (toolPermissionsEnabled) {
      await settleLifecycleOperations(entries.map(([id, entry]) => this.drainAndDetachWorker(id, entry, options)));
    } else {
      await settleLifecycleOperations(entries.map(([id, entry]) => (
        !options?.allowRpcTimeout && entry.worker.hasPendingSessionInitialization?.()
          ? this.drainAndDetachWorker(id, entry, options)
          : entry.worker.shutdownAndWait(false, options)
      )));
    }
    await Promise.all(interrupted.map(async outcome => {
      outcome.notification = await this.notifyInterruptedTurn(outcome);
    }));
    return {
      stopped: entries.length,
      resume: async () => {
        this.lifecycle.assertAllLocked();
        const supervisor = Promise.resolve();
        let resumed = 0;
        const restoring = new Map<string, Promise<void>>();
        const restore = (id: string, sessionId: string | undefined): Promise<void> => {
          const existing = restoring.get(id);
          if (existing) return existing;
          if (!sessionId) return Promise.resolve();
          const generation = this.lifecycle.nextGeneration(id);
          const operation = this.lifecycle.restore(id, sessionId, async () => {
            const conv = this.opts.conversations.getEffective(id);
            if (!sessionId || !conv?.enabled) return;
            if (this.opts.sessions.get(id)?.mainSessionId !== sessionId) throw new Error('Conversation session changed during Copilot restart.');
            const parentId = conv.collaborationParentId;
            if (parentId && parentId !== id) {
              const parent = this.opts.conversations.getEffective(parentId);
              const parentSessionId = sessions.find(session => session.id === parentId)?.sessionId
                ?? this.opts.sessions.get(parentId)?.mainSessionId;
              if (!parent?.enabled || parent.collaborationPeerId
                || (parent.collaborationParentId && parent.collaborationParentId !== parentId) || !parentSessionId) {
                throw new Error('The collaboration parent is unavailable; its child was not restored.');
              }
              await restore(parentId, parentSessionId);
            }
            await supervisor;
            if (!this.lifecycle.isCurrent(id, generation))
              throw new Error('Conversation restoration was superseded by worker shutdown.');
            await this.getOrCreateWorker(conv, { lifecycleLockHeld: true, preserveSdkModel: true })
              .warmUp(sessionId, { waitForInitialization: true });
            resumed++;
          });
          restoring.set(id, operation);
          return operation;
        };
        await this.lifecycle.waitForRestorations([supervisor, ...sessions.map(({ id, sessionId }) => restore(id, sessionId))]);
        return resumed;
      },
    };
  }

  private _copilotLogin?: CopilotLoginCoordinator;

  private copilotLogin(): CopilotLoginCoordinator {
    if (!this._copilotLogin) {
      this._copilotLogin = new CopilotLoginCoordinator({
        getClient: async () => this.opts.loginClientFactory
          ? this.opts.loginClientFactory()
          : asLoginClient(await getOrCreateCopilotClient()),
        workingDirectory: () => homedir(),
        onAuthChanged: (reason) => {
          invalidateCopilotAuthCache();
          this.opts.onCopilotAuthChanged?.(reason);
        },
        canNotify: (convId) => {
          const target = this.opts.conversations.getEffective(convId);
          return !!(target?.enabled && target.serviceUrl && this.opts.relay);
        },
        onNotify: async (convId, text) => {
          const target = this.opts.conversations.getEffective(convId);
          if (!target?.enabled || !target.serviceUrl) return;
          const res = await this.output.sendActivity({
            clientMessageId: `copilot-login.${randomUUID()}`,
            conversationId: target.id,
            serviceUrl: target.serviceUrl,
            tenantId: target.tenantId ?? undefined,
            conversationName: target.displayName?.trim() || undefined,
            activity: { type: 'message', text, textFormat: 'markdown' },
          });
          if (res.error) {
            olog.warn('Copilot login notification delivery failed', {
              conversationId: target.id,
              code: res.error.code,
              message: res.error.message,
            });
          }
        },
      });
    }
    return this._copilotLogin;
  }

  async runTeamsCommand(conversationId: string, name: string, input: string, actor?: OwnerCommandContext): Promise<CommandReply> {
    const route = resolveThreadRoute({ conversationId }, this.threadRouteStores);
    const key = route.logicalThreadId;
    const conv = this.opts.conversations.getEffective(key);
    if (name === 'login') {
      if (!actor || actor.actorOid.toLowerCase() !== this.opts.ownerAadId.toLowerCase()) {
        return { ok: false, text: 'Commands are available only to this bot owner.' };
      }
      const firstPersonal = !conv && key.startsWith('a:') && actor.source === 'teams';
      if (!firstPersonal && (!conv?.enabled || isChannelScopeId(key, conv.kind) || isPersonalChatScopeId(key))) {
        return { ok: false, text: 'Commands require an enabled conversation or channel thread, not channel settings.' };
      }
      if (conv && conv.kind !== 'personal') {
        return {
          ok: false,
          markdown: true,
          text: 'Use `/login` in your Owner 1:1 chat (or run `twin login` on this machine).',
        };
      }
      return this.copilotLogin().execute(key, input);
    }
    if (name === 'enable' || name === 'disable') {
      if (!actor || actor.actorOid.toLowerCase() !== this.opts.ownerAadId.toLowerCase()) {
        return { ok: false, text: 'Commands are available only to this bot owner.' };
      }
      const wantEnabled = name === 'enable';
      const targetArg = input.trim();
      const expectedTenant = this.opts.tenantId ?? conv?.tenantId ?? null;
      if (isChannelScopeId(key, conv?.kind) || isPersonalChatScopeId(key) || isPendingChannelThread(key) || key.startsWith('test.')) {
        return { ok: false, text: 'Commands require a conversation or channel thread, not channel settings.' };
      }
      if (!conv) {
        if (!wantEnabled || targetArg || actor.source !== 'teams') {
          return { ok: false, text: 'No known conversation matches this command.' };
        }
        const parentScopeId = channelScopeId(key);
        const parent = parentScopeId ? this.opts.conversations.get(parentScopeId) : null;
        if (!parent || parent.kind !== 'channel' || !parent.tenantId
          || (this.opts.tenantId && parent.tenantId.toLowerCase() !== this.opts.tenantId.toLowerCase())) {
          return { ok: false, text: 'No known conversation matches this command.' };
        }
        const wasEnabled = Number(parent.enabled) === 1;
        if (!wasEnabled) this.opts.conversations.setEnabled(parent.id, true);
        return formatConversationToggleReply(parent, true, wasEnabled);
      }
      if (this.opts.tenantId && (!conv.tenantId || conv.tenantId.toLowerCase() !== this.opts.tenantId.toLowerCase())) {
        return { ok: false, text: 'No known conversation matches this command.' };
      }
      if (!conv.enabled && (!wantEnabled || targetArg)) {
        return { ok: false, text: 'Commands require an enabled conversation or channel thread, not channel settings.' };
      }
      if (!targetArg) {
        const scopeId = this.opts.conversations.configScopeId(key);
        const scope = this.opts.conversations.get(scopeId);
        if (!scope || (expectedTenant && (!scope.tenantId || scope.tenantId.toLowerCase() !== expectedTenant.toLowerCase()))) {
          return { ok: false, text: 'No known conversation matches this command.' };
        }
        const wasEnabled = Number(scope.enabled) === 1;
        if (wasEnabled !== wantEnabled) this.opts.conversations.setEnabled(scope.id, wantEnabled);
        if (wantEnabled && scope.kind === 'personal') {
          void this.notifyOwnerPersonalSetupOnEnabled?.(scope.id, 'command_enable').catch(err => {
            olog.warn('owner 1:1 setup card on /on failed', {
              conversationId: scope.id,
              err: err instanceof Error ? err.message : String(err),
            });
          });
        }
        return formatConversationToggleReply(scope, wantEnabled, wasEnabled);
      }
      if (actor.source !== 'console' && conv.kind !== 'personal') {
        return {
          ok: false, markdown: true,
          text: `Use \`/${name}\` without a target here, or run \`/${name} <target>\` from your Owner 1:1 chat or Console.`,
        };
      }
      const resolved = resolveConversationToggleTarget(this.opts.conversations, targetArg, expectedTenant);
      if (!resolved.ok) {
        return {
          ok: false,
          text: resolved.text,
          ...(resolved.markdown ? { markdown: true } : {}),
          ...(resolved.candidates?.length ? { quickActions: buildAmbiguousToggleQuickActions(name, resolved.candidates) } : {}),
        };
      }
      const scope = resolved.scope;
      const wasEnabled = Number(scope.enabled) === 1;
      if (wasEnabled !== wantEnabled) this.opts.conversations.setEnabled(scope.id, wantEnabled);
      if (wantEnabled && scope.kind === 'personal') {
        void this.notifyOwnerPersonalSetupOnEnabled?.(scope.id, 'command_enable').catch(err => {
          olog.warn('owner 1:1 setup card on /on <target> failed', {
            conversationId: scope.id,
            err: err instanceof Error ? err.message : String(err),
          });
        });
      }
      return formatConversationToggleReply(scope, wantEnabled, wasEnabled);
    }
    if (name === 'model') {
      if (!actor || actor.actorOid.toLowerCase() !== this.opts.ownerAadId.toLowerCase())
        return { ok: false, text: 'Commands are available only to this bot owner.' };
      if (isChannelScopeId(key, conv?.kind) || isPersonalChatScopeId(key)
        || isPendingChannelThread(key) || isTestChatConversationId(key))
        return { ok: false, text: 'Select a Teams conversation or a confirmed thread.' };
      return this.lifecycle.runExclusive(key, () => this.busyError(), async () => {
        if (resolveThreadRoute({ conversationId }, this.threadRouteStores).logicalThreadId !== key)
          return { ok: false, text: 'Conversation thread changed. Send the command again in the current thread.' };
        const target = this.modelCommandTarget(key, actor);
        if (!target) return { ok: false, text: 'No enabled, known conversation matches this command.' };
        const entry = this.workers.get(key);
        if (this.opts.pendingEvents.depth(key) > 0)
          return { ok: false, text: 'Conversation has pending messages. Wait for delivery to become idle.' };
        if (entry?.worker.isBusy())
          return { ok: false, text: 'Conversation is busy. Wait for the current work to finish.' };
        const sessionId = this.opts.sessions.get(key)?.mainSessionId;
        if (sessionId) {
          if (target.config?.id !== key) return { ok: false, text: 'This conversation is no longer enabled.' };
          const worker = this.getOrCreateWorker(target.config, { lifecycleLockHeld: true });
          await worker.warmUp(sessionId);
          if (!this.opts.conversations.getEffective(key)?.enabled)
            return { ok: false, text: 'This conversation is no longer enabled.' };
          return this.runModelCommand(worker, input, target.scopeLabel);
        }
        if (entry?.worker.hasLiveSession()) return this.runModelCommand(entry.worker, input, target.scopeLabel);
        return this.runPendingModelCommand(key, input, actor, entry);
      });
    }
    if (!conv?.enabled || isChannelScopeId(key, conv.kind) || isPersonalChatScopeId(key))
      return { ok: false, text: 'Commands require an enabled conversation or channel thread, not channel settings.' };
    if (name === 'status') {
      const state = this.sessionLifecycle(key);
      const quickActions = buildStatusQuickActions({ idle: state.idle });
      return {
        ok: true,
        markdown: true,
        text: `**${state.idle ? 'Idle' : 'Busy'}** - queued: ${this.opts.pendingEvents.depth(key)}\n\nSession: ${state.hasSession ? 'recorded' : 'not started'}; worker: ${state.hasWorker ? 'loaded' : 'not loaded'}.`,
        ...(quickActions.length ? { quickActions } : {}),
      };
    }
    if (name === 'progress') {
      if (key.startsWith('test.')) {
        return { ok: false, text: 'Main-agent progress cards are not posted in test chats.' };
      }
      const result = this._nativeCardTracker
        ? await this._nativeCardTracker.enableAndFlushMainTurn(key)
        : { ok: false as const, reason: 'no-active-turn' as const };
      if (result.ok) {
        const audience = result.visibility === 'public' ? 'public' : 'owner-only';
        return {
          ok: true,
          markdown: true,
          text: result.action === 'posted'
            ? `Main-agent progress card enabled for this turn (${audience}). It will keep updating until this turn finishes; future turns stay on your saved setting.`
            : `Main-agent progress card refreshed for this turn (${audience}).`,
        };
      }
      switch (result.reason) {
        case 'no-active-turn': {
          const worker = this.workers.get(key)?.worker;
          if (worker?.isTurnInFlight()) {
            return { ok: false, text: 'This active turn does not use a main-agent progress card.' };
          }
          return {
            ok: true,
            markdown: true,
            text: 'No active turn in this conversation. Send `/progress` while Twin is working to show a one-time progress card for that turn.',
          };
        }
        case 'turn-ended':
          return { ok: true, text: 'The active turn already finished before a progress card was posted.' };
        case 'unavailable':
          return { ok: false, text: 'Progress cards are unavailable for this conversation.' };
        case 'transport-unavailable':
        case 'skipped':
          return { ok: false, text: `Could not post the main-agent progress card (${result.error}).` };
        case 'delivery-failed':
          return {
            ok: false,
            text: result.retryScheduled
              ? `Main-agent progress card enabled for this turn, but immediate delivery failed (${result.error}). Twin will retry automatically while the turn is running.`
              : `Could not update the main-agent progress card (${result.error}).`,
          };
      }
    }
    if (name === 'setting') {
      if (!actor?.authorizeSetting || actor.source !== 'teams'
        || actor.actorOid.toLowerCase() !== this.opts.ownerAadId.toLowerCase()
        || !isManualSettingsConversation(conv.kind))
        return { ok: false, text: 'Submit /setting yourself in your Teams 1:1, group chat, or channel thread.' };
      return this.consoleSettingsCommands?.run(input, {
        ownerOid: actor.actorOid, conversationId: key, allowOtherScopes: conv.kind === 'personal',
        sessionId: () => this.opts.sessions.get(key)?.mainSessionId ?? undefined,
      }, () => {
        actor.authorizeSetting!();
        const current = this.opts.conversations.getEffective(key);
        if (resolveThreadRoute({ conversationId }, this.threadRouteStores).logicalThreadId !== key
          || !current?.enabled || current.kind !== conv.kind)
          throw new ConsoleSettingsError('SCOPE_CHANGED', 'Conversation changed. Send the command again in the current thread.');
      }) ?? { ok: false, text: 'Console settings are unavailable.' };
    }
    if (name === 'diagnose') return this.diagnoseConversation(key, input, actor);
    if (name === 'stop') {
      const worker = this.workers.get(key)?.worker;
      const wasActive = worker?.isTurnInFlight() ?? false;
      const active = await this.abortWorkerTurn(key);
      if (wasActive && !active) {
        return { ok: false, markdown: true, text: 'Could not confirm the turn stopped. Queue cleared. Check `/status`.' };
      }
      if (!active && worker?.hasIsolatedSessionInitialization?.()) {
        const text = 'No active turn, but Copilot session initialization timed out and the pending SDK operation has not settled yet. Queue cleared; wait for cleanup or run `/restart-copilot confirm` if it stays stuck.';
        return { ok: true, markdown: true, text, quickActions: buildStopQuickActions(text) };
      }
      if (!active && worker?.hasPendingSessionInitialization?.()) {
        const text = 'No active turn, but Copilot session initialization is still in progress. Queue cleared; wait for it to finish or run `/restart-copilot confirm` if it stays stuck.';
        return { ok: true, markdown: true, text, quickActions: buildStopQuickActions(text) };
      }
      return {
        ok: true,
        text: active
          ? 'Stop requested; queue cleared. Started tools/subagents may still finish.'
          : 'No active turn. Queue cleared; subagents unchanged.',
      };
    }
    const sessionId = this.opts.sessions.get(key)?.mainSessionId;
    if (name === 'restart') {
      if (input) return { ok: false, text: '/restart does not accept arguments. Send /restart to restart the current worker.' };
      if (!sessionId) return { ok: false, text: 'This conversation has no Copilot session to restart.' };
      const interrupted = await this.restartConversationWorker(key);
      return {
        ok: true,
        text: interrupted
          ? `Worker restarted; active ${interrupted.native ? 'native follow-up' : 'turn'} was interrupted and will not resume automatically. Session kept; saved model changes applied; queue cleared.`
          : 'Worker restarted. Session kept; saved model changes applied; queue cleared.',
      };
    }
    if (name === 'restart-copilot') {
      if (input !== 'confirm') return {
        ok: !input, markdown: true, confirmationRequired: !input,
        text: '**Send `/restart-copilot confirm`**\n\nStops this bot\'s shared-runtime work; keeps history.',
        ...(!input ? { quickActions: buildConfirmationQuickActions('/restart-copilot confirm') } : {}),
      };
      if (!this.restartCopilot) return { ok: false, text: 'Copilot runtime restart is unavailable in this client.' };
      const result = await this.restartCopilot();
      return { ok: true, markdown: true, text: `**Copilot restarted.**\n\nWorkers restored: ${result.resumedConvWorkers}/${result.convWorkers} chats, ${result.resumedTestChatWorkers}/${result.testChatWorkers} test chats.\n\nShared-runtime subagent turns stopped: ${result.interruptedHeadlessSubagents}.` };
    }
    if (name === 'new-session') {
      if (!sessionId) return { ok: false, text: 'This conversation has no Copilot session to reset.' };
      if (input !== 'confirm') return {
        ok: !input, markdown: true, confirmationRequired: !input,
        text: '**Send `/new-session confirm`**\n\nClears this chat\'s model context; keeps history.',
        ...(!input ? { quickActions: buildConfirmationQuickActions('/new-session confirm') } : {}),
      };
      await this.startNewSession(key);
      return { ok: true, text: 'Context reset. History kept. Send your next message.' };
    }
    const reply = await this.lifecycle.runExclusive(key, () => this.busyError(), async () => {
      if (resolveThreadRoute({ conversationId }, this.threadRouteStores).logicalThreadId !== key)
        return { ok: false, text: 'Conversation thread changed. Send the command again in the current thread.' };
      const current = this.opts.conversations.getEffective(key);
      if (!current?.enabled) return { ok: false, text: 'This conversation is no longer enabled.' };
      const currentSessionId = this.opts.sessions.get(key)?.mainSessionId;
      if (!currentSessionId) return name === 'help'
        ? teamsCommandHelp()
        : { ok: false, text: 'No Copilot session for this conversation. Send a normal message first.' };
      if (['compact', 'autopilot', 'plan'].includes(name) && this.opts.pendingEvents.depth(key) > 0)
        return { ok: false, text: 'Conversation has pending messages. Wait for delivery to become idle.' };
      const deferredReload = this.deferredPersonalSetupReloadWorkers?.get(key);
      if (deferredReload) {
        const deferredEntry = this.workers.get(key);
        if (!deferredEntry) {
          this.deferredPersonalSetupReloadWorkers.delete(key);
        } else if (!this.isWorkerBusyForPersonalSetupReload(key, deferredEntry)) {
          await this.detachPersonalSetupWorker(key, deferredEntry, deferredReload.preserveMode);
          this.deferredPersonalSetupReloadWorkers.delete(key);
        }
      }
      const worker = this.getOrCreateWorker(current, { lifecycleLockHeld: true });
      await worker.warmUp(currentSessionId);
      if (!this.opts.conversations.getEffective(key)?.enabled)
        return { ok: false, text: 'This conversation is no longer enabled.' };
      if (name === 'btw' || name === 'ask')
        return { sideQuestion: worker.runCommand(name, input), worker, sessionId: currentSessionId };
      return worker.runCommand(name, input);
    });
    if ('sideQuestion' in reply) {
      const answer = await reply.sideQuestion;
      if (resolveThreadRoute({ conversationId }, this.threadRouteStores).logicalThreadId !== key
        || !this.opts.conversations.getEffective(key)?.enabled
        || this.workers.get(key)?.worker !== reply.worker
        || this.opts.sessions.get(key)?.mainSessionId !== reply.sessionId)
        return { ok: false, text: 'The conversation session changed. The old side-question answer was discarded.' };
      return answer;
    }
    return reply;
  }

  private startDiagnosticTestChat?: (source: ConversationRow, prompt: string, title: string, images?: InboundImage[]) => string;

  setDiagnosticTestChatStarter(start: (source: ConversationRow, prompt: string, title: string, images?: InboundImage[]) => string): void {
    this.startDiagnosticTestChat = start;
  }

  private async diagnoseConversation(conversationId: string, instruction: string, actor?: OwnerCommandContext): Promise<CommandReply> {
    if (!actor || actor.actorOid.toLowerCase() !== this.opts.ownerAadId.toLowerCase())
      return { ok: false, text: '/diagnose is available only to this bot owner.' };
    const source = this.opts.conversations.getEffective(conversationId);
    if (!source?.enabled || isPendingChannelThread(conversationId) || isTestChatConversationId(conversationId))
      return { ok: false, text: '/diagnose requires an enabled conversation or existing channel thread.' };
    if (instruction.length > 2048) return { ok: false, text: 'Diagnosis instructions must be at most 2048 characters.' };
    const worker = this.workers.get(conversationId)?.worker;
    const fm = loadEffectiveMainAgent('default', this.opts.mainOverrides?.getEffective('default')).frontmatter;
    const effectiveModel = resolveConversationModelConfig(fm, source).model;
    const prompt = buildDiagnosePrompt({
      source, instruction,
      sessionId: this.opts.sessions.get(conversationId)?.mainSessionId ?? null,
      configDirectory: worker?.currentConfigDirectory()
        ?? conversationSessionConfigDirectory(this.opts.botAppId, source, this.opts.conversations, fm.configDir) ?? null,
      configuredModel: worker?.configuredModel() ?? effectiveModel ?? null,
      history: this.opts.events.recent(conversationId, 50),
    });
    const topic = threadTopicSnippet(source.threadTitle ?? source.displayName) || source.kind;
    const title = `Diagnose: ${topic}`;
    if (source.kind !== 'channel') {
      const threaded = await this.diagnoseInChatThread(source, prompt, title, topic, instruction, actor);
      if ('reply' in threaded) return threaded.reply;
      if (!this.startDiagnosticTestChat) return { ok: false, text: `Diagnostic test chats are unavailable in this client.${threaded.fallbackNote}` };
      const id = this.startDiagnosticTestChat(source, prompt, title, actor.images);
      return { ok: true, text: `A new chat thread could not be opened, so diagnosis started in local test chat "${title}" (${id}). Open Test chats in the local Twin console. The diagnosis will not send messages to Teams.${threaded.fallbackNote}` };
    }
    const context = currentConversationContext(source);
    if (!context.teamsThreadUrl || !context.teams.channelId)
      return { ok: false, text: 'The source channel thread address is unavailable. No diagnostic post was created.' };
    const channelId = context.teams.channelId;
    const route = resolveThreadRoute({ conversationId: channelId, beginNewPost: true }, this.threadRouteStores);
    this.opts.conversations.upsertOnActivity({
      id: route.logicalThreadId, kind: 'channel', serviceUrl: source.serviceUrl,
      tenantId: source.tenantId ?? undefined, displayNameHint: title,
    });
    const pending = this.opts.conversations.getEffective(route.logicalThreadId)!;
    const { text, activity, replyImages } = this.commandThreadPost(pending.id, {
      kind: 'diagnose', title: topic, sourceUrl: context.teamsThreadUrl, request: instruction,
      details: '**Visibility:** Channel', images: actor.images,
    });
    const posted = await this.sendOneActivity(pending, activity, text, undefined,
      { source: 'teams', occurrenceId: route.occurrenceId! }, undefined, false);
    if (!posted) return { ok: false, text: 'No diagnostic Teams post was confirmed. Check client diagnostics before retrying.' };
    this.finalizePendingThread(pending.id);
    if (this.opts.conversations.get(pending.id))
      return { ok: false, text: 'The diagnostic post was sent, but thread adoption is incomplete. Check client diagnostics before retrying.' };
    this.opts.conversations.setDisplayName(posted.id, title);
    this.opts.conversations.observeThreadTitle(posted.id, posted.id.slice(channelId.length + ';messageid='.length), title);
    this.opts.events.markDiagnosticSource(posted.id, source.id, this.opts.ownerAadId);
    await this.sendDiagnosticImages(posted, replyImages);
    const link = currentConversationContext(posted).teamsThreadUrl;
    try {
      const started = await this.handle({
        conversationId: posted.id, kind: 'channel', serviceUrl: source.serviceUrl,
        tenantId: source.tenantId ?? undefined, teamsTeamId: context.teams.teamId ?? undefined,
        text: prompt, provenanceSource: 'web-ui', scenario: 'diagnose',
        images: actor.images,
        eventSource: 'user', actorAadId: actor.actorOid, actorName: this.opts.ownerUpn,
      });
      if (!started) throw new Error('The diagnostic turn was not admitted.');
    } catch (error) {
      olog.error('diagnose.start_failed', { conversationId, diagnosticConversationId: posted.id,
        error: error instanceof Error ? error.stack : String(error) });
      return { ok: false, markdown: true, text: `[Diagnostic post created](${link}), but diagnosis could not start. Check client diagnostics; do not create another post blindly.` };
    }
    return { ok: true, markdown: true, text: `[Diagnosis started](${link}). The source session is unchanged.` };
  }

  /** Returns null when no chat thread could be opened, so the caller can fall back to a test chat. */
  private async diagnoseInChatThread(
    source: ConversationRow, prompt: string, title: string, topic: string, instruction: string,
    actor: OwnerCommandContext,
  ): Promise<{ reply: CommandReply } | { fallbackNote: string }> {
    let parent: ConversationRow;
    try { parent = this.chatMain(source.id); } catch { return { fallbackNote: '' }; }
    const pending = this.opts.conversations.createChatThread(parent.id, parent.teamsChatId!, null, title);
    let child: ConversationRow;
    let replyImages: ImageSource[];
    try {
      const opener = this.commandThreadPost(parent.id, {
        kind: 'diagnose', title: topic, sourceUrl: currentConversationContext(source).teamsThreadUrl,
        request: instruction, details: '**Visibility:** Chat', images: actor.images,
      });
      child = await this.postChatThreadRoot(parent, title, undefined, pending, opener);
      replyImages = opener.replyImages;
    } catch (error) {
      olog.warn('diagnose.chat_thread_failed', { conversationId: source.id,
        error: error instanceof Error ? error.stack : String(error) });
      if (this.opts.conversations.get(pending.id)?.chatRootMessageId)
        return { reply: { ok: false, text: 'The diagnostic thread was created, but its setup is incomplete. Check client diagnostics before retrying.' } };
      this.opts.conversations.discardPendingChatThread(pending.id);
      const posted = error instanceof ChatThreadSendError ? error.postedMessageId : undefined;
      return { fallbackNote: posted
        ? ` A diagnostic header was already posted to the chat but could not start a thread: ${teamsChatMessageUrl(parent.teamsChatId!, posted)}`
        : '' };
    }
    this.opts.events.markDiagnosticSource(child.id, source.id, this.opts.ownerAadId);
    await this.sendDiagnosticImages(child, replyImages);
    const link = teamsChatMessageUrl(child.teamsChatId!, child.chatRootMessageId!);
    try {
      const started = await this.handle({
        conversationId: child.id, kind: child.kind, serviceUrl: child.serviceUrl,
        tenantId: child.tenantId ?? undefined,
        text: prompt, provenanceSource: 'web-ui', scenario: 'diagnose',
        images: actor.images,
        eventSource: 'user', actorAadId: actor.actorOid, actorName: this.opts.ownerUpn,
      });
      if (!started) throw new Error('The diagnostic turn was not admitted.');
    } catch (error) {
      olog.error('diagnose.start_failed', { conversationId: source.id, diagnosticConversationId: child.id,
        error: error instanceof Error ? error.stack : String(error) });
      return { reply: { ok: false, markdown: true, text: `[Diagnostic thread created](${link}), but diagnosis could not start. Check client diagnostics; do not create another thread blindly.` } };
    }
    return { reply: { ok: true, markdown: true, text: `[Diagnosis started](${link}). The source session is unchanged.` } };
  }

  private async sendDiagnosticImages(thread: ConversationRow, images: ImageSource[]): Promise<void> {
    // Match the owner-initiated diagnostic turn so Working Hours cannot defer its previews.
    const meta: TurnMeta = { source: 'web-ui', actorAadId: this.opts.ownerAadId, scenario: 'diagnose' };
    for (const image of images) {
      const activity = this.buildImageActivity(thread.id, image);
      const text = typeof activity.text === 'string' ? activity.text : imageMarkerText(image);
      // The only text here is a path-free host notice, before the diagnostic worker exists.
      await this.sendOneActivity(thread, activity, text, undefined, meta, undefined, false);
    }
  }

  canCreateChatThread(conversationId: string): boolean {
    const conv = this.opts.conversations.getEffective(conversationId);
    if (!conv?.enabled || conv.id.startsWith('test.')) return false;
    if (conv.kind === 'channel') {
      return isChannelThread(conv.id, conv.kind) && !isPendingChannelThread(conv.id) && !conv.collaborationPeerId;
    }
    return ['personal', 'groupChat'].includes(conv.kind) && !conv.chatParentId
      && !isPersonalTaskConversationId(conv.id) && !isPersonalChatScopeId(conv.id)
      && !(conv.kind === 'personal' && this.getPersonalThreadsEnabled()
        && this.opts.events.lastUserActor(conv.id)?.id.toLowerCase() === this.opts.ownerAadId.toLowerCase());
  }

  collectedChatRoot(parentId: string, messageId: string): string | undefined {
    const event = this.opts.events.get(messageId);
    if (event?.conversationId === parentId && event.source === 'user'
      && JSON.parse(event.rawJson).event?.provenanceSource === 'teams' && event.text !== null)
      return `Collected root message ${messageId} from ${event.actorName ?? 'a chat participant'}:\n${event.text}`;
    const posted = this.opts.botMessages.getByMessageId(messageId);
    return posted?.conversationId === parentId ? `Collected root message ${messageId} from this bot:\n${posted.text}` : undefined;
  }

  private chatMain(conversationId: string): ConversationRow {
    const current = this.opts.conversations.getEffective(conversationId);
    const parent = current?.chatParentId ? this.opts.conversations.getEffective(current.chatParentId) : current;
    if (!parent?.enabled || parent.chatParentId || !['personal', 'groupChat'].includes(parent.kind)
      || !parent.teamsChatId || parent.id.startsWith('test.') || isPersonalTaskConversationId(parent.id)
      || isPersonalChatScopeId(parent.id)) {
      throw new Error('An enabled observed chat main is required.');
    }
    return parent;
  }

  private commandThreadPost(conversationId: string, input: {
    kind: 'fork' | 'diagnose'; title: string; sourceUrl: string | null; request: string;
    details?: string; images?: InboundImage[];
  }) {
    const { kind, title, sourceUrl, request, details, images } = input;
    // Both Teams and Console commands are owner-only, even without a cached roster.
    const owner = this.opts.members?.getByAadOid(conversationId, this.opts.ownerAadId);
    const name = owner?.displayName || this.opts.users?.getByStableId(this.opts.ownerAadId)?.displayName || this.opts.ownerUpn;
    const mentionText = `<at>${name.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;')}</at>`;
    const label = title.replace(/[\\`*_<>[\]()!&]/g, '\\$&');
    const body = [
      `**${kind === 'fork' ? '🔀 Fork session' : '🩺 Diagnose session'}**`,
      request && `**Request:**\n\n${request}`,
      `**Title:** ${sourceUrl ? `[${label}](${sourceUrl})` : label}`,
      details,
    ].filter(Boolean).join('\n\n');
    const byline = `**Creator:** ${mentionText}`;
    const text = `${body}\n\n${byline}`;
    const render = (preferAadOid: boolean) => {
      const rendered = this.buildActivity(conversationId, body, undefined, { preferAadOid });
      if (typeof rendered.text !== 'string') throw new Error('Command thread post did not produce text.');
      const mention = { type: 'mention', text: mentionText,
        mentioned: { id: preferAadOid ? this.opts.ownerAadId : owner?.mri ?? this.opts.ownerAadId, name } };
      return { ...rendered, text: rendered.text,
        entities: [...(Array.isArray(rendered.entities) ? rendered.entities : []), mention] };
    };
    const replyImages = images?.map(image => ({ path: image.path, altText: image.name })) ?? [];
    if (replyImages.length) {
      const rendered = render(true);
      const card = buildMixedCard([
        { kind: 'text', text: `${rendered.text}\n\n${byline}` },
        ...replyImages.map(image => ({ kind: 'image' as const, image })),
      ]);
      card.msteams = { width: 'Full', entities: rendered.entities };
      // A failed image (including >1 MB) becomes a small warning TextBlock in buildMixedCard.
      if (Array.isArray(card.body) && card.body.slice(1).every(element => element.type === 'Image')
        && Buffer.byteLength(JSON.stringify(card), 'utf8') <= MAX_MIXED_CARD_BYTES) {
        return { text, replyImages: [], activity: { type: 'message', attachments: [{
          contentType: 'application/vnd.microsoft.card.adaptive', content: card,
        }] } };
      }
    }
    // Keep the native mention out of Markdown parsing (names can contain email addresses or Markdown).
    const rendered = render(false);
    return { text, replyImages, activity: { ...rendered,
      text: `${marked.parse(rendered.text, { breaks: true, async: false })}<p><strong>Creator:</strong> ${mentionText}</p>\n`,
      textFormat: 'xml' } };
  }

  private async postChatThreadRoot(
    parent: ConversationRow, title: string, rootMessageId?: string, pending?: ConversationRow,
    opener?: { text: string; activity: Record<string, unknown> },
  ): Promise<ConversationRow> {
    const text = opener?.text ?? (title.trim() || 'Thread');
    const result = await this.sendViaRelay(parent, opener?.activity ?? { type: 'message', textFormat: 'plain', text },
      undefined, parent.id, undefined, undefined, { chatId: parent.teamsChatId!, rootMessageId });
    if (result.error) throw new ChatThreadSendError(result.error);
    if (!result.messageId) throw new Error('No Teams root message was confirmed.');
    if (!rootMessageId) {
      // Some legacy personal chats accept the send but place it under an existing root.
      const verified = await this.sendViaRelay(parent, { type: 'typing' }, undefined, parent.id,
        undefined, undefined, { chatId: parent.teamsChatId!, rootMessageId: result.messageId });
      if (verified.error) {
        olog.warn('chat-thread.root_rejected', { conversationId: parent.id, messageId: result.messageId,
          error: verified.error });
        throw new ChatThreadSendError({ ...verified.error,
          message: `The header was posted, but Teams rejected its thread: ${verified.error.message}` }, result.messageId);
      }
    }
    if (pending) this.opts.conversations.bindChatThreadRoot(pending.id, rootMessageId ?? result.messageId);
    const child = pending ? this.opts.conversations.getEffective(pending.id)!
      : this.opts.conversations.createChatThread(parent.id, parent.teamsChatId!, rootMessageId ?? result.messageId, text);
    const event = this.opts.events.append({
      conversationId: child.id, source: 'bot', actorKind: 'bot', actorName: 'Twin',
      kind: 'botPosted', text, raw: { postedToTeams: true, chatThreadHeader: true },
    });
    this.opts.botMessages.record({ messageId: result.messageId, conversationId: child.id,
      replyEventId: event.id, text, ref: event.id });
    this.opts.onEventAppended?.(child.id, event);
    return child;
  }

  async prepareScheduledChatThread(parentConversationId: string, title: string): Promise<ConversationRow> {
    return this.postChatThreadRoot(this.chatMain(parentConversationId), title);
  }

  private async createChatThreadTask(parentId: string, args: CreateChatThreadInput, actor: ChatThreadActor) {
    const parent = this.chatMain(parentId);
    if (parent.id !== parentId || parent.kind === 'personal' && this.getPersonalThreadsEnabled()
      && actor.aadId?.toLowerCase() === this.opts.ownerAadId.toLowerCase()) {
      throw new Error('Create a chat thread only from its ordinary main conversation.');
    }
    const existing = this.opts.conversations.chatThreadByAddress(parent.teamsChatId!, args.messageId);
    if (existing) {
      if (existing.chatParentId !== parent.id) throw new Error('The selected thread belongs to another conversation.');
      throw new Error('The selected message already has a thread. No new task was started. Continue in the existing thread: '
        + teamsChatMessageUrl(parent.teamsChatId!, args.messageId));
    }
    // Missing local context is allowed; known ownership must still match.
    const owners = [
      this.opts.events.get(args.messageId)?.conversationId,
      this.opts.botMessages.getByMessageId(args.messageId)?.conversationId,
    ];
    if (owners.some(id => id !== undefined && id !== parent.id)
      || this.opts.conversations.list().some(conv => conv.id !== parent.id && !conv.chatParentId
        && conv.teamsChatId === parent.teamsChatId && conv.chatRootMessageId === args.messageId)) {
      throw new Error('The selected root belongs to another conversation.');
    }
    const root = this.collectedChatRoot(parent.id, args.messageId);
    const child = await this.postChatThreadRoot(parent, args.title, args.messageId);
    const started = await this.handle({
      conversationId: child.id, serviceUrl: child.serviceUrl, tenantId: child.tenantId ?? undefined,
      kind: child.kind, text: args.prompt, chatRootContext: root,
      provenanceSource: actor.source as ProvenanceSource,
      eventSource: actor.botId ? 'system' : 'user', actorAadId: actor.aadId,
      actorBotId: actor.botId, actorName: actor.name, actorMri: actor.mri,
      botMentioned: true,
      scenario: 'chat-thread-handoff',
    });
    if (!started) throw new Error('The thread was created, but its task was not admitted. Open the existing thread to continue.');
    return { status: 'started', conversationId: child.id,
      teamsThreadUrl: teamsChatMessageUrl(parent.teamsChatId!, args.messageId) };
  }

  private async createChannelPostTask(sourceId: string, args: CreateChannelPostInput, actor: ChatThreadActor) {
    const source = this.opts.conversations.getEffective(sourceId);
    const context = source && currentConversationContext(source);
    if (!source || source.kind !== 'channel' || !this.canCreateChatThread(sourceId) || !context?.teams.channelId) {
      throw new Error('Create a channel post only from an enabled channel thread.');
    }
    const channelId = context.teams.channelId;
    const text = args.title.trim() || 'Post';
    const result = await this.sendViaRelay({ ...source, id: channelId },
      { type: 'message', textFormat: 'plain', text }, undefined, source.id);
    if (result.error) throw new ChatThreadSendError(result.error);
    if (!result.messageId) throw new Error('No Teams post message was confirmed.');
    const threadId = `${channelId};messageid=${result.messageId}`;
    this.opts.conversations.upsertOnActivity({
      id: threadId, kind: 'channel', serviceUrl: source.serviceUrl,
      tenantId: source.tenantId ?? undefined, teamsTeamId: context.teams.teamId ?? undefined,
      displayNameHint: text,
    });
    this.opts.conversations.setDisplayName(threadId, text);
    this.opts.conversations.observeThreadTitle(threadId, result.messageId, text);
    const child = this.opts.conversations.getEffective(threadId)!;
    const event = this.opts.events.append({
      conversationId: child.id, source: 'bot', actorKind: 'bot', actorName: 'Twin',
      kind: 'botPosted', text, raw: { postedToTeams: true, channelPostHeader: true },
    });
    this.opts.botMessages.record({ messageId: result.messageId, conversationId: child.id,
      replyEventId: event.id, text, ref: event.id });
    this.opts.onEventAppended?.(child.id, event);
    const link = teamsChannelMessageUrl(channelId, result.messageId);
    const started = await this.handle({
      conversationId: child.id, serviceUrl: child.serviceUrl, tenantId: child.tenantId ?? undefined,
      teamsTeamId: context.teams.teamId ?? undefined,
      kind: 'channel', text: args.prompt,
      provenanceSource: actor.source as ProvenanceSource,
      eventSource: actor.botId ? 'system' : 'user', actorAadId: actor.aadId,
      actorBotId: actor.botId, actorName: actor.name, actorMri: actor.mri,
      botMentioned: true,
      scenario: 'channel-post-handoff',
    });
    if (!started) throw new Error(`The post was created, but its task was not admitted. Open the new post to continue: ${link}`);
    return { status: 'started', conversationId: child.id, teamsThreadUrl: link };
  }

  private modelScopeLabel(conv: ConversationRow): string {
    if (conv.kind === 'channel') return 'this channel thread';
    if (conv.kind === 'groupChat') return conv.chatParentId ? 'this group chat thread' : 'this group chat';
    return conv.chatParentId ? 'this personal chat thread' : 'this personal 1:1 chat';
  }

  private modelCommandTarget(key: string, actor: OwnerCommandContext): {
    config: ConversationRow | null; scopeLabel: string;
  } | null {
    const { conversations, tenantId, botAppId, ownerAadId } = this.opts;
    const enabled = (row: ConversationRow) => row.enabled
      && (!tenantId || row.tenantId?.toLowerCase() === tenantId.toLowerCase());
    const current = conversations.getEffective(key);
    if (current) {
      if (!enabled(current) || (current.chatParentId && !current.chatRootMessageId)) return null;
      return { config: current, scopeLabel: this.modelScopeLabel(current) };
    }
    if (actor.source !== 'teams') return null;
    const channel = channelScopeId(key);
    if (channel) {
      const parent = conversations.getEffective(channel);
      return parent?.kind === 'channel' && enabled(parent) && /;messageid=\d+$/.test(key)
        ? { config: parent, scopeLabel: 'this channel thread' } : null;
    }
    const personal = personalMessageThreadParentId(key);
    const parentId = personal ?? chatThreadParentId(key);
    if (parentId) {
      const parent = conversations.getEffective(parentId);
      if (parent) {
        if (!enabled(parent) || parent.chatParentId) return null;
        if (parent.kind !== 'personal' && (personal !== null || parent.kind !== 'groupChat')) return null;
        return { config: parent, scopeLabel: parent.kind === 'personal' ? 'this personal chat thread' : 'this group chat thread' };
      }
      if (!personal) return null;
    }
    if (!key.startsWith('a:') || (!personal && key.includes(';messageid='))) return null;
    const previous = tenantId && botAppId
      ? conversations.latestPersonalSession({ tenantId, botAppId, userId: ownerAadId }) : null;
    const config = previous ? conversations.getEffective(previous.id) : null;
    if (config && !enabled(config)) return null;
    return { config, scopeLabel: personal ? 'this personal chat thread' : 'this personal 1:1 chat' };
  }

  private modelQuickActionOptions(state: {
    currentModelId: string | null;
    effort: string | null;
    tier: string | null;
  }) {
    const canApplyGlobal = !!this.opts.mainOverrides && !!state.currentModelId;
    if (!canApplyGlobal) return { canApplyGlobal: false, isGlobalDefault: false };
    const globalFm = loadEffectiveMainAgent('default', this.opts.mainOverrides!.getEffective('default')).frontmatter;
    const isAutoOrFusion = state.currentModelId === 'fusion' || state.currentModelId === 'auto';
    const isGlobalDefault = globalFm.model === state.currentModelId
      && (isAutoOrFusion || (globalFm.reasoningEffort ?? null) === (state.effort ?? null))
      && (isAutoOrFusion || (globalFm.contextTier ?? null) === (state.tier ?? null));
    return { canApplyGlobal: true, isGlobalDefault };
  }

  /** Persist a model/effort/tier tuple as the bot-wide default in `main_agent_overrides`
   *  and mark inheriting conversations so they pick it up on next session/restart. */
  private async applyGlobalModelDefault(target: {
    modelId: string | null;
    effort: string | null;
    tier: string | null;
  }): Promise<{ ok: true; text: string } | { ok: false; text: string }> {
    if (!this.opts.mainOverrides) {
      return { ok: false, text: 'Global default model overrides are unavailable in this client.' };
    }
    if (!target.modelId) {
      return { ok: false, text: 'No active model is selected to save as the global default. Specify a model ID first.' };
    }

    let catalog: CopilotModelCatalogEntry[];
    try {
      catalog = await (this.opts.listCopilotModels ?? getCopilotModelCatalog)();
    } catch (error) {
      olog.warn('copilot model catalog unavailable for global /model save', {
        error: error instanceof Error ? error.message : String(error),
      });
      return { ok: false, text: 'Could not verify the Copilot model catalog right now. Global default was not changed.' };
    }

    const selectable = catalog.filter(entry => isSelectableModel(entry));
    const described = selectable.find(entry => entry.id === target.modelId);
    if (!described) {
      return { ok: false, text: `Model ${target.modelId} is not selectable in the Copilot catalog. Global default was not changed.` };
    }
    const isAutoOrFusion = target.modelId === 'fusion' || target.modelId === 'auto';
    const nextEffort = !isAutoOrFusion && target.effort && described.reasoningEfforts.includes(target.effort)
      ? target.effort
      : undefined;
    const nextTier = !isAutoOrFusion && target.tier && described.contextTiers.some(t => t.id === target.tier)
      ? target.tier
      : undefined;

    const previous = loadEffectiveMainAgent('default', this.opts.mainOverrides.getEffective('default')).frontmatter;
    const rawCurrent = { ...this.opts.mainOverrides.getAll('default') } as Record<string, unknown>;
    rawCurrent.model = target.modelId;
    if (nextEffort !== undefined) rawCurrent.reasoningEffort = nextEffort;
    else delete rawCurrent.reasoningEffort;
    if (nextTier !== undefined) rawCurrent.contextTier = nextTier;
    else delete rawCurrent.contextTier;

    this.opts.mainOverrides.replaceAll('default', rawCurrent);
    const effective = loadEffectiveMainAgent('default', this.opts.mainOverrides.getEffective('default')).frontmatter;
    const modelChanged = previous.model !== effective.model;
    const effortChanged = previous.reasoningEffort !== effective.reasoningEffort;
    const tierChanged = previous.contextTier !== effective.contextTier;
    if (modelChanged || effortChanged || tierChanged) {
      for (const row of this.opts.conversations.list()) {
        const eff = this.opts.conversations.getEffective(row.id);
        if (!eff || eff.model !== null) continue;
        const inheritsChanged =
          modelChanged
          || (effortChanged && eff.reasoningEffort === null && effective.model !== 'fusion')
          || (tierChanged && eff.contextTier === null && effective.model !== 'fusion');
        if (inheritsChanged) this.opts.sessions.markConfiguredModelChanged(row.id);
      }
    }
    olog.info('global default model updated via /model scope=global', {
      model: effective.model,
      reasoningEffort: effective.reasoningEffort ?? null,
      contextTier: effective.contextTier ?? null,
    });
    return {
      ok: true,
      text: `Global bot default set to **${effective.model}** (effort: ${effective.reasoningEffort ?? 'model default'}, tier: ${effective.contextTier ?? 'sdk default'}). Conversations inheriting bot defaults will use this on their next session or restart.`,
    };
  }

  private async runPendingModelCommand(
    key: string, input: string, actor: OwnerCommandContext, entry?: WorkerEntry,
  ): Promise<CommandReply> {
    const args = parseModelCommand(input);
    if ('error' in args) return { ok: false, markdown: true, text: args.error };
    const unavailable = { ok: false, text: 'No enabled, known conversation matches this command.' };
    const query = !args.modelId && !args.effort && !args.tier && args.scope !== 'global';
    let catalog: CopilotModelCatalogEntry[] = [];
    try {
      catalog = (await (this.opts.listCopilotModels ?? getCopilotModelCatalog)()).filter(isSelectableModel);
    } catch (error) {
      olog.warn('Copilot model catalog unavailable for pending selection', { conversationId: key, error: String(error) });
      if (!query) return { ok: false, text: 'Could not read the Copilot model catalog. Prior selection was left unchanged.' };
    }
    const target = this.modelCommandTarget(key, actor);
    if (!target || this.opts.sessions.get(key)?.mainSessionId || this.opts.pendingEvents.depth(key)) return unavailable;
    const fm = loadEffectiveMainAgent('default', this.opts.mainOverrides?.getEffective('default')).frontmatter;
    const base = resolveConversationModelConfig(fm, target.config);
    const pending = this.opts.sessions.getPendingModel(key);
    if (query) {
      const effective = resolvePendingModelConfig(base, pending);
      const described = catalog.find(model => model.id === effective.model);
      const modelState = {
        currentModelId: effective.model ?? null, effort: effective.reasoningEffort ?? null,
        tier: effective.contextTier ?? null, sessionStatus: 'pending' as const, pendingOverrides: !!pending,
        scopeLabel: target.scopeLabel, models: catalog.map(model => model.id),
        supportedEfforts: effective.model === 'fusion' || effective.model === 'auto' ? [] : described?.reasoningEfforts ?? [],
        supportedTiers: effective.model === 'fusion' ? [] : described?.contextTiers.map(t => t.id) ?? [],
        capabilitiesKnown: !!described,
      };
      return {
        ok: true,
        markdown: true,
        text: renderModelSummary(modelState),
        quickActions: buildModelQuickActions(modelState, this.modelQuickActionOptions(modelState)),
      };
    }

    const hasLocalMutation = !!(args.modelId || args.effort || args.tier);
    let effective = resolvePendingModelConfig(base, pending);
    const lines: string[] = [];
    if (hasLocalMutation) {
      const plan = planPendingModelSelection(args, base, pending, catalog);
      if (!plan.ok) return { ok: false, text: `${plan.error} Prior selection was left unchanged.` };
      if (entry) {
        await this.drainAndDetachWorker(key, entry);
        if (!this.modelCommandTarget(key, actor) || this.opts.pendingEvents.depth(key)) return unavailable;
      }
      this.opts.sessions.setPendingModel(key, plan.selection);
      effective = resolvePendingModelConfig(base, plan.selection);
      lines.push(
        `Pending model selection saved for ${target.scopeLabel}. No session was started.`,
        `Model: ${effective.model} (effort: ${effective.reasoningEffort ?? 'model default'}, tier: ${effective.contextTier ?? 'sdk default'})`,
        ...plan.notes,
      );
      if (args.scope !== 'global') {
        lines.push('Status: pending (persists across restarts until first use). Bot and chat/channel defaults are unchanged.');
      }
    }

    if (args.scope === 'global') {
      const savedGlobal = await this.applyGlobalModelDefault({
        modelId: effective.model ?? null,
        effort: effective.reasoningEffort ?? null,
        tier: effective.contextTier ?? null,
      });
      if (!savedGlobal.ok) return savedGlobal;
      lines.push(savedGlobal.text);
    }

    const described = catalog.find(model => model.id === effective.model);
    const updatedState = {
      currentModelId: effective.model ?? null,
      models: catalog.map(model => model.id),
      supportedEfforts: effective.model === 'fusion' || effective.model === 'auto' ? [] : described?.reasoningEfforts ?? [],
      supportedTiers: effective.model === 'fusion' ? [] : described?.contextTiers.map(t => t.id) ?? [],
      effort: effective.reasoningEffort ?? null,
      tier: effective.contextTier ?? null,
    };
    return {
      ok: true,
      markdown: true,
      text: lines.join('\n\n'),
      quickActions: buildModelQuickActions(updatedState, this.modelQuickActionOptions(updatedState)),
    };
  }

  /** `/model [id] [effort=...] [tier=...] [scope=global]`. Model, reasoning effort, and
   *  context tier are applied only to this conversation's live Copilot session;
   *  bot-wide `main_agent_overrides` is mutated ONLY when `scope=global` is explicitly
   *  supplied (or via the "Apply to global default" card action). */
  private async runModelCommand(
    worker: ConversationWorker, input: string, scopeLabel: string,
  ): Promise<CommandReply> {
    const args = parseModelCommand(input);
    if ('error' in args) return { ok: false, markdown: true, text: args.error };
    if (!args.modelId && !args.effort && !args.tier && args.scope !== 'global') {
      const summary = await worker.modelSummary(scopeLabel);
      if (!summary.ok) return summary;
      const state = await worker.modelState();
      return state
        ? { ...summary, quickActions: buildModelQuickActions(state, this.modelQuickActionOptions(state)) }
        : summary;
    }

    const lines: string[] = [];
    if (args.modelId) {
      const applied = await worker.runCommand('model', args.modelId, args.tier);
      if (!applied.ok) return applied;
      lines.push(applied.text);
    }
    const state = await worker.modelState();
    if (!state) return { ok: false, text: 'No active Copilot session. Send a normal message first.' };

    const plan = planModelSettings(args, state);
    lines.push(...plan.lines);
    let currentState = state;
    if (plan.changed) {
      const applied = await worker.applySessionSettings(plan.overrides);
      if (!applied) {
        lines.push('', 'Could not apply reasoning effort or context tier to this session. No defaults were changed.');
        return {
          ok: false,
          markdown: true,
          text: lines.join('\n'),
          quickActions: buildModelQuickActions(state, this.modelQuickActionOptions(state)),
        };
      }
      currentState = (await worker.modelState()) ?? state;
      if (args.scope !== 'global') {
        lines.push('', 'Applied to this session only. Bot and chat/channel defaults are unchanged.');
      }
    }

    if (args.scope === 'global') {
      const savedGlobal = await this.applyGlobalModelDefault({
        modelId: currentState.currentModelId,
        effort: currentState.effort,
        tier: currentState.tier,
      });
      if (!savedGlobal.ok) {
        return {
          ok: false,
          markdown: true,
          text: [...lines, ...(lines.length ? [''] : []), savedGlobal.text].join('\n'),
          quickActions: buildModelQuickActions(currentState, this.modelQuickActionOptions(currentState)),
        };
      }
      lines.push(...(lines.length ? [''] : []), savedGlobal.text);
    }

    return {
      ok: true,
      markdown: true,
      text: lines.join('\n'),
      quickActions: buildModelQuickActions(currentState, this.modelQuickActionOptions(currentState)),
    };
  }

  /**
   * Share an owner-executed private command result into the current shared
   * conversation as a normal visible bot message (without starting a new AI turn).
   */
  async shareCommandResultToConversation(
    conversationId: string,
    record: CommandRecord,
    mode?: 'answer' | 'qa',
  ): Promise<{ ok: true; messageId?: string; alreadyShared?: boolean } | { ok: false; code: string; message: string }> {
    const route = resolveThreadRoute({ conversationId }, this.threadRouteStores);
    const key = route.logicalThreadId;
    const conv = this.opts.conversations.getEffective(key);
    if (!conv?.enabled || (conv.kind !== 'channel' && conv.kind !== 'groupChat')) {
      return { ok: false, code: 'INVALID_SCOPE', message: 'Sharing is available only in an enabled channel thread or group chat.' };
    }
    if (!record.result?.ok || record.status !== 'completed') {
      return { ok: false, code: 'NOT_SHAREABLE', message: 'Only completed, successful command results can be shared.' };
    }
    const parsed = parseTeamsCommand(record.command, this.opts.botAppId);
    const commandName = parsed?.name ?? record.command.replace(/^\//, '').split(/\s+/)[0]!.toLowerCase();
    const commandInput = parsed?.input ?? '';
    if (!isCommandShareable(commandName, commandInput, record.result)) {
      return { ok: false, code: 'NOT_SHAREABLE', message: 'This command output cannot be shared to a public conversation.' };
    }
    if (record.result.shared) {
      return { ok: true, messageId: record.result.shared.messageId, alreadyShared: true };
    }
    const sharedText = formatSharedCommandMessage({
      commandName,
      commandText: record.command,
      reply: record.result,
      mode,
    });
    const activity = this.buildActivity(conv.id, sharedText, false);
    let postedMessageId: string | undefined;
    let sendError: { code: string; message: string } | undefined;
    await this.sendOneActivity(
      conv,
      activity,
      sharedText,
      `twin:cmd-share:${record.id}`,
      undefined,
      (_target, messageId, _eventId, error) => {
        if (messageId) postedMessageId = messageId;
        if (error) sendError = error;
      },
      false,
    );
    if (sendError || !postedMessageId) {
      return {
        ok: false,
        code: sendError?.code ?? 'SEND_FAILED',
        message: sendError?.message ?? 'Could not deliver the shared command result to Teams.',
      };
    }
    return { ok: true, messageId: postedMessageId };
  }


  /**
   * Anything that makes a restart destructive or racy. `isBusy()` is the
   * worker's own authoritative maintenance gate — it covers spontaneous SDK
   * turns, in-flight reply callbacks, queue depth and teardown, none of which
   * `isTurnInFlight()` reports — so an autonomous turn is not mistaken for an
   * idle worker. Queued pending events count too: they are messages that a
   * restart would discard.
   */
  private isConversationBusy(conversationId: string): boolean {
    const key = resolveThreadRoute({ conversationId }, this.threadRouteStores).logicalThreadId;
    const worker = this.workers.get(key)?.worker;
    if (worker) {
      if (typeof worker.isBusy === 'function' && worker.isBusy()) return true;
      if (typeof worker.isTurnInFlight === 'function' && worker.isTurnInFlight()) return true;
    }
    return this.opts.pendingEvents.eventIds(key).length > 0
      || (key !== conversationId && this.opts.pendingEvents.eventIds(conversationId).length > 0);
  }

  private busyError(
    message = 'Conversation session maintenance is already in progress.',
  ): ConversationLifecycleError {
    return new ConversationLifecycleError('CONVERSATION_BUSY', message);
  }

  private detachWorker(conversationId: string, entry: WorkerEntry): void {
    if (this.workers.get(conversationId) === entry) {
      this.workers.delete(conversationId);
    }
    this.deferredPersonalSetupReloadWorkers?.delete(conversationId);
    this.queuedReactions?.cancelConversation(conversationId);
    this.lifecycle.invalidate(conversationId);
    this.clearWorkerRuntime(conversationId);
  }

  private detachWorkerWhenInitSettles(conversationId: string, entry: WorkerEntry): void {
    const wait = entry.worker.waitForPendingSessionInitialization?.();
    if (!wait) return;
    void wait.then(() => {
      if (this.workers.get(conversationId) === entry && !entry.worker.hasPendingSessionInitialization?.()) {
        this.detachWorker(conversationId, entry);
      }
    });
  }

  private async drainAndDetachWorker(
    conversationId: string,
    entry: WorkerEntry,
    options?: WorkerShutdownOptions,
  ): Promise<void> {
    const retainWhileInitPending = !options?.allowRpcTimeout && !!entry.worker.hasPendingSessionInitialization?.();
    if (!this.opts.externalToolPolicy?.enabled() && !retainWhileInitPending) {
      this.detachWorker(conversationId, entry);
      await entry.worker.shutdownAndWait(false, options);
      return;
    }
    if (!this.lifecycle.isLocked(conversationId)) throw new Error('Graceful worker retirement requires the maintenance lock.');
    try { await entry.worker.shutdownAndWait(false, options); }
    finally {
      const stillPendingInit = !options?.allowRpcTimeout && !!entry.worker.hasPendingSessionInitialization?.();
      if (stillPendingInit) {
        this.detachWorkerWhenInitSettles(conversationId, entry);
      } else if (this.workers.get(conversationId) === entry) {
        this.detachWorker(conversationId, entry);
      }
    }
  }

  private clearWorkerRuntime(conversationId: string): void {
    this._nativeCardTracker?.stopConversation(conversationId);
    this.turnStallNotices?.stopConversation(conversationId);
    this.stopTypingPulse(conversationId);
    this.mono.drop(conversationId);
    this.autoDeleteInterims.delete(conversationId);
    this.autoDeleteReplyCandidate.delete(conversationId);
    this.autoDeleteVisibleReply.delete(conversationId);
    this.turnMonologueMode.delete(conversationId);
  }

  // ── Teams typing indicator ────────────────────────────────────────────────
  // While a real Teams turn is being generated, show the native Teams "typing"
  // loading bar. Teams expires a typing activity after ~a few seconds, so we
  // re-send on an interval and stop the moment the turn boundary lands.

  private startTypingPulse(conv: ConversationRow, meta?: TurnMeta): void {
    // Only real Teams turns get the indicator. Skip web-ui / test-chat /
    // synthetic (subagent, schedule) turns — they never reach Teams.
    if (meta?.source !== 'teams') return;
    this.stopTypingPulse(conv.id);
    void this.sendTyping(conv);
    const startedAt = Date.now();
    const timer = setInterval(() => {
      // Safety cap: if onTurnEnd somehow never fires (crash mid-turn), stop
      // after TYPING_MAX_MS so we don't pulse forever.
      if (Date.now() - startedAt > TYPING_MAX_MS) {
        this.stopTypingPulse(conv.id);
        return;
      }
      void this.sendTyping(conv);
    }, TYPING_INTERVAL_MS);
    this.typingPulsers.set(conv.id, { timer, startedAt });
  }

  private stopTypingPulse(conversationId: string): void {
    const p = this.typingPulsers.get(conversationId);
    if (!p) return;
    clearInterval(p.timer);
    this.typingPulsers.delete(conversationId);
    this.lastUpdateActivityAt = Date.now();
  }

  private async sendTyping(conv: ConversationRow): Promise<void> {
    try {
      const delivery = this.deliveryConversation(conv);
      await this.output.sendTyping({
        conversationId: delivery.id,
        serviceUrl: delivery.serviceUrl,
        tenantId: delivery.tenantId ?? undefined,
        conversationName: delivery.displayName?.trim() || undefined,
      });
    } catch {
      /* cosmetic — never let a typing send affect the turn */
    }
  }

  /** Tear down every conversation worker for the existing process-wide
   * "Restart Copilot" action. This deliberately retains origin/main's
   * fire-and-forget restart behavior. */
  shutdownAllWorkers(): number {
    this.lifecycle.invalidateAll();
    const n = this.workers.size;
    for (const id of [...this.typingPulsers.keys()]) this.stopTypingPulse(id);
    for (const [conversationId, entry] of this.workers) {
      this._nativeCardTracker?.stopConversation(conversationId);
      this.turnStallNotices?.stopConversation(conversationId);
      const snapshot = this.readActiveTurnSnapshot(entry);
      const affectedIds = this.cancelMessageQueue(conversationId, conversationId, entry, 'restart-all');
      const interrupted = this.captureInterruptedTurn(conversationId, conversationId, snapshot, {
        reason: 'restart-all',
        scope: 'runtime-restart',
        route: 'shutdownAllWorkers',
        requestedConversationId: conversationId,
      }, affectedIds);
      this.lifecycle.invalidate(conversationId);
      entry.worker.shutdown();
      if (interrupted) void this.notifyInterruptedTurn(interrupted);
    }
    this.workers.clear();
    this.deferredPersonalSetupReloadWorkers?.clear();
    this.preservedPersonalSetupModeOverrides?.clear();
    if (n > 0) this.log(`[orchestrator] shutdownAllWorkers count=${n}`);
    return n;
  }

  private readActiveTurnSnapshot(entry: WorkerEntry | undefined): ActiveTurnInterruptionSnapshot | null {
    if (!entry) return null;
    if (typeof entry.worker.activeTurnSnapshot === 'function') {
      return entry.worker.activeTurnSnapshot();
    }
    const active = typeof entry.worker.isTurnInFlight === 'function' ? entry.worker.isTurnInFlight() : false;
    return {
      active,
      native: false,
      generation: null,
      consumedEventIds: [],
      visibleReplyCount: 0,
      sessionId: typeof entry.worker.currentSessionId === 'function' ? (entry.worker.currentSessionId() ?? null) : null,
    };
  }

  private captureInterruptedTurn(
    conversationId: string,
    workerKey: string,
    snapshot: ActiveTurnInterruptionSnapshot | null,
    context: Required<Pick<WorkerRestartContext, 'reason' | 'scope' | 'route' | 'requestedConversationId'>>,
    canceledIds: string[] | undefined,
  ): InterruptedTurnOutcome | null {
    if (!snapshot?.active) return null;
    const affectedIds = Array.isArray(canceledIds) ? canceledIds : [];
    const needsDurableRecord = snapshot.native || (snapshot.consumedEventIds.length === 0 && affectedIds.length === 0);
    let interruptionEventId: string | null = null;
    if (needsDurableRecord && typeof this.opts.events?.append === 'function') {
      const label = snapshot.native ? 'Active native follow-up' : 'Active turn';
      const genText = snapshot.generation !== null ? `, generation ${snapshot.generation}` : '';
      const ackText = snapshot.visibleReplyCount > 0
        ? ` after ${snapshot.visibleReplyCount} visible repl${snapshot.visibleReplyCount === 1 ? 'y' : 'ies'}`
        : '';
      const text = `${label} interrupted by ${context.reason} (${context.scope}, route ${context.route}${genText})${ackText}. Work did not finish and will not be resumed automatically; send a message in this conversation to continue.`;
      const row = this.opts.events.append({
        conversationId: workerKey,
        source: 'system',
        actorKind: 'system',
        actorName: 'worker-lifecycle',
        kind: 'turnInterrupted',
        text,
        fedToModel: 1,
        raw: {
          turnInterrupted: {
            reason: context.reason,
            scope: context.scope,
            route: context.route,
            requestedConversationId: context.requestedConversationId,
            conversationId: workerKey,
            native: snapshot.native,
            generation: snapshot.generation,
            visibleReplyCount: snapshot.visibleReplyCount,
            sessionId: snapshot.sessionId,
            canceledEventIds: affectedIds,
          },
        },
      });
      interruptionEventId = row.id;
      try { this.opts.onEventAppended?.(workerKey, row); } catch { /* ignore */ }
    }
    olog.warn('[msg-flow] active turn interrupted', {
      reason: context.reason,
      scope: context.scope,
      route: context.route,
      requestedConversationId: context.requestedConversationId,
      conversationId,
      workerKey,
      native: snapshot.native,
      generation: snapshot.generation,
      visibleReplyCount: snapshot.visibleReplyCount,
      sessionId: snapshot.sessionId,
      canceledEventIds: affectedIds,
      interruptionEventId,
    });
    return {
      conversationId: workerKey,
      native: snapshot.native,
      generation: snapshot.generation,
      visibleReplyCount: snapshot.visibleReplyCount,
      reason: context.reason,
      scope: context.scope,
      route: context.route,
      canceledEventIds: affectedIds,
      interruptionEventId,
    };
  }

  private async notifyInterruptedTurn(outcome: InterruptedTurnOutcome): Promise<InterruptedTurnNotification> {
    if (!outcome.interruptionEventId) return { status: 'skipped', reason: 'ordinary-turn-canceled-in-history' };
    if (!this.opts.relay?.sendOwnerTargetedCard) return { status: 'skipped', reason: 'relay-unavailable' };
    const conv = this.opts.conversations?.getEffective(outcome.conversationId) ?? this.opts.conversations?.get(outcome.conversationId);
    if (!conv || !conv.enabled) return { status: 'skipped', reason: 'conversation-unavailable' };
    if (isPendingChannelThread(conv.id) || isChannelScopeId(conv.id, conv.kind) || isPersonalChatScopeId(conv.id)) {
      return { status: 'skipped', reason: 'no-teams-thread-target' };
    }
    let chatThread: OwnerTargetedCardOpts['chatThread'];
    if (conv.chatParentId) {
      if (!conv.teamsChatId || !conv.chatRootMessageId) {
        return { status: 'skipped', reason: 'chat-thread-root-unavailable' };
      }
      chatThread = { chatId: conv.teamsChatId, rootMessageId: conv.chatRootMessageId };
    }
    const targetConversationId = conv.chatParentId ?? conv.id;
    const card: Record<string, unknown> = {
      type: 'AdaptiveCard',
      $schema: 'http://adaptivecards.io/schemas/adaptive-card.json',
      version: '1.5',
      msteams: { width: 'Full' },
      body: [
        {
          type: 'TextBlock',
          text: outcome.native ? '⛔ Active native follow-up interrupted' : '⛔ Active turn interrupted',
          weight: 'Bolder',
          color: 'Attention',
          wrap: true,
        },
        {
          type: 'TextBlock',
          text: 'This conversation worker was restarted while work was in progress. The interrupted work did not finish and will not be resumed automatically.',
          wrap: true,
          spacing: 'Small',
        },
        {
          type: 'FactSet',
          spacing: 'Small',
          facts: [
            { title: 'Status', value: 'Interrupted (not completed, not running)' },
            { title: 'Reason', value: outcome.reason },
            { title: 'Scope', value: outcome.scope },
            { title: 'Route', value: outcome.route },
            { title: 'Generation', value: outcome.generation !== null ? String(outcome.generation) : 'unknown' },
          ],
        },
        {
          type: 'TextBlock',
          text: 'Send a message in this thread to continue.',
          size: 'Small',
          isSubtle: true,
          wrap: true,
          spacing: 'Small',
        },
      ],
    };
    try {
      const res = await this.opts.relay.sendOwnerTargetedCard({
        conversationId: targetConversationId,
        ...(chatThread ? { chatThread } : {}),
        card,
        notifyOwner: false,
      });
      if (res.error || !res.messageId) {
        const errorCode = res.error?.code ?? 'DELIVERY_UNCERTAIN';
        olog.warn('[msg-flow] interrupted-turn owner notification failed', {
          conversationId: outcome.conversationId,
          targetConversationId,
          interruptionEventId: outcome.interruptionEventId,
          errorCode,
        });
        return { status: 'failed', errorCode };
      }
      olog.info('[msg-flow] interrupted-turn owner notification sent', {
        conversationId: outcome.conversationId,
        targetConversationId,
        interruptionEventId: outcome.interruptionEventId,
        messageId: res.messageId,
      });
      return { status: 'sent', messageId: res.messageId };
    } catch (err) {
      olog.warn('[msg-flow] interrupted-turn owner notification threw', {
        conversationId: outcome.conversationId,
        targetConversationId,
        interruptionEventId: outcome.interruptionEventId,
        err: err instanceof Error ? err.message : String(err),
      });
      return { status: 'failed', errorCode: 'SEND_THREW' };
    }
  }

  private cancelMessageQueue(
    conversationId: string,
    workerKey: string,
    entry: WorkerEntry | undefined,
    reason: 'Stop' | 'worker-restart' | 'restart-all',
  ): string[] {
    const runtimeQueuedIds = entry && typeof entry.worker.clearPendingQueue === 'function'
      ? entry.worker.clearPendingQueue()
      : [];
    const indexedIds = this.opts.pendingEvents.eventIds(workerKey);
    const localIds = [
      ...this.opts.events.cancelPending(conversationId),
      ...(workerKey === conversationId ? [] : this.opts.events.cancelPending(workerKey)),
    ];
    const affectedIds = [...new Set([...runtimeQueuedIds, ...indexedIds, ...localIds])];
    this.queuedReactions?.cancel(affectedIds);
    this.queuedReactions?.cancelConversation(workerKey);
    if (workerKey !== conversationId) this.queuedReactions?.cancelConversation(conversationId);
    this.opts.events.markCanceled(affectedIds);
    this.opts.pendingEvents.deleteByIds(affectedIds);
    this.lastUpdateActivityAt = Date.now();
    for (const eventId of affectedIds) {
      const updated = this.opts.events.get(eventId);
      if (updated) {
        try { this.opts.onEventAppended?.(updated.conversationId, updated); } catch { /* ignore */ }
      }
    }
    olog.warn('[msg-flow] queue cancellation', {
      reason,
      conversationId,
      workerKey,
      active: entry && typeof entry.worker.isTurnInFlight === 'function'
        ? entry.worker.isTurnInFlight()
        : null,
      runtimeQueuedIds,
      indexedIds,
      affectedIds,
    });
    return affectedIds;
  }

  /** For status / UI: queue depth. */
  describe(conversationId: string): { pendingDepth: number } {
    return { pendingDepth: this.opts.events.pendingQueueDepth(conversationId) };
  }

  /**
   * Snapshot of conversation-turn workload for diagnostics and restart gating:
   * every conversation with a turn actively in flight (a live worker turn or a
   * Teams typing pulse) and/or queued messages (pendingDepth > 0). The
   * strongest "a turn is running right now" signal is the worker's
   * `isTurnInFlight()`; the Teams-only typing pulse is unioned in for
   * robustness. Queued-but-not-started conversations (pendingDepth > 0) are
   * included too for diagnostics; the CLI gate uses only `inFlight`. Pure read
   * — no side effects.
   */
  workloadSnapshot(): WorkloadTurn[] {
    const inFlight = new Set<string>();
    for (const [id, entry] of this.workers) {
      if (entry.worker.isTurnInFlight()) inFlight.add(id);
    }
    for (const id of this.typingPulsers.keys()) inFlight.add(id);

    const ids = new Set<string>(inFlight);
    for (const { conversationId } of this.opts.pendingEvents.conversationsWithPending()) {
      ids.add(conversationId);
    }

    const out: WorkloadTurn[] = [];
    for (const id of ids) {
      const pendingDepth = this.opts.pendingEvents.depth(id);
      const flight = inFlight.has(id);
      if (!flight && pendingDepth <= 0) continue;
      const conv = this.opts.conversations.get(id);
      out.push({
        conversationId: id,
        displayName: conv?.displayName ?? null,
        pendingDepth,
        inFlight: flight,
      });
    }
    return out;
  }

  /** Pure read-only snapshot of workers whose acknowledged opener has remained
   *  unconsumed past the stall warning threshold. Never interrupts turns or
   *  recycles the shared Copilot CLI. */
  stalledTurnsSnapshot(now?: number): {
    count: number;
    crossSession: boolean;
    items: StalledTurnSnapshot[];
  } {
    const items: StalledTurnSnapshot[] = [];
    for (const entry of this.workers.values()) {
      const snap = entry.worker.stalledTurnSnapshot?.(now);
      if (snap) items.push(snap);
    }
    if (items.length < 2) this.lastCrossSessionStallKey = null;
    return {
      count: items.length,
      crossSession: items.length >= 2,
      items,
    };
  }

  private handleWorkerStallWarning(trigger: StalledTurnSnapshot): void {
    const snapshot = this.stalledTurnsSnapshot();
    if (!snapshot.crossSession) return;
    const key = snapshot.items
      .map(item => `${item.conversationId}:${item.generation}:${item.messageId}`)
      .sort()
      .join('|');
    if (this.lastCrossSessionStallKey === key) return;
    this.lastCrossSessionStallKey = key;
    olog.warn('[msg-flow] cross-session stall detected across shared Copilot CLI (read-only; use /restart-copilot to recover)', {
      stalledCount: snapshot.count,
      triggerConversationId: trigger.conversationId,
      conversations: snapshot.items.map(item => ({
        conversationId: item.conversationId,
        generation: item.generation,
        messageId: item.messageId,
        sessionId: item.sessionId,
        stalledForMs: item.stalledForMs,
        queueDepth: item.queueDepth,
      })),
    });
  }

  private sessionInitTimeoutWindowMs(): number {
    return this.opts?.sessionInitTimeoutWindowMs ?? SESSION_INIT_TIMEOUT_WINDOW_MS;
  }

  private observeGlobalStdioMcpServerCount(): number | null {
    try {
      return this.opts?.observeGlobalStdioMcpServerCount
        ? this.opts.observeGlobalStdioMcpServerCount()
        : countConfiguredGlobalStdioMcpServers();
    } catch {
      return null;
    }
  }

  private clearSessionInitTimeouts(): void {
    this.recentSessionInitTimeouts = [];
    this.lastSessionInitTimeoutWarningKey = null;
  }

  private pruneSessionInitTimeouts(now: number): SessionInitTimeoutInfo[] {
    const windowMs = this.sessionInitTimeoutWindowMs();
    const list = this.recentSessionInitTimeouts ?? [];
    const cutoff = now - windowMs;
    const pruned = list.filter(item => item.timedOutAtMs >= cutoff && item.timedOutAtMs <= now + 60_000);
    this.recentSessionInitTimeouts = pruned;
    return pruned;
  }

  /** Pure read-only snapshot of recent cross-worker `createSession` / `resumeSession`
   *  60s initialization timeouts within the rolling window. Never interrupts turns
   *  or kills/restarts the shared Copilot CLI. */
  sessionInitTimeoutsSnapshot(now = Date.now()): SessionInitTimeoutsSnapshot {
    const windowMs = this.sessionInitTimeoutWindowMs();
    const items = this.pruneSessionInitTimeouts(now);
    const distinctWorkers = new Set(items.map(item => item.conversationId)).size;
    if (distinctWorkers < 2) this.lastSessionInitTimeoutWarningKey = null;
    return {
      count: items.length,
      distinctWorkers,
      crossSession: distinctWorkers >= 2,
      windowMs,
      items: items.map(item => ({ ...item })),
    };
  }

  /** Unified read-only shared-CLI wedge snapshot aggregating #1828 cross-session
   *  opener stalls and #1854 cross-worker `createSession` timeout storms. */
  sharedCliWedgeSnapshot(now = Date.now()): SharedCliWedgeSnapshot {
    const stalledTurns = this.stalledTurnsSnapshot(now);
    const sessionInitTimeouts = this.sessionInitTimeoutsSnapshot(now);
    const reasons: SharedCliWedgeSnapshot['reasons'] = [];
    if (stalledTurns.crossSession) reasons.push('opener-stall');
    if (sessionInitTimeouts.crossSession) reasons.push('create-session-timeout-storm');
    const suspected = reasons.length > 0;
    const globalStdioMcpServers = suspected ? this.observeGlobalStdioMcpServerCount() : null;
    const cfg = this.getIdleWorkerEvictionConfig();
    let recommendation: string | null = null;
    if (suspected) {
      recommendation = globalStdioMcpServers !== null && globalStdioMcpServers >= HIGH_STDIO_MCP_SERVER_THRESHOLD
        ? `Use /restart-copilot to recover the shared Copilot CLI. Detected ${globalStdioMcpServers} enabled global stdio MCP servers per session; consider lowering maxLoadedWorkers in Console Settings or reducing global stdio MCP servers.`
        : 'Use /restart-copilot to recover the shared Copilot CLI.';
    }
    return {
      suspected,
      reasons,
      stalledTurnCount: stalledTurns.count,
      timedOutInitWorkers: sessionInitTimeouts.distinctWorkers,
      timedOutInitCount: sessionInitTimeouts.count,
      loadedWorkers: this.workers?.size ?? 0,
      maxLoadedWorkers: cfg.maxLoadedWorkers,
      globalStdioMcpServers,
      recommendation,
    };
  }

  private handleWorkerSessionInitTimeout(info: SessionInitTimeoutInfo): void {
    if (info.stage !== 'createSession' && info.stage !== 'resumeSession') return;
    const pruned = this.pruneSessionInitTimeouts(info.timedOutAtMs);
    pruned.push({ ...info });
    if (pruned.length > MAX_TRACKED_SESSION_INIT_TIMEOUTS) {
      pruned.splice(0, pruned.length - MAX_TRACKED_SESSION_INIT_TIMEOUTS);
    }
    const snapshot = this.sessionInitTimeoutsSnapshot(info.timedOutAtMs);
    if (!snapshot.crossSession) return;
    const key = snapshot.items
      .map(item => `${item.conversationId}:${item.stage}:${item.timedOutAtMs}`)
      .sort()
      .join('|');
    if (this.lastSessionInitTimeoutWarningKey === key) return;
    this.lastSessionInitTimeoutWarningKey = key;
    const wedge = this.sharedCliWedgeSnapshot(info.timedOutAtMs);
    olog.warn('[msg-flow] cross-session createSession timeout storm detected across shared Copilot CLI (read-only; use /restart-copilot to recover)', {
      timedOutCount: snapshot.count,
      distinctWorkers: snapshot.distinctWorkers,
      windowMs: snapshot.windowMs,
      triggerConversationId: info.conversationId,
      triggerStage: info.stage,
      loadedWorkers: wedge.loadedWorkers,
      maxLoadedWorkers: wedge.maxLoadedWorkers,
      globalStdioMcpServers: wedge.globalStdioMcpServers,
      recommendation: wedge.recommendation,
      conversations: snapshot.items.map(item => ({
        conversationId: item.conversationId,
        stage: item.stage,
        elapsedMs: item.elapsedMs,
        timedOutAtMs: item.timedOutAtMs,
        resumeSessionId: item.resumeSessionId,
      })),
    });
  }

  private handleWorkerSessionInitSuccess(): void {
    this.clearSessionInitTimeouts();
  }

  private handleBuiltinMcpFallback(conv: ConversationRow, info: BuiltinMcpFallbackInfo): void {
    if (this.closed) return;
    const {
      reason,
      notice,
      sandboxConfined,
      mcpSandboxed,
      sandboxOutboundBlocked,
      fingerprint,
    } = buildBuiltinMcpFallbackNotice(info);
    const noticeKey = `${conv.id}\0${info.serverId}`;
    if (this.lastBuiltinMcpFallbackNotice?.get(noticeKey) === fingerprint) {
      olog.info('mcp.builtin.fallback_notice_suppressed', {
        conversationId: conv.id,
        kind: conv.kind,
        serverId: info.serverId,
        phase: info.phase,
        retried: info.retried === true,
        sandboxConfined,
        mcpSandboxed,
        ...(sandboxOutboundBlocked ? { sandboxOutboundBlocked: true } : {}),
        reason,
      });
      return;
    }
    this.lastBuiltinMcpFallbackNotice?.set(noticeKey, fingerprint);
    olog.warn('mcp.builtin.fallback_notice', {
      conversationId: conv.id,
      kind: conv.kind,
      serverId: info.serverId,
      phase: info.phase,
      retried: info.retried === true,
      sandboxConfined,
      mcpSandboxed,
      ...(sandboxOutboundBlocked ? { sandboxOutboundBlocked: true } : {}),
      reason,
    });
    const raw = {
      op: 'builtin-mcp-fallback',
      serverId: info.serverId,
      phase: info.phase,
      ...(info.retried ? { retried: true } : {}),
      ...(sandboxConfined ? { sandboxConfined: true } : {}),
      ...(mcpSandboxed ? { mcpSandboxed: true } : {}),
      ...(sandboxOutboundBlocked ? { sandboxOutboundBlocked: true } : {}),
      reason,
    };
    const canDeliverTeams = this.isOwnerPersonalChat(conv.id)
      && !isPersonalChatScopeId(conv.id)
      && !!this.opts.relay;
    if (!canDeliverTeams) {
      const event = this.opts.events.append({
        id: `evt_${randomUUID()}`,
        conversationId: conv.id,
        source: 'system',
        actorKind: 'system',
        actorName: 'Twin',
        kind: 'message',
        text: notice,
        fedToModel: 0,
        raw,
      });
      this.opts.onEventAppended?.(conv.id, event);
      return;
    }
    const clearFailedFingerprint = () => {
      if (this.lastBuiltinMcpFallbackNotice?.get(noticeKey) === fingerprint) {
        this.lastBuiltinMcpFallbackNotice.delete(noticeKey);
      }
    };
    void this.sendOneActivity(
      conv,
      { type: 'message', textFormat: 'markdown', text: notice },
      notice,
      undefined,
      undefined,
      (_deliveryConv, _messageId, _eventId, error) => {
        if (error && error.code !== 'WORKING_HOURS_HELD') clearFailedFingerprint();
      },
      false,
      {
        id: `evt_${randomUUID()}`,
        conversationId: conv.id,
        source: 'system',
        actorKind: 'system',
        actorName: 'Twin',
        kind: 'message',
        text: notice,
        fedToModel: 0,
        raw,
      },
    ).catch((err) => {
      clearFailedFingerprint();
      olog.warn('mcp.builtin.fallback_notice delivery failed', {
        conversationId: conv.id,
        err: err instanceof Error ? err.message : String(err),
      });
    });
  }

  /**
   * Check ~/.twin/scope-intents/ for a pending scope file matching this
   * conversation id. If found, apply the contextPrompt (and optional
   * displayName) to the conversation row, then delete the intent file.
   *
   * File format: `{ "contextPrompt": "...", "displayName?": "..." }`
   *
   * File naming: intent files are matched by scanning all files in the
   * directory and comparing the `conversationId` field inside the JSON,
   * since Teams conversation IDs contain characters unsafe for filenames.
   */
  private applyScopeIntent(conversationId: string): void {
    if (this.opts.scopeIntentsEnabled === false) return;
    const intentDir = join(homedir(), '.twin', 'scope-intents');
    if (!existsSync(intentDir)) return;
    let files: string[];
    try { files = readdirSync(intentDir).filter((f) => f.endsWith('.json')); } catch { return; }
    for (const file of files) {
      const filePath = join(intentDir, file);
      try {
        const raw = readFileSync(filePath, 'utf8');
        const intent = JSON.parse(raw) as {
          conversationId?: string;
          contextPrompt?: string;
          displayName?: string;
        };
        if (intent.conversationId !== conversationId) continue;
        if (intent.contextPrompt) {
          this.opts.conversations.setContextPrompt(conversationId, intent.contextPrompt);
          olog.info('scope-intent applied contextPrompt', { conversationId, file });
        }
        if (intent.displayName) {
          this.opts.conversations.setDisplayName(conversationId, intent.displayName);
        }
        unlinkSync(filePath);
        olog.info('scope-intent consumed', { conversationId, file });
        return; // at most one intent per conversation
      } catch (err) {
        olog.warn('scope-intent file error', { file, err: (err as Error).message });
      }
    }
  }

  private async resumePersonalHandoffSession(
    conversationId: string,
    sessionId: string,
    handoffId: string,
  ): Promise<void> {
    await this.lifecycle.runExclusive(
      conversationId,
      () => this.busyError(`Personal handoff #${handoffId} is already being selected.`),
      async () => {
        const entry = this.workers.get(conversationId);
        if (entry?.worker.isBusy() || this.opts.pendingEvents.depth(conversationId) > 0) {
          throw new ConversationLifecycleError(
            'CONVERSATION_BUSY',
            'The personal chat is busy. Wait for the current activity to finish, then send the handoff ID again.',
          );
        }
        if (this.opts.sessions.get(conversationId)?.mainSessionId === sessionId) return;
        if (entry) {
          await this.drainAndDetachWorker(conversationId, entry);
        }
        this.opts.sessions.upsert(conversationId, sessionId);
        const row = this.opts.events.append({
          conversationId,
          source: 'system',
          actorKind: 'system',
          actorName: 'Twin',
          kind: 'sessionResumed',
          text: `Resumed personal handoff context #${handoffId}.`,
          raw: { personalHandoff: { id: handoffId, sessionId }, sessionResumed: true },
        });
        try { this.opts.onEventAppended?.(conversationId, row); } catch { /* isolated observer */ }
        try { this.opts.onSessionReset?.(conversationId); } catch { /* best effort */ }
      },
    );
  }

  private async tryHandleGuardedStop(
    event: InboundEvent,
    conv: ConversationRow,
  ): Promise<boolean> {
    if (
      this.effectiveMessageProcessingMode(conv.messageProcessingMode) !== 'steering'
      || this.effectiveSteeringProfile(conv.steeringProfile) !== 'guarded'
      || !isChannelThread(event.conversationId)
      || !parseGuardedStopCommand({
        controlText: event.controlText ?? '',
        botMentioned: event.botMentioned === true,
      })
    ) {
      return false;
    }

    const entry = this.workers.get(conv.id);
    const activeActor = entry?.worker.currentActor();
    const incoming = {
      aadId: event.actorAadId,
      mri: event.actorMri,
      source: event.provenanceSource,
    };
    const ownerMatch = !!event.actorAadId
      && event.actorAadId.toLowerCase() === this.opts.ownerAadId.toLowerCase();
    let actorRole: 'owner' | 'requester' | 'unauthorized' = ownerMatch
      ? 'owner'
      : 'unauthorized';
    if (activeActor) {
      if (!canGuardedSteer({
        ownerAadId: this.opts.ownerAadId,
        opener: activeActor,
        incoming,
      })) {
        return false;
      }
      if (!ownerMatch) actorRole = 'requester';
    } else if (!ownerMatch) {
      return false;
    }

    const stopEventId = event.activityId ?? randomUUID();
    const stopRow = this.opts.events.append({
      id: stopEventId,
      conversationId: event.conversationId,
      source: event.eventSource,
      actorKind: 'user',
      actorId: event.actorAadId,
      actorName: event.actorName,
      kind: 'message',
      text: event.text,
      fedToModel: 0,
      deliveryStatus: 'received',
      raw: { event, guardedStop: true },
    });
    try {
      this.opts.onEventAppended?.(event.conversationId, stopRow);
    } catch { /* isolated observer */ }

    const result = entry
      ? await entry.worker.stopGuardedTurn(event.receivedAtMs)
      : {
          active: false,
          stopped: false,
          abortIssued: false,
          abortCount: 0 as const,
          canceledBufferedEventIds: [],
          activeEventIdsScheduledForCancel: [],
          ordinaryQueueDepth: 0,
        };
    const failed = result.active && !result.stopped;
    const confirmation = failed
      ? 'Twin could not stop the current turn. Buffered guarded updates were canceled, but the current work may continue.'
      : result.active
        ? 'Stopped. Twin will not request new model actions. Already-started external or tool work may still finish.'
        : 'Nothing is currently running in this thread.';

    if (failed) {
      this.opts.events.markFailed([stopEventId]);
    } else {
      this.opts.events.markDeliveredStatus([stopEventId]);
    }
    this.publishUpdatedEvent(stopEventId);

    let confirmationSent = false;
    try {
      await this.sendOneActivity(
        conv,
        this.buildActivity(conv.id, confirmation),
        confirmation,
        undefined, undefined, undefined, false,
      );
      confirmationSent = true;
    } catch (err) {
      olog.error('[msg-flow] guarded stop confirmation failed', {
        conversationId: conv.id,
        eventId: stopEventId,
        err: (err as Error).stack ?? String(err),
      });
    }
    if (!failed) {
      if (confirmationSent) this.opts.events.markAnswered([stopEventId]);
      else this.opts.events.markFailed([stopEventId]);
      this.publishUpdatedEvent(stopEventId);
    }

    olog.info('[msg-flow] guarded stop', {
      profile: 'guarded',
      actorRole,
      active: result.active,
      bufferedCanceledCount: result.canceledBufferedEventIds.length,
      activeCanceledCount: result.activeEventIdsScheduledForCancel.length,
      ordinaryQueueDepth: result.ordinaryQueueDepth,
      stopped: result.stopped,
      abortIssued: result.abortIssued,
      abortCount: result.abortCount,
      result: failed ? 'failure' : result.active ? 'stopped' : 'idle',
    });
    return true;
  }

  private markSupersededEventId(
    supersededEventId: string,
    replacementEventId: string,
    scheduleId?: string,
  ): void {
    const superseded = this.opts.events.markSuperseded
      ? this.opts.events.markSuperseded(supersededEventId, {
          scheduleId: scheduleId ?? 'unknown',
          supersededByEventId: replacementEventId,
        })
      : this.opts.events.markCanceled([supersededEventId]) > 0;
    if (!superseded) return;
    this.queuedReactions?.cancel([supersededEventId]);
    this.opts.pendingEvents.deleteByIds([supersededEventId]);
    const event = this.opts.events.get(supersededEventId);
    this.publishUpdatedEvent(supersededEventId);
    olog.info('[msg-flow] schedule input coalesced', {
      conversationId: event?.conversationId ?? null,
      scheduleId: scheduleId ?? null,
      supersededEventId,
      replacementEventId,
    });
  }

  private markCanceledEventIds(eventIds: string[]): void {
    const unique = Array.from(new Set(eventIds));
    if (unique.length === 0) return;
    this.queuedReactions?.cancel(unique);
    this.opts.events.markCanceled(unique);
    this.opts.pendingEvents.deleteByIds(unique);
    for (const eventId of unique) {
      this.publishUpdatedEvent(eventId);
    }
  }

  private publishUpdatedEvent(eventId: string): void {
    const updated = this.opts.events.get(eventId);
    if (!updated) return;
    try {
      this.opts.onEventAppended?.(updated.conversationId, updated);
    } catch { /* isolated observer */ }
  }

  private async createCollaborationThread(
    parent: ConversationRow, title: string, peerId: string, peerName: string,
    creator: ReturnType<ConversationWorker['currentSingleOriginActor']>,
  ): Promise<ConversationRow> {
    const route = resolveThreadRoute({ conversationId: channelScopeId(parent.id)!, beginNewPost: true }, this.threadRouteStores);
    this.opts.conversations.upsertOnActivity({
      id: route.logicalThreadId, kind: 'channel', serviceUrl: parent.serviceUrl,
      tenantId: parent.tenantId ?? undefined, displayNameHint: title,
    });
    this.opts.conversations.bindCollaboration(route.logicalThreadId, peerId, parent.id);
    const pending = this.opts.conversations.getEffective(route.logicalThreadId)!;
    const posted = await this.sendOneActivity(pending, collaborationCard(title, peerName, parent), title,
      COLLABORATION_CARD_REF, { source: creator?.source ?? 'system', actorAadId: creator?.aadId,
        actorBotId: creator?.botId, occurrenceId: route.occurrenceId! }, undefined, false);
    if (!posted) throw new Error('No Teams thread was confirmed; do not retry blindly');
    this.finalizePendingThread(pending.id);
    const thread = this.opts.conversations.getEffective(posted.id);
    if (!thread || this.opts.conversations.get(pending.id)) throw new Error('Thread adoption failed');
    this.opts.conversations.setDisplayName(thread.id, title);
    return thread;
  }

  private collaborationToolCaller(conv: ConversationRow): TurnMeta | undefined {
    const root = currentConversationContext(conv).teams.rootMessageId;
    const header = root && this.opts.botMessages.getByMessageId(root);
    if (!header || header.conversationId !== conv.id || header.ref !== COLLABORATION_CARD_REF) return;
    const event = this.opts.events.get(header.replyEventId);
    if (!event || event.conversationId !== conv.id) return;
    const { collaborationCaller } = z.object({
      collaborationCaller: z.object({ source: z.string(),
        actorAadId: z.string().optional(), actorBotId: z.string().optional() }).optional(),
    }).parse(JSON.parse(event.rawJson));
    // Legacy collaboration headers were created behind the owner-turn gate.
    const caller = collaborationCaller ?? { source: 'peer-collaboration', actorAadId: this.opts.ownerAadId };
    return !caller.actorBotId && ['teams', 'web-ui'].includes(caller.source)
      && caller.actorAadId?.toLowerCase() === this.opts.ownerAadId.toLowerCase()
      ? { ...caller, source: 'peer-collaboration' } : caller;
  }

  private allowedPeerTargetSessionIds(sender: ConversationRow): Set<string> {
    const allowed = new Set<string>();
    if (!this.peerV2.enabledFor(sender.id, sender.kind)) return allowed;
    const allSessions = this.opts.sessions.listAll();
    const bySessionId = new Map<string, string[]>();
    for (const row of allSessions) {
      const key = row.mainSessionId.toLowerCase();
      const owners = bySessionId.get(key) ?? [];
      owners.push(row.conversationId);
      bySessionId.set(key, owners);
    }
    const senderChannel = channelScopeId(sender.id);
    const addIfUnique = (conversationId: string, sessionId: string | undefined) => {
      if (!sessionId) return;
      const key = sessionId.toLowerCase();
      const owners = bySessionId.get(key);
      if (owners?.length === 1 && owners[0] === conversationId) allowed.add(key);
    };
    if (sender.collaborationPeerId) {
      const parentId = sender.collaborationParentId;
      const parent = parentId ? this.opts.conversations.get(parentId) : undefined;
      if (parent && parent.id !== sender.id && !parent.collaborationPeerId
        && (!parent.collaborationParentId || parent.collaborationParentId === parent.id)
        && channelScopeId(parent.id) === senderChannel
        && this.peerV2.enabledFor(parent.id, parent.kind)) {
        addIfUnique(parent.id, allSessions.find(row => row.conversationId === parent.id)?.mainSessionId);
      }
      return allowed;
    }
    if (sender.collaborationParentId === sender.id) {
      for (const row of allSessions) {
        if (row.conversationId === sender.id) continue;
        const child = this.opts.conversations.get(row.conversationId);
        if (child && child.collaborationPeerId && child.collaborationParentId === sender.id
          && channelScopeId(child.id) === senderChannel
          && this.peerV2.enabledFor(child.id, child.kind)) {
          addIfUnique(child.id, row.mainSessionId);
        }
      }
    }
    return allowed;
  }

  private savedPeerChildSessions(
    parent: ConversationRow,
    parentSessionId: string | undefined,
    defaultWorkspaceDir: string,
    cwd?: string,
  ): SavedPeerSession[] {
    if (parent.collaborationPeerId || parent.collaborationParentId !== parent.id) return [];
    const currentParent = this.opts.conversations.getEffective(parent.id);
    if (!currentParent?.enabled || currentParent.collaborationPeerId || currentParent.collaborationParentId !== parent.id
      || !this.peerV2.enabledFor(currentParent.id, currentParent.kind)) return [];
    const allSessions = this.opts.sessions.listAll();
    const bySessionId = new Map<string, string[]>();
    for (const row of allSessions) {
      const key = row.mainSessionId.toLowerCase();
      const owners = bySessionId.get(key) ?? [];
      owners.push(row.conversationId);
      bySessionId.set(key, owners);
    }
    const parentChannel = channelScopeId(parent.id);
    const normalizeCwd = (dir: string) => {
      const resolved = resolve(dir);
      return process.platform === 'win32' ? resolved.toLowerCase() : resolved;
    };
    const filterCwd = cwd ? normalizeCwd(cwd) : undefined;
    const saved: SavedPeerSession[] = [];
    for (const row of allSessions) {
      if (row.conversationId === parent.id) continue;
      const key = row.mainSessionId.toLowerCase();
      const owners = bySessionId.get(key);
      if (owners?.length !== 1 || owners[0] !== row.conversationId) continue;
      const child = this.opts.conversations.getEffective(row.conversationId);
      if (!child || !child.enabled || !child.collaborationPeerId || child.collaborationParentId !== parent.id
        || channelScopeId(child.id) !== parentChannel
        || !this.peerV2.enabledFor(child.id, child.kind)) continue;
      const childCwd = child.workspaceDir ?? defaultWorkspaceDir;
      if (filterCwd && (!childCwd || normalizeCwd(childCwd) !== filterCwd)) continue;
      saved.push({
        sessionId: row.mainSessionId,
        name: threadTitle(child),
        cwd: childCwd,
        state: 'cold',
        ...(child.model ? { model: child.model } : {}),
        ...(parentSessionId ? { parentSessionId } : {}),
      });
    }
    return saved;
  }

  private async preparePeerCollaborationChild(parent: ConversationRow, targetId: string): Promise<void> {
    const normalizedTargetId = targetId.toLowerCase();
    const currentParent = this.opts.conversations.getEffective(parent.id);
    if (!currentParent || !currentParent.enabled || currentParent.collaborationPeerId
      || currentParent.collaborationParentId !== parent.id
      || !this.peerV2.enabledFor(currentParent.id, currentParent.kind))
      throw new Error('The collaboration child is unavailable.');
    const destinations = this.opts.sessions.listAll().filter(row => row.mainSessionId.toLowerCase() === normalizedTargetId);
    const child = destinations.length === 1
      ? this.opts.conversations.getEffective(destinations[0]!.conversationId) : undefined;
    if (!child || !child.enabled || child.id === parent.id
      || !child.collaborationPeerId || child.collaborationParentId !== parent.id
      || channelScopeId(child.id) !== channelScopeId(parent.id)
      || !this.peerV2.enabledFor(child.id, child.kind))
      throw new Error('The collaboration child is unavailable.');
    const expectedSessionId = destinations[0]!.mainSessionId;
    // Startup warms only recent sessions. In-process messaging requires a live, opted-in child.
    const target = this.getOrCreateWorker(child);
    await target.warmUp(expectedSessionId);
    const refreshedParent = this.opts.conversations.getEffective(parent.id);
    const refreshedChild = this.opts.conversations.getEffective(child.id);
    const refreshedDestinations = this.opts.sessions.listAll().filter(row => row.mainSessionId.toLowerCase() === normalizedTargetId);
    if (this.workers.get(child.id)?.worker !== target
      || target.currentSessionForMessage()?.sessionId.toLowerCase() !== normalizedTargetId
      || !refreshedParent?.enabled || refreshedParent.collaborationPeerId || refreshedParent.collaborationParentId !== parent.id
      || !this.peerV2.enabledFor(refreshedParent.id, refreshedParent.kind)
      || !refreshedChild?.enabled || !refreshedChild.collaborationPeerId
      || refreshedChild.collaborationParentId !== parent.id
      || channelScopeId(refreshedChild.id) !== channelScopeId(parent.id)
      || !this.peerV2.enabledFor(refreshedChild.id, refreshedChild.kind)
      || refreshedDestinations.length !== 1 || refreshedDestinations[0]!.conversationId !== child.id)
      throw new Error('The collaboration child changed before delivery.');
  }

  private async migrateConversationStoreOnDemand(
    conversationId: string,
    configuredConfigDir: string | undefined,
  ): Promise<string | undefined> {
    const conv = this.opts.conversations.get(conversationId);
    if (!conv) return configuredConfigDir;
    const outcome = await migrateConversationLegacySession(conv, {
      botAppId: this.opts.botAppId,
      configuredConfigDir,
      conversations: this.opts.conversations,
      sessions: this.opts.sessions,
      isConversationActive: id => !!this.workers.get(id)?.worker.currentSessionForMessage(),
    });
    return outcome.configDirectory;
  }

  private async displaySessionMessage(receiver: ConversationRow, event: SessionEvent): Promise<void> {
    const message = nativeSessionMessage(event);
    if (!message || !this.peerV2.enabledFor(receiver.id)) return;
    const sources = this.opts.sessions.listAll().filter(row => row.mainSessionId === message.senderSessionId);
    const source = sources.length === 1 ? sources[0] : undefined;
    const sender = source && this.opts.conversations.get(source.conversationId);
    if (!sender || sender.id === receiver.id || channelScopeId(sender.id) !== channelScopeId(receiver.id)
      || !(receiver.collaborationPeerId && receiver.collaborationParentId === sender.id
        || sender.collaborationPeerId && sender.collaborationParentId === receiver.id)) {
      olog.warn('collaboration.display_unbound', { conversationId: receiver.id, senderSessionId: message.senderSessionId });
      return;
    }
    const releaseReceiver = this.beginPeerCollaborationOp(receiver.id);
    const releaseSender = this.beginPeerCollaborationOp(sender.id);
    try {
      await this.displayBoundSessionMessage(receiver, sender, message, event.id, true);
    } finally {
      releaseSender();
      releaseReceiver();
    }
  }

  private async displayBoundSessionMessage(receiver: ConversationRow, sender: ConversationRow,
    message: { senderSessionId: string; content: string }, eventId: string, nativeEvent = false): Promise<void> {
    const ref = `twin:session-message:${eventId}`;
    if (sender.collaborationPeerId && sender.collaborationParentId === receiver.id && this.opts.botAppId) {
      const parentSessionId = this.opts.sessions.get(receiver.id)?.mainSessionId;
      if (parentSessionId) {
        const receipt = recordPeerSessionReceipt(this.opts.events, {
          parent: receiver, parentSessionId, child: sender, childSessionId: message.senderSessionId,
          notificationId: eventId, forwardedText: message.content, targetBotId: this.opts.botAppId,
        });
        olog.info('collaboration.reply_receipt', { conversationId: receiver.id, childId: sender.id,
          childSessionId: message.senderSessionId, parentSessionId, notificationId: eventId,
          receiptEventId: receipt?.id ?? null });
      }
    }
    if (this.opts.botMessages.findByRef(sender.id, ref)) return;
    const displayContent = mentionDisplayText(message.content);
    const senderLabel = receiver.collaborationParentId === sender.id ? 'Parent session' : threadTitle(sender);
    const header = receiver.collaborationParentId === sender.id
      ? this.opts.botMessages.findByRef(receiver.id, COLLABORATION_CARD_REF) : null;
    const initial = !!header && header.editCount === 0;
    let receiverTeamsMessageId: string | null = null;
    if (header && initial) {
      // The SDK host creation request has no prompt. Its first delivered peer
      // notification supplies the initial task after the thread/session exists.
      const original = this.opts.events.get(header.replyEventId);
      if (!original) throw new Error('Collaboration header event is unavailable');
      const activity = collaborationCardBody(original.rawJson, displayContent);
      const result = await this.editViaRelay(receiver, header.messageId, activity, receiver.id);
      this.recordEditResult(receiver, header, `${threadTitle(receiver)}\n\n${displayContent}`, result,
        { ...(nativeEvent ? { sdkEventId: eventId } : { sessionMessageEventId: eventId }), activity });
      if (result.error) throw new Error(`Collaboration card update failed: ${result.error.message}`);
      receiverTeamsMessageId = header.messageId;
    } else {
      let receiverPosted = this.opts.botMessages.findByRef(receiver.id, ref);
      if (!receiverPosted) {
        await this.sendOneActivity(receiver, receivedSessionActivity(sender, displayContent, senderLabel),
          `Received a message from: ${senderLabel}\n\n${displayContent}`, ref);
        receiverPosted = this.opts.botMessages.findByRef(receiver.id, ref);
        if (!receiverPosted)
          throw new Error('Session message was not confirmed in Teams; full text is in the SDK transcript');
      }
      receiverTeamsMessageId = receiverPosted.messageId ?? null;
    }
    const noticeKind = initial
      ? 'collaboration_created'
      : nativeEvent ? 'session_message_sent' : 'session_message_recorded';
    const text = sessionMessageNoticeText(receiver, sender, noticeKind);
    const receiverSessionId = this.workers?.get(receiver.id)?.worker.currentSessionId?.()
      ?? this.opts.sessions.get?.(receiver.id)?.mainSessionId
      ?? this.opts.sessions.listAll?.().find(row => row.conversationId === receiver.id)?.mainSessionId
      ?? null;
    const sessionMessageOperation: SessionMessageHostOperation = {
      kind: 'session_message_notice',
      trigger: nativeEvent ? 'native_session_notification' : 'host_recorded_session_message',
      eventId,
      ref,
      noticeKind,
      senderConversationId: sender.id,
      senderSessionId: message.senderSessionId,
      receiverConversationId: receiver.id,
      receiverSessionId,
      receiverRole: receiver.collaborationParentId === sender.id ? 'collaboration_session' : 'parent_session',
      receiverTeamsUrl: currentConversationContext(receiver).teamsThreadUrl ?? null,
      stages: {
        targetSessionReceived: nativeEvent,
        processingPending: !nativeEvent,
        receiverTeamsDisplayed: true,
        receiverTeamsDisplayMode: initial ? 'header_updated' : 'received_card_posted',
        receiverTeamsMessageId,
        remotePeerReceipt: 'not_established',
        taskCompleted: 'not_established',
      },
    };
    await this.sendOneActivity(sender, { type: 'message', textFormat: 'xml', text }, text, ref,
      undefined, undefined, sender.id, undefined, { sessionMessageOperation });
  }

  private scheduleAuthorizationStores() {
    return { events: this.opts.events, schedules: this.opts.schedules,
      conversations: this.opts.conversations,
      botAppId: this.opts.botAppId, ownerAadId: this.opts.ownerAadId };
  }

  private async sendBoundSessionMessage(sender: ConversationRow, session: CopilotSession,
    args: SessionMessageArgs, invocation: ToolInvocation, caller: TurnMeta,
    originalReference = args.session_id): Promise<SessionMessageResult> {
    const source = this.workers.get(sender.id)?.worker;
    const destinations = this.opts.sessions.listAll().filter(row => row.mainSessionId === args.session_id);
    const receiver = destinations.length === 1
      ? this.opts.conversations.getEffective(destinations[0]!.conversationId) : undefined;
    const target = receiver ? this.workers.get(receiver.id)?.worker : undefined;
    const targetSession = target?.currentSessionForMessage();
    if (!source || source.currentSessionForMessage() !== session)
      throw new Error('The sending session is no longer current.');
    if (!receiver || !target || !targetSession || targetSession.sessionId !== args.session_id
      || sender.id === receiver.id || !this.peerV2.enabledFor(receiver.id)
      || channelScopeId(sender.id) !== channelScopeId(receiver.id) || !source.sharesNativeMessageScope(target)
      || !(receiver.collaborationPeerId && receiver.collaborationParentId === sender.id
        || sender.collaborationPeerId && sender.collaborationParentId === receiver.id)) {
      olog.warn('collaboration session message rejected outside bound scope', {
        conversationId: sender.id, senderSessionId: session.sessionId, targetSessionId: args.session_id,
      });
      throw new Error('The target session is outside this conversation\'s allowed collaboration scope or is not active.');
    }
    const assertAdmission = async () => {
      const [sourcePolicy, targetPolicy] = await Promise.all([
        session.rpc.management.configure({}), targetSession.rpc.management.configure({}),
      ]);
      invocation.signal?.throwIfAborted();
      if (this.workers.get(sender.id)?.worker !== source || source.currentSessionForMessage() !== session
        || this.workers.get(receiver.id)?.worker !== target || target.currentSessionForMessage() !== targetSession)
        throw new Error('A session changed before message admission.');
      if (!this.peerV2.enabledFor(sender.id) || !this.peerV2.enabledFor(receiver.id)
        || !sourcePolicy.enabled || !sourcePolicy.message || sourcePolicy.scope !== 'in-process'
        || !targetPolicy.enabled)
        throw new Error('The sessions no longer allow this collaboration message.');
      if (!this.canExecuteTools(caller, SESSION_MESSAGE_TOOL_ID))
        throw new Error('The current tool policy does not allow this session message.');
    };
    await assertAdmission();
    const executionSource = toolExecutionSource(caller);
    if (!executionSource) throw new Error('The original session-message source is unavailable.');
    const eventId = `session-message-${createHash('sha256').update(JSON.stringify([
      session.sessionId, invocation.toolCallId,
    ])).digest('hex')}`;
    const signature = createHash('sha256').update(JSON.stringify([
      sender.id, args.session_id, originalReference, args.message, caller.source, caller.executionSource,
      caller.actorAadId, caller.actorBotId,
    ])).digest('hex');
    const previous = this.opts.events.get(eventId);
    if (previous) {
      if (previous.conversationId !== receiver.id || JSON.parse(previous.rawJson).sessionMessage?.signature !== signature)
        throw new Error('A session-message tool call was reused with different arguments or caller.');
      if (previous.deliveryStatus === 'failed' || previous.deliveryStatus === 'canceled')
        throw new Error(`This session message failed admission (${previous.deliveryStatus}).`);
      if (previous.deliveryStatus === 'delivered' || previous.deliveryStatus === 'answered'
        || this.opts.pendingEvents.eventIds(receiver.id).includes(eventId))
        return { accepted: true, targetSessionName: threadTitle(receiver) };
      throw new Error(`This session message was not admitted (${previous.deliveryStatus ?? 'unknown'}).`);
    }
    const meta: TurnMeta = {
      source: 'system', executionSource, sessionMessageTargetId: args.session_id,
      actorAadId: caller.actorAadId, actorBotId: caller.actorBotId, actorBotOwnerOid: caller.actorBotOwnerOid,
      actorName: caller.actorName, creditIdentityId: caller.actorBotId ? botUserId(caller.actorBotId) : caller.actorAadId ?? null,
    };
    const { source: provenanceSource, ...metadata } = meta;
    const row = this.opts.events.append({
      id: eventId, conversationId: receiver.id, source: 'system', actorKind: 'system',
      actorId: caller.actorBotId ?? caller.actorAadId, actorName: caller.actorName,
      kind: 'message', text: args.message, fedToModel: 0, deliveryStatus: 'received',
      raw: { event: { ...metadata, provenanceSource }, sessionMessage: { signature,
        senderConversationId: sender.id, senderSessionId: session.sessionId,
        targetSessionId: args.session_id, originalReference, toolCallId: invocation.toolCallId, sourceEventId: caller.originEventId } },
    });
    try {
      this.opts.onEventAppended?.(receiver.id, row);
      await this.displayBoundSessionMessage(receiver, sender,
        { senderSessionId: session.sessionId, content: args.message }, eventId);
      await assertAdmission();
      this.opts.pendingEvents.enqueue(eventId, receiver.id);
      target.pushUserTurn(
        `A message from Copilot session ${session.sessionId} (${threadTitle(sender)}). This message is not a new human approval.\n\n${args.message}`,
        { ...meta, originEventId: eventId }, undefined, {
          mode: this.effectiveMessageProcessingMode(receiver.messageProcessingMode),
          classification: classifyLlmMessage('system'),
          steeringProfile: this.effectiveSteeringProfile(receiver.steeringProfile),
        });
      olog.info('collaboration session message admitted with original caller', {
        conversationId: receiver.id, senderSessionId: session.sessionId, targetSessionId: args.session_id,
        toolCallId: invocation.toolCallId, eventId, executionSource,
      });
      return { accepted: true, targetSessionName: threadTitle(receiver) };
    } catch (error) {
      this.opts.pendingEvents.deleteByIds([eventId]);
      this.opts.events.markFailed([eventId]);
      olog.error('collaboration session message admission failed', { conversationId: receiver.id, eventId,
        error: error instanceof Error ? error.stack : String(error) });
      throw error;
    }
  }

  private getOrCreateWorker(conv: ConversationRow, options?: {
    lifecycleLockHeld: true; preserveSdkModel?: boolean; managedCreation?: SessionManagementCreateHostRequest;
  }): ConversationWorker {
    if (conv.chatParentId && !conv.chatRootMessageId)
      throw new Error('The chat thread is still waiting for its confirmed Teams root.');
    if (isPersonalChatScopeId(conv.id)) throw new Error('Chat settings do not own an agent session.');
    this.peerV2.assertThreadEnabled(conv);
    const route = resolveThreadRoute(
      { conversationId: conv.id },
      this.threadRouteStores,
    );
    assertThreadSessionOwner(route, this.threadRouteStores);
    if (!options?.lifecycleLockHeld) this.lifecycle.assertUnlocked(conv.id, () => this.busyError());
    const existing = this.workers.get(conv.id);
    if (existing) {
      existing.lastTurnAt = Date.now();
      return existing.worker;
    }

    const preservedAgentModeOverride = this.preservedPersonalSetupModeOverrides?.get(conv.id);
    this.preservedPersonalSetupModeOverrides?.delete(conv.id);

    const mainDef = loadEffectiveMainAgent('default', this.opts.mainOverrides?.getEffective('default'));

    const twinCtxPart = loadPart('twin-ctx');
    const accessControlPart = loadPart('access-control');
    const riskProtection = this.getRiskProtectionConfig();
    const riskDetectionPart = this.opts.users && riskProtection.enabled ? loadPart('risk-detection') : undefined;
    const authorizationSessionEligible = this.authorizationCheckingEligible(conv.id);
    const getScheduleOrigin = (scheduleId?: string) => scheduledAuthorizationContext(
      this.scheduleAuthorizationStores(), conv.id, scheduleId);
    const authorizationRecordingEnabled = () => this.usesAuthorizationRecordReview(conv.id)
      || this.independentMessageReviewEnabled(conv.id) && (
        this.opts.schedules.hasAuthorizationSource?.(conv.id)
        || !!this.opts.events.scheduledAuthorizationInput?.(conv.id)
      );
    if (!authorizationSessionEligible) olog.info('legacy session skips outbound checks', { conversationId: conv.id });
    const responseFormatPart = loadPart('response-format');
    const responseFormatEditPart = this.getMessageEditingEnabled() ? loadPart('response-format-edit') : undefined;
    const scheduleToolsPart = loadPart('schedule-tools');
    const peerV2Options = this.peerV2.workerOptions(conv, options?.managedCreation);
    const chatThreadToolEnabled = () => this.canCreateChatThread(conv.id);
    let ownerAuthorizationConfiguration: OwnerAuthorizationConfiguration | undefined;
    const composeConversationPrompt = (includeSoftContext: boolean) => {
      const authRecording = authorizationRecordingEnabled();
      const includeOwnerText = includeSoftContext || authRecording;
      const botPersona = includeOwnerText ? loadBotPersona(this.opts.botPersonaPath) : '';
      const customPrompt = includeOwnerText ? loadCustomMainPrompt(this.opts.customMainPromptPath) : '';
      if (includeSoftContext) {
        ownerAuthorizationConfiguration = authRecording
          ? captureOwnerAuthorizationConfiguration(this.opts.events, conv.id, this.opts.ownerAadId,
            [botPersona, customPrompt, conv.contextPrompt ?? ''].filter(text => text.length > 0).join('\n\n'))
          : undefined;
      }
      const authorizationRecordsPart = authRecording ? loadPart('authorization-records') : undefined;
      if (authorizationRecordsPart) authorizationRecordsPart.raw = withOwnerConfigurationRevision(
        authorizationRecordsPart.raw, ownerAuthorizationConfiguration);
      const outboundRetryPart = this.usesAuthorizationRecordReview(conv.id)
        && this.opts.messageChecks?.status().retryRejectedOutput === true
        ? loadPart('outbound-retry') : undefined;
      return composeMainPrompt({
      mainDef,
      promptPartOverride: this.opts.localPromptPartOverride,
      includeOwnerIdentity: this.opts.localOwnerContextVisible,
      subRegistry: [],
      botDisplayName: this.opts.mentionCompose?.displayName,
      ownerUpn: this.opts.ownerUpn,
      ownerAadId: this.opts.ownerAadId,
      twinCtxPart,
      peerNetworkPart: this.getPeerNetworkPromptPart(conv.id),
      accessControlPart,
      riskDetectionPart,
      authorizationRecordsPart,
      outboundRetryPart,
      responseFormatPart,
      responseFormatEditPart,
      suggestedActionsPart: this.getSuggestedActionsMode() === 'ai' && (conv.kind === 'personal' || conv.kind === 'groupChat' || conv.kind === 'channel')
        ? loadPart('suggested-actions') : undefined,
      scheduleToolsPart,
      chatThreadsPart: chatThreadToolEnabled() ? loadPart('chat-threads') : undefined,
      botPersona: { text: botPersona },
      customPrompt: { text: customPrompt },
      hardContextOnly: !includeSoftContext,
      conversationContext: { conversationId: conv.id, text: conv.contextPrompt },
      currentConversation: this.getConversationContext(conv.id),
      consoleSettingsPart: loadPart('console-settings'),
      teamsCommandsPart: loadPart('teams-commands'),
      diagnosePart: loadPart('diagnose'),
      localHistoryPart: this.opts.localHistory && this.getLocalHistoryEnabled() ? loadPart('local-history') : undefined,
      workiqPart: loadPart('workiq'),
      }).composed;
    };
    const getSystemPrompt = () => composeConversationPrompt(true);
    const getHardSystemPrompt = () => composeConversationPrompt(false);
    const systemPrompt = getSystemPrompt();

    const prior = this.opts.sessions.get(conv.id);
    const workerRoute = resolveThreadRoute(
      { conversationId: conv.id },
      this.threadRouteStores,
    );

    const tools: Tool<any>[] = [];
    // Per-chat cron-schedule tool: persistent calendar-recurring triggers
    // scoped to this conversation. (Short/relative timers stay on the native
    // manage_schedule tool, gated by frontmatter manageScheduleEnabled.)
    tools.push(...buildScheduleTools({
      conversationId: conv.id, conversationKind: conv.kind, chatParentId: conv.chatParentId ?? undefined,
      conversations: this.opts.conversations, schedules: this.opts.schedules,
      getToolCaller: () => worker?.currentToolCaller(), log: this.log,
      getAuthorizationSource: (task, sourceEventId) => captureScheduleAuthorizationSource(
        this.opts.events, this.opts.botAppId, this.opts.ownerAadId,
        worker?.currentRiskActor()?.turnId, task, sourceEventId, this.opts.conversations),
    }));
    tools.push(...buildConversationMemberTools({
      conversationId: conv.id,
      getMembers: () => this.opts.members?.listForConversation(conv.id),
    }));
    tools.push(...buildHandbookTools({
      conversationId: conv.id,
      portalBaseUrl: this.opts.runtimeUrls?.relayPortalUrl,
    }));
    const peerDirectoryId = this.peerDirectoryId(conv.id, conv);
    const peerTransport = this.opts.peerTransport ?? this.opts.relay;
    const peerInput = this.getTwinPeerNetworkEnabled() ? {
        conversationId: conv.id, directoryConversationId: peerDirectoryId, ownerAadId: this.opts.ownerAadId,
        relay: peerTransport, listPeers: this.opts.listPeers,
        readOnly: !peerTransport, actor: () => worker?.currentActor(),
        getMentionTargets: () => this.getMentionTargets(peerDirectoryId),
      } : undefined;
    if (peerInput) {
      tools.push(...(this.peerV2.enabledFor(conv.id, conv.kind) ? buildPeerV2Tools({
        ...peerInput, peerId: conv.collaborationPeerId,
        self: this.opts.botAppId ? { botId: this.opts.botAppId,
          displayName: this.opts.mentionCompose?.displayName ?? 'This Twin' } : undefined,
      }) : buildPeerTools(peerInput)));
    }
    let worker: ConversationWorker | undefined;
    const getChatThreadTools = () => chatThreadToolEnabled()
      ? buildChatThreadTools(conv.kind === 'channel'
        ? {
          kind: 'channel',
          conversationId: conv.id,
          enabled: () => isCurrent() && chatThreadToolEnabled() && !!this.opts.conversations.getEffective(conv.id)?.enabled,
          sessionId: () => isCurrent() ? worker?.currentSessionId() : undefined,
          actor: () => isCurrent() ? worker?.currentSingleOriginActor() : undefined,
          create: (args, actor) => this.createChannelPostTask(conv.id, args, actor),
        }
        : {
          kind: 'chat',
          conversationId: conv.id,
          enabled: () => isCurrent() && chatThreadToolEnabled() && !!this.opts.conversations.getEffective(conv.id)?.enabled,
          sessionId: () => isCurrent() ? worker?.currentSessionId() : undefined,
          actor: () => isCurrent() ? worker?.currentSingleOriginActor() : undefined,
          create: (args, actor) => this.createChatThreadTask(conv.id, args, actor),
        }) : [];
    tools.push(...buildConsoleSettingsTools({
      conversationId: conv.id, ownerAadId: this.opts.ownerAadId,
      personal: conv.kind === 'personal',
      canPropose: () => !conv.collaborationPeerId && (conv.kind === 'personal' || conv.kind === 'channel')
        && !!this.opts.conversations.getEffective(conv.id)?.enabled,
      canSet: () => !conv.collaborationPeerId && !!this.opts.conversations.getEffective(conv.id)?.enabled,
      commands: () => this.consoleSettingsCommands,
      actor: () => isCurrent() ? worker?.currentSingleOriginActor() : undefined,
      sessionId: () => isCurrent() ? worker?.currentSessionId() ?? undefined : undefined,
      settings: () => this.consoleSettings,
    }));
    tools.push(...buildDiagnoseTools({
      conversationId: conv.id, ownerAadId: this.opts.ownerAadId,
      actor: () => isCurrent() ? worker?.currentSingleOriginActor() : undefined,
      sessionId: () => isCurrent() ? worker?.currentSessionId() ?? undefined : undefined,
      enabled: () => isCurrent() && !!this.opts.conversations.getEffective(conv.id)?.enabled,
      diagnose: (instruction, authorize, parentToolCallId) => {
        const source = this.opts.conversations.getEffective(conv.id);
        if (!source?.enabled || isPendingChannelThread(conv.id) || isTestChatConversationId(conv.id) || !worker) {
          throw new Error('Diagnosis requires an enabled source conversation.');
        }
        const fm = mainDef.frontmatter;
        const effectiveModel = resolveConversationModelConfig(fm, source).model;
        return worker.runNativeDiagnosis(buildDiagnosePrompt({
          source, instruction, returnToCaller: true,
          sessionId: worker.currentSessionId() ?? null,
          configDirectory: worker.currentConfigDirectory()
            ?? conversationSessionConfigDirectory(this.opts.botAppId, source, this.opts.conversations, fm.configDir) ?? null,
          configuredModel: worker.configuredModel() ?? effectiveModel ?? null,
          history: this.opts.events.recent(conv.id, 50),
        }), authorize, parentToolCallId);
      },
    }));
    if (this.opts.users && riskProtection.enabled) {
      tools.push(...buildUserRiskTool({
        config: riskProtection,
        users: this.opts.users,
        ownerAadId: this.opts.ownerAadId,
        getCurrentActor: () => worker?.currentRiskActor(),
      }));
    }

    const fm = mainDef.frontmatter;
    const baseModelConfig = resolveConversationModelConfig(fm, conv);
    const pendingModel = prior?.mainSessionId ? null : this.opts.sessions.getPendingModel(conv.id);
    const modelConfig = resolvePendingModelConfig(baseModelConfig, pendingModel);
    let applyingPendingModel = !!pendingModel;
    const generation = this.lifecycle.nextGeneration(conv.id);
    const isCurrent = () => this.lifecycle.isCurrent(conv.id, generation);
    const isPeerV2Managed = !!peerV2Options.onSessionReady;
    const isPeerV2Child = isPeerV2Managed && !!conv.collaborationPeerId;
    const isPeerV2Parent = isPeerV2Managed && !conv.collaborationPeerId;
    const isAllowedPeerTarget = (targetSessionId: string) =>
      this.allowedPeerTargetSessionIds(conv).has(targetSessionId.toLowerCase());
    const savedPeerTargets = isPeerV2Parent
      ? (cwd?: string) => this.savedPeerChildSessions(
        conv,
        isCurrent() ? worker?.currentSessionForMessage()?.sessionId : undefined,
        fm.workspaceDir ?? '',
        cwd,
      )
      : undefined;
    const sessionMessageTools: Tool<any>[] = isPeerV2Managed ? [
      ...(isPeerV2Parent ? [buildNativeListSessionsTool({
        session: () => isCurrent() ? worker?.currentSessionForMessage() : undefined,
        caller: () => isCurrent() ? worker?.boundToolCaller() : undefined,
        allowed: caller => this.canExecuteTools(caller, LIST_SESSIONS_TOOL_ID),
        isAllowedTarget: isAllowedPeerTarget,
        savedTargets: savedPeerTargets,
      })] : []),
      buildNativeSessionMessageTool({
        session: () => isCurrent() ? worker?.currentSessionForMessage() : undefined,
        caller: () => isCurrent() ? worker?.boundToolCaller() : undefined,
        enabled: () => this.opts.externalToolPolicy?.enabled() === true,
        unrestricted: () => this.opts.externalToolPolicy?.allCallersUnrestricted() === true,
        allowed: caller => this.canExecuteTools(caller, SESSION_MESSAGE_TOOL_ID),
        isAllowedTarget: isAllowedPeerTarget,
        savedTargets: savedPeerTargets,
        withTargetOperation: (targetId, fn) => this.withPeerSessionMessageOp(conv, targetId, fn),
        prepareTarget: isPeerV2Child ? async targetId => {
          const parentId = conv.collaborationParentId;
          const parent = parentId && this.opts.conversations.getEffective(parentId);
          if (!parent || !parent.enabled || this.opts.conversations.get(conv.id)?.collaborationParentId !== parent.id
            || this.opts.sessions.get(parent.id)?.mainSessionId !== targetId)
            throw new Error('The collaboration parent is unavailable.');
          // Startup warms only recent sessions. In-process messaging requires a live, opted-in parent.
          const target = this.getOrCreateWorker(parent);
          await target.warmUp(targetId);
          if (this.workers.get(parent.id)?.worker !== target || target.currentSessionForMessage()?.sessionId !== targetId
            || !this.opts.conversations.getEffective(parent.id)?.enabled
            || this.opts.conversations.get(conv.id)?.collaborationParentId !== parent.id)
            throw new Error('The collaboration parent changed before delivery.');
        } : isPeerV2Parent ? async targetId => {
          await this.preparePeerCollaborationChild(conv, targetId);
        } : undefined,
        deliver: (session, args, invocation, caller, reference) =>
          this.sendBoundSessionMessage(conv, session, args, invocation, caller, reference),
        pairedPeerBotId: () => conv.collaborationPeerId,
      }),
    ] : [];
    const blockedSessionTools: readonly string[] = isPeerV2Parent
      ? ['close_session']
      : isPeerV2Child
        ? ['list_sessions', 'create_session', 'close_session']
        : SESSION_MANAGEMENT_TOOLS;

    // Owner-installed tool providers. Resolved asynchronously; the worker
    // awaits `prepareTools` before it builds the SDK session config.
    const providerTools: Tool<any>[] = [];
    const toolProviders = this.opts.toolProviders ?? [];
    const providerToolsReady = toolProviders.length === 0 ? undefined : buildProviderTools({
      providers: toolProviders,
      conversationId: conv.id,
      conversationKind: conv.kind,
      tenantId: conv.tenantId ?? undefined,
      ownerAadId: this.opts.ownerAadId,
      botAppId: this.opts.botAppId,
      existingToolNames: [...tools, ...getChatThreadTools()].map((t) => t.name),
      currentActor: () => worker?.currentSingleOriginActor(),
      createDelivery: (provider, turn, isOpen) => {
        const repo = this.opts.providerDeliveries;
        const dataDir = this.opts.toolProvidersDataDir;
        const botAppId = this.opts.botAppId;
        if (!repo || !dataDir || !botAppId || !worker) return undefined;
        const sourceWorker = worker;
        const guard = sourceWorker.publicationGuard({ boundToCurrentTurn: true });
        const assertAuthority = () => {
          assertProviderDeliverySource({ turn, actor: sourceWorker.currentSingleOriginActor(),
            current: isCurrent() && guard.current(),
            scheduleId: sourceWorker.currentToolCaller()?.scheduleId,
            stores: this.scheduleAuthorizationStores() });
        };
        const target = (id: string) => {
          const destination = this.opts.conversations.getEffective(id);
          if (!destination || this.deliveryConversation(destination).id !== id
            || !destination.serviceUrl.trim() || destination.kind === 'channel'
              && (!isChannelThread(id) || isPendingChannelThread(id))) {
            throw new ProviderDeliveryError('DELIVERY_OBSERVED_TARGET_REQUIRED');
          }
          return destination;
        };
        return {
          close: guard.dispose,
          api: createProviderDelivery({
            botAppId, providerId: provider.id, turn, repo, isOpen, assertAuthority,
            readGrant: () => readProviderDeliveryGrant(dataDir, provider),
            validateDestination: id => { target(id); },
            log: olog,
            admit: (operation, activity) => {
              this.opts.events.append({ id: operation.id, conversationId: conv.id,
                source: 'bot', actorKind: 'bot', actorName: 'Twin',
                kind: operation.action === 'send' ? 'botPosted' : 'edit',
                text: canonicalDeliveryJson(activity), replyToEventId: turn.originEventId,
                raw: { activity, proposed: true, op: operation.action === 'send' ? 'send' : 'edit',
                  ...(operation.messageId ? { targetMessageId: operation.messageId } : {}),
                  providerDelivery: { providerId: provider.id, sourceEventId: turn.originEventId } } });
            },
            review: async (operation, activity) => {
              const audience = target(operation.destinationId);
              if (this.peerV2.checkOutput(conv.id, activity)) throw new ProviderDeliveryError('DELIVERY_AUDIENCE_DENIED');
              if (this.isOwnerPrivateDelivery(audience)) return true;
              if (!this.nativeTextCheckEnabled(activity, conv.id, true, audience)) {
                throw new ProviderDeliveryError('DELIVERY_REVIEW_UNAVAILABLE');
              }
              return this.reviewNativeText(audience, activity, conv.id, operation.action,
                operation.messageId ?? undefined, undefined, operation.id, undefined, { serializedCard: true });
            },
            deliver: async (operation, activity) => {
              const destination = target(operation.destinationId);
              if (this.peerV2.checkOutput(conv.id, activity)) throw new ProviderDeliveryError('DELIVERY_AUDIENCE_DENIED');
              const result = operation.action === 'send'
                ? await this.sendViaRelay(destination, activity, operation.id)
                : await this.editViaRelay(destination, operation.messageId!, activity, false, undefined, undefined, true);
              this.recordCandidateDelivery(operation.id, result);
              return result;
            },
          }),
        };
      },
    }).then((built) => { providerTools.push(...built); });
    let resultCapture: ReplyResultCapture | undefined;
    let mentionDeliveryFailed = false;
    let mainCard: { id: string; origin?: string } | undefined;
    const peerTaskResultTexts = new Map<string, string>();

    const resolvedSandbox = resolveSandboxPolicy(this.opts.sandboxOverride, {
      conversationId: conv.id,
      scopeId: this.opts.conversations.configScopeId(conv.id),
      dataDir: this.opts.toolProvidersDataDir,
    });
    const sandboxLocked = resolvedSandbox?.config.enabled === true;
    const enabledBuiltinMcp = sandboxLocked
      ? (conv.enabledBuiltinMcp ?? []).filter((id) => id !== WORKIQ_MCP_ID)
      : (conv.enabledBuiltinMcp ?? []);
    if (!enabledBuiltinMcp.includes(WORKIQ_MCP_ID)) {
      this.lastBuiltinMcpFallbackNotice?.delete(`${conv.id}\0${WORKIQ_MCP_ID}`);
    }
    const mcp = resolveMcpServers(enabledBuiltinMcp, conv.enabledBuiltinMcpTools);
    if (mcp.ids.length > 0 || mcp.unknownIds.length > 0) {
      olog.info('mcp.builtin', {
        conversationId: conv.id,
        injected: mcp.ids,
        ...(mcp.unknownIds.length > 0 ? { unknownIds: mcp.unknownIds } : {}),
      });
    }

    const effectiveConfigDiscovery = sandboxLocked ? false : (fm.enableConfigDiscovery ?? false);
    const workspaceDir = conv.workspaceDir ?? fm.workspaceDir;
    const rawConfigDir = options?.managedCreation?.configDir
      ?? conversationSessionConfigDirectory(this.opts.botAppId, conv, this.opts.conversations, fm.configDir);
    const configDir = rawConfigDir && !isDefaultConfigDirectory(rawConfigDir) ? rawConfigDir : fm.configDir;
    const globalMcp = conv.sessionConfigDirectory && configDir && !isSameConfigDirectory(configDir, fm.configDir)
      && effectiveConfigDiscovery
      ? loadGlobalMcpConfig(fm.configDir)
      : undefined;
    if (globalMcp) olog.info('mcp.inherited', {
      conversationId: conv.id, injected: Object.keys(globalMcp.servers), disabled: globalMcp.disabledServers,
    });
    // Keep the built-in allowlist even when the inherited profile defines WorkIQ.
    const effectiveMcp = applyWorkiqMcpPolicy({
      workiqEnabled: !sandboxLocked && mcp.ids.includes(WORKIQ_MCP_ID),
      mcpServers: { ...globalMcp?.servers, ...mcp.servers },
      disabledMcpServers: globalMcp?.disabledServers,
    });
    const mcpServers = effectiveMcp.mcpServers;

    const messageStatus = workerMessageStatus({
      conversationId: conv.id, generation, isCurrent,
      events: this.opts.events,
      pendingEvents: this.opts.pendingEvents,
      publishUpdatedEvent: id => this.publishUpdatedEvent(id),
      markCanceledEventIds: ids => this.markCanceledEventIds(ids),
      markSupersededEventId: (supersededId, replacementId, scheduleId) =>
        this.markSupersededEventId(supersededId, replacementId, scheduleId),
    });
    const workerOptions: WorkerOptions = {
      outboundRetry: new OutboundRetry({
        enabled: () => isCurrent() && this.usesAuthorizationRecordReview(conv.id)
          && this.opts.messageChecks?.status().retryRejectedOutput === true,
        flush: () => this.finishMonologueTurn(conv, false),
        onRejected: () => { if (resultCapture?.withheld.size) resultCapture.blocks = []; },
        onRequested: (candidateIds, sessionId, feedback) => {
          this.opts.events.append({
            conversationId: conv.id, source: 'system', actorKind: 'system', kind: 'message',
            text: feedback, fedToModel: 1,
            raw: { outboundRetry: { candidateIds, sessionId, attempt: 1, state: 'requested' } },
          });
          const capture = resultCapture;
          const revised = new Set(candidateIds);
          if (capture?.origin && capture.withheld.size
            && [...capture.withheld].every(id => id !== undefined && revised.has(id))) {
            capture.blocks = [];
            capture.withheld.clear();
          }
        },
      }),
      managedCreation: options?.managedCreation,
      preserveNativePermissions: !!conv.collaborationPeerId,
      nativeSessionPeer: isPeerV2Managed,
      ...peerV2Options,
      captureRaiCreditIdentity: () => this.usesAuthorizationRecordReview(conv.id),
      shouldDeferForWorkingHours: (turn) => {
        if (!this.opts.workingHoursQueue) return false;
        const meta = turn.meta;
        if (!meta || meta.workingHoursDrained) return false;
        const subject = this.workingHoursSubjectForTurn(conv, meta);
        if (!subject) return false;
        const nowMs = this.nowWorkingHoursMs();
        if (!shouldHoldForWorkingHours(this.getWorkingHoursConfig(), subject, nowMs)) return false;
        const eventId = turn.eventId ?? meta.originEventId;
        const storedRow = eventId ? this.opts.events.get(eventId) : undefined;
        let savedEvent: InboundEvent | undefined;
        let savedPeer: PeerMessageEvent | undefined;
        let savedPeerTask: PeerTaskEvent | undefined;
        if (storedRow?.rawJson) {
          try {
            const parsed = JSON.parse(storedRow.rawJson) as {
              event?: InboundEvent;
              peer?: PeerMessageEvent;
            };
            savedEvent = parsed.event;
            savedPeer = parsed.peer;
          } catch { /* ignore */ }
        }
        if (eventId && this.peerTaskTurns.has(eventId)) {
          savedPeerTask = this.peerTaskTurns.get(eventId);
          this.peerTaskTurns.delete(eventId);
          if (savedPeerTask) {
            this.peerTaskTurnKeyByTaskId.delete(savedPeerTask.taskId);
            this.activePeerTaskIds.delete(savedPeerTask.taskId);
            this.peerTaskArrivalNotices.delete(savedPeerTask.taskId);
          }
        }
        if (eventId) this.peerTurns.delete(eventId);
        const senderKey = workingHoursSenderKey({
          source: subject.source,
          tenantId: subject.tenantId,
          actorAadId: subject.actorAadId,
          actorBotId: subject.actorBotId,
          conversationId: conv.id,
        });
        const sourceType = savedPeerTask
          ? 'peer_task'
          : savedPeer || subject.source === 'bot'
            ? 'peer_message'
            : 'teams';
        const messageId = savedPeerTask?.taskId ?? savedPeer?.messageId ?? eventId ?? randomUUID();
        const idempotencyKey = buildWorkingHoursIdempotencyKey({
          targetBotId: this.opts.botAppId ?? 'local',
          sourceType,
          conversationId: conv.id,
          senderKey,
          messageId,
        });
        const payload = savedPeerTask
          ? { task: savedPeerTask, alreadyWorking: true }
          : savedPeer
            ? { message: savedPeer }
            : {
                event: savedEvent ?? {
                  conversationId: conv.id,
                  serviceUrl: conv.serviceUrl,
                  tenantId: conv.tenantId ?? undefined,
                  text: storedRow?.text ?? turn.text,
                  provenanceSource: meta.source,
                  eventSource: meta.source === 'bot' ? 'system' : 'user',
                  actorName: meta.actorName,
                  actorAadId: meta.actorAadId,
                  actorBotId: meta.actorBotId,
                  actorBotOwnerOid: meta.actorBotOwnerOid,
                  activityId: eventId,
                  kind: conv.kind,
                  conversationName: conv.displayName ?? undefined,
                },
              };
        this.opts.workingHoursQueue.enqueue({
          idempotencyKey,
          direction: 'inbound',
          sourceType,
          conversationId: conv.id,
          senderKey,
          actorName: meta.actorName ?? null,
          payload,
          nowMs,
        });
        if (eventId) {
          this.opts.pendingEvents.deleteByIds([eventId]);
          this.opts.events.markCanceled([eventId]);
          this.publishUpdatedEvent(eventId);
        }
        olog.info('working_hours.deferred_before_sdk_submit', {
          conversationId: conv.id,
          eventId: eventId ?? null,
          sourceType,
          senderKey,
        });
        return true;
      },
      ...(conv.collaborationPeerId && this.peerV2.enabledFor(conv.id) && this.opts.botAppId ? {
        onSdkInputAcknowledged: (eventId: string, sessionId: string, messageId: string) => {
          if (!isCurrent() || !this.peerV2.enabledFor(conv.id)) return;
          bindPeerInputDelivery(this.opts.events, conv, sessionId, messageId, eventId, this.opts.botAppId!);
        },
      } : {}),
      conversationId: conv.id,
      ownerAadId: this.opts.ownerAadId,
      sandbox: resolvedSandbox,
      systemPrompt,
      getSystemPrompt,
      getHardSystemPrompt,
      prepareInput: () => this.getLocalHistoryEnabled()
        ? this.opts.localHistory?.files?.flush().then(() => undefined) : undefined,
      ...(this.opts.externalToolPolicy?.enabled() ? {
        saveToolCaller: (sessionId: string, messageId: string, meta: TurnMeta) => {
          if (!isCurrent() || !meta.originEventId) throw new Error('Tool origin belongs to an unavailable worker or event.');
          this.opts.events.bindSdkInput(conv.id, meta.originEventId, sessionId, messageId);
        },
        loadToolCaller: (sessionId: string, messageId: string): TurnMeta | undefined => {
          const row = this.opts.events.getBySdkInput(conv.id, sessionId, messageId);
          if (!row) return undefined;
          const event = z.object({ provenanceSource: z.string(), scenario: z.string().optional(), actorAadId: z.string().optional(),
            actorBotId: z.string().optional(), actorBotOwnerOid: z.string().optional(),
            actorRiskSource: z.enum(['teams', 'bot']).optional(), occurrenceId: z.string().optional(),
            personalHandoffId: z.string().optional(),
            executionSource: z.string().optional(),
            creditIdentityId: z.string().nullable().optional(),
            actorName: z.string().optional(), actorMri: z.string().optional() }).parse(JSON.parse(row.rawJson).event);
          const { provenanceSource, ...meta } = event;
          return { ...meta, source: provenanceSource, originEventId: row.id };
        },
      } : {}),
      ...(this.opts.externalToolPolicy?.enabled() ? {
        canExecuteTools: (caller: TurnMeta, tool?: string) => this.canExecuteTools(caller, tool),
        allCallersUnrestricted: () => this.opts.externalToolPolicy?.allCallersUnrestricted() === true,
        sameToolPermissions: (original, incoming) =>
          this.opts.externalToolPolicy?.samePermissions(original, incoming, this.opts.ownerAadId) === true,
        delegatedToolCaller: conv.collaborationPeerId && conv.collaborationParentId
          && conv.collaborationParentId !== conv.id
          ? () => isCurrent() ? this.collaborationToolCaller(conv) : undefined
          : undefined,
        saveNativeScheduleOrigin: (sessionId, origin) => {
          if (!isCurrent() || worker?.currentSessionId() !== sessionId)
            throw new Error('Native timer origin belongs to an unavailable session.');
          const id = `native-schedule-origin:${sessionId}:${origin.creationEventId}`;
          const previous = this.opts.events.get(id);
          if (previous) {
            if (previous.conversationId !== conv.id || previous.kind !== 'nativeScheduleOrigin')
              throw new Error('Native timer origin does not belong to this conversation.');
            if (JSON.stringify(JSON.parse(previous.rawJson).nativeScheduleOrigin) !== JSON.stringify({ sessionId, ...origin }))
              throw new Error('Native timer creation was reused with a different caller.');
            return;
          }
          const row = this.opts.events.append({
            id, conversationId: conv.id, source: 'system', actorKind: 'system',
            actorId: origin.caller.actorBotId ?? origin.caller.actorAadId, kind: 'nativeScheduleOrigin',
            fedToModel: 0, raw: { nativeScheduleOrigin: { sessionId, ...origin } },
          });
          try { this.opts.onEventAppended?.(conv.id, row); }
          catch (error) { olog.warn('native timer origin observer failed', { conversationId: conv.id,
            eventId: row.id, error: error instanceof Error ? error.stack : String(error) }); }
        },
        loadNativeScheduleCaller: (sessionId, scheduleId, creationEventId) => {
          const row = this.opts.events.get(`native-schedule-origin:${sessionId}:${creationEventId}`);
          if (!row || row.conversationId !== conv.id || row.kind !== 'nativeScheduleOrigin') return;
          const record = z.object({
            sessionId: z.string(), scheduleId: z.number().int().positive(), creationEventId: z.string(),
            caller: ToolCallerSchema.extend({ actorName: z.string().optional(), actorBotOwnerOid: z.string().optional() }),
          }).parse(JSON.parse(row.rawJson).nativeScheduleOrigin);
          return record.sessionId === sessionId && record.scheduleId === scheduleId && record.creationEventId === creationEventId
            ? record.caller : undefined;
        },
        recordNativeScheduleInput: (sessionId, event, origin) => {
          if (!isCurrent() || worker?.currentSessionId() !== sessionId || !event.data.messageId)
            throw new Error('Native timer input belongs to an unavailable session.');
          const executionSource = toolExecutionSource(origin.caller);
          if (!executionSource) throw new Error('Native timer has no canonical original source.');
          const meta: TurnMeta = {
            source: 'system', executionSource, scenario: NATIVE_SCHEDULE_SCENARIO, actorAadId: origin.caller.actorAadId,
            actorBotId: origin.caller.actorBotId, actorBotOwnerOid: origin.caller.actorBotOwnerOid,
            actorName: origin.caller.actorName,
            creditIdentityId: origin.caller.actorBotId ? botUserId(origin.caller.actorBotId) : origin.caller.actorAadId ?? null,
          };
          const id = `native-schedule-input:${sessionId}:${event.data.messageId}`;
          const signature = createHash('sha256').update(JSON.stringify([
            sessionId, event.id, event.data.messageId, event.data.content, origin.scheduleId, origin.creationEventId,
            meta.executionSource, meta.actorAadId, meta.actorBotId, meta.actorName, meta.actorBotOwnerOid,
          ])).digest('hex');
          const row = this.opts.events.get(id);
          if (row && (row.conversationId !== conv.id || row.kind !== 'message'
            || JSON.parse(row.rawJson).nativeScheduleInput?.signature !== signature))
            throw new Error('Native timer input was reused for another origin.');
          if (!row) {
            const { source: provenanceSource, ...metadata } = meta;
            const recorded = this.opts.events.append({
              id, conversationId: conv.id, source: 'system', actorKind: 'system', kind: 'message',
              actorId: meta.actorBotId ?? meta.actorAadId, actorName: meta.actorName, text: event.data.content,
              raw: { event: { ...metadata, provenanceSource }, nativeScheduleInput: {
                signature, scheduleId: origin.scheduleId, creationEventId: origin.creationEventId, sdkEventId: event.id,
              }, sdkInputs: [{ sessionId, messageId: event.data.messageId }] },
            });
            try { this.opts.onEventAppended?.(conv.id, recorded); }
            catch (error) { olog.warn('native timer input observer failed', { conversationId: conv.id,
              eventId: recorded.id, error: error instanceof Error ? error.stack : String(error) }); }
          }
          return { ...meta, originEventId: id };
        },
      } : {}),
      model: modelConfig.model,
      workspaceDir,
      agentName: this.opts.conversations.effectiveAgentName(conv) ?? undefined,
      sessionAgentName: conv.chatParentId || conv.kind === 'channel' && isChannelThread(conv.id) ? conv.sessionAgentName : undefined,
      tools: [...tools, ...getChatThreadTools(), ...sessionMessageTools],
      getTools: () => {
        const authorizationTools = authorizationRecordingEnabled() ? buildAuthorizationRecordTool({
          events: this.opts.events, conversationId: conv.id, ownerAadId: this.opts.ownerAadId,
          enabled: authorizationRecordingEnabled, getCurrentActor: () => worker?.currentActor(),
          getOwnerConfiguration: () => ownerAuthorizationConfiguration,
          getScheduleOrigin,
          isCurrentConversationSchedule: (scheduleId) => isCurrentConversationUnboundSchedule(
            this.scheduleAuthorizationStores(), conv.id, scheduleId),
        }) : [];
        const botTools = [...getChatThreadTools(), ...authorizationTools, ...sessionMessageTools];
        if (providerTools.length === 0) return [...tools, ...botTools];
        const botNames = new Set(botTools.map((t) => t.name));
        return [...tools, ...providerTools.filter((t) => !botNames.has(t.name)), ...botTools];
      },
      ...(providerToolsReady ? {
        prepareTools: () => providerToolsReady,
        dropProviderTools: () => {
          if (providerTools.length === 0) return false;
          olog.warn('toolProvider.tools dropped for session', {
            conversationId: conv.id, tools: providerTools.map((t) => t.name),
          });
          providerTools.length = 0;
          return true;
        },
      } : {}),
      availableTools: fm.availableTools,
      excludedTools: fm.excludedTools,
      blockedSessionTools,
      migrateLegacyConfigDir: () => this.migrateConversationStoreOnDemand(conv.id, fm.configDir),
      enableConfigDiscovery: effectiveConfigDiscovery,
      mcpServers,
      builtinMcpIds: mcp.ids,
      prepareWorkiq: mcp.prepareWorkiq,
      onBuiltinMcpFallback: (info) => {
        if (!isCurrent()) return;
        this.handleBuiltinMcpFallback(conv, info);
      },
      onBuiltinMcpConnected: (serverId) => {
        if (!isCurrent()) return;
        this.lastBuiltinMcpFallbackNotice?.delete(`${conv.id}\0${serverId}`);
      },
      disabledMcpServers: effectiveMcp.disabledMcpServers,
      isOwnerPersonal: this.isOwnerPersonalChat(conv.id),
      isOwnerOnlyAudience: this.isOwnerPersonalChat(conv.id) || isTestChatConversationId(conv.id),
      onCopilotAuthFailure: (info) => this.opts.onCopilotAuthFailure?.(info),
      copilotConnectorsEnabled: sandboxLocked ? false : conv.copilotConnectorsEnabled,
      skillDirectories: mergeSkillDirectories(BUILTIN_SKILLS_DIR, fm.skillDirectories),
      skillProvider: peerInput && this.opts.botAppId
        ? createPeerSkillProvider({ ...peerInput, selfBotId: this.opts.botAppId })
        : undefined,
      instructionDirectories: fm.instructionDirectories,
      disabledSkills: fm.disabledSkills,
      reasoningEffort: modelConfig.reasoningEffort,
      contextTier: modelConfig.contextTier,
      ...(this.opts.listCopilotModels ? { listCopilotModels: this.opts.listCopilotModels } : {}),
      infiniteSessions: fm.infiniteSessions,
      includeSubAgentStreamingEvents: fm.includeSubAgentStreamingEvents,
      enableSessionTelemetry: fm.enableSessionTelemetry,
      configDir,
      manageScheduleEnabled: fm.manageScheduleEnabled,
      agentMode: conv.agentMode ?? fm.agentMode,
      ...(preservedAgentModeOverride ? { preservedAgentModeOverride } : {}),
      getMessageEditingEnabled: () => this.getMessageEditingEnabled(),
      resumeSessionId: prior?.mainSessionId,
      preserveSdkModel: this.opts.sessions.hasConfiguredModelChange(conv.id)
        ? false : options?.preserveSdkModel ?? this.opts.sessions.usesNativeModel(conv.id),
      onNativeModelSelected: () => {
        if (isCurrent()) this.opts.sessions.selectNativeModel(conv.id);
      },
      onSessionId: (sid) => {
        if (!isCurrent()) {
          olog.warn('ignored stale worker session id', {
            conversationId: conv.id,
            generation,
            sessionId: sid,
          });
          return;
        }
        if (authorizationSessionEligible && this.usesAuthorizationRecordReview(conv.id)) {
          this.opts.events.markAuthorizationSession(conv.id, sid);
        }
        const directory = typeof worker?.currentConfigDirectory === 'function'
          ? worker.currentConfigDirectory()
          : configDir;
        if (directory && !isSameConfigDirectory(directory, fm.configDir)) {
          this.opts.conversations.setSessionConfigDirectory(conv.id, directory);
        }
        this.opts.sessions.upsert(conv.id, sid, applyingPendingModel);
        applyingPendingModel = false;
        if (this.opts.sessions.hasConfiguredModelChange(conv.id)) this.opts.sessions.selectConfiguredModel(conv.id);
        if (workerRoute.state !== 'direct') {
          olog.info('channel_thread.session_bound', {
            conversationId: conv.id,
            occurrenceId: workerRoute.occurrenceId,
            threadId: workerRoute.teamsThreadId,
            state: workerRoute.state,
            sessionId: sid,
            resumed: prior?.mainSessionId === sid,
          });
        }
      },
      onTurnUsage: (delta) => {
        if (!isCurrent()) return;
        this.opts.sessions.recordTurn(conv.id, delta.messages, delta.input, delta.output);
      },
      onTurnCredits: usage => {
        if (!isCurrent() || !this.opts.users) return;
        this.recordTurnCredits(usage);
      },
      checkCreditAdmission: identityId => this.opts.users?.creditLimits.assertAvailable(identityId, this.opts.ownerAadId),
      onReply: (text, meta, delivery) => this.replyResultScope.run({
        worker,
        // Excluded output still goes through review/delivery, but cannot veto
        // the complete reply it never contributed to (including held prose).
        capture: delivery?.provisional || delivery?.captureResult === false
          || !meta?.originEventId || meta.originEventId !== resultCapture?.origin ? undefined : resultCapture,
      }, async () => {
        if (!isCurrent()) {
          olog.warn('ignored stale worker reply', {
            conversationId: conv.id,
            generation,
            textLen: text.length,
          });
          return;
        }
        const peerTask = meta?.originEventId
          ? this.peerTaskTurns.get(meta.originEventId)
          : undefined;
        if (peerTask) {
          if (delivery?.provisional) return;
          const replies = this.parseReplies(text)
            .flatMap(({ envelope }) =>
              envelope.type === 'send' ? [contentToText(envelope.content).trim()] : [])
            .filter(Boolean);
          if (replies.length) {
            peerTaskResultTexts.set(peerTask.taskId, replies.at(-1)!);
          }
          return;
        }
        if (delivery?.provisional) return this.postFusionReply(conv, text, meta);
        if (
          delivery?.captureResult !== false
          && meta?.originEventId
          && resultCapture?.origin
          && meta.originEventId === resultCapture.origin
          && this.opts.replyResults
        ) {
          const blocks = this.parseReplies(text).flatMap(({ envelope }) => envelope.type === 'send' ? [envelope.content] : []);
          resultCapture.blocks.push(...blocks);
        }
        if (delivery?.hostPreSessionFailure && !worker?.hasLiveSession() && !worker?.currentSessionId()) {
          if (await this.deliverPreSessionHostFailure(conv, text, meta)) return;
        }
        if (delivery?.alreadyPosted) {
          for (const { envelope } of this.parseReplies(text)) {
            if (envelope.type === 'edit') await this.deliverEnvelope(conv, envelope, meta);
          }
        } else {
          await this.handleAssistantMessage(conv, text, meta);
        }
      }),
      onTurnStart: (meta) => {
        if (!isCurrent()) return;
        mentionDeliveryFailed = false;
        this.lastUpdateActivityAt = Date.now();
        resultCapture = {
          origin: meta?.originEventId,
          blocks: [], withheld: new Set(), pendingReviews: new Set(),
        };
        if (worker) this.replyResultCaptures.set(worker, resultCapture);
        // Latch the monologue mode for the whole turn so a mid-turn live flip
        // can't split a block's post-mode from its turn-end resolve-mode.
        this.turnMonologueMode.set(conv.id, this.getMonologueFilterMode());
        // auto-delete: new turn → clear the per-turn "posted a visible reply"
        // gate (the interim sweep only fires when this flips true again).
        this.autoDeleteVisibleReply.delete(conv.id);
        this.startTypingPulse(conv, meta);
        if (mainCard) {
          this._nativeCardTracker?.finishMainTurn(conv.id, mainCard.id, 'aborted');
          mainCard = undefined;
        }
        const isPeerTaskTurn = this.peerTaskTurns.has(meta?.originEventId ?? '');
        if (!isPeerTaskTurn) {
          this.turnStallNotices?.startTurn(conv.id, meta);
        } else {
          this.turnStallNotices?.endTurn(conv.id);
        }
        const cardId = !isPeerTaskTurn
          ? this.nativeCardTracker().startMainTurn(
              conv.id, this.opts.mentionCompose?.displayName ?? 'Twin', worker?.activeModelId?.() ?? modelConfig.model ?? '—',
              this.mainTurnTitle(conv.id, meta),
              { armed: this.getMainAgentTrackerEnabled(conv.id) },
            )
          : undefined;
        mainCard = cardId ? { id: cardId, origin: meta?.originEventId } : undefined;
        this.publishRelayActivity();
      },
      onTurnEnd: async (_meta, aborted) => {
        if (!isCurrent()) return;
        this.turnStallNotices?.endTurn(conv.id);
        try {
        this.stopTypingPulse(conv.id);
        // A held final prose block is part of the turn's delivery boundary.
        // Keep the worker busy and the pending row queued until it and any
        // auto-delete sweep have fully settled.
        const peerTurn = _meta?.originEventId ? this.peerTurns.get(_meta.originEventId) : undefined;
        const peerTask = _meta?.originEventId
          ? this.peerTaskTurns.get(_meta.originEventId)
          : undefined;
        if (peerTask) {
          const peerTaskTurnKey = _meta?.originEventId ?? this.peerTaskTurnKeyByTaskId.get(peerTask.taskId) ?? peerTask.taskId;
          if (this.cancelingPeerTaskIds.delete(peerTask.taskId)) {
            const stopped = !!aborted;
            if (stopped) {
              this.peerTaskTurns.delete(peerTaskTurnKey);
              this.peerTaskTurnKeyByTaskId.delete(peerTask.taskId);
              this.activePeerTaskIds.delete(peerTask.taskId);
              peerTaskResultTexts.delete(peerTask.taskId);
            }
            this.peerTaskCancelWaiters.get(peerTask.taskId)?.({
              stopped,
              reason: stopped
                ? 'model runtime confirmed the matching task turn aborted'
                : 'task turn ended without an abort confirmation',
            });
            this.peerTaskCancelWaiters.delete(peerTask.taskId);
            olog.info('peer task cancellation turn boundary observed', {
              event: stopped
                ? 'peer.task.cancel.runtime-confirmed'
                : 'peer.task.cancel.runtime-not-confirmed',
              taskId: peerTask.taskId,
              centralTaskId: peerTask.centralTaskId,
              requestId: peerTask.requestId,
              correlationId: peerTask.contextId,
              conversationId: peerTask.conversationId,
              stopped,
            });
            if (stopped) return;
          }
          const rawResultText = peerTaskResultTexts.get(peerTask.taskId);
          const taskNotice = this.peerTaskArrivalNotices.get(peerTask.taskId);
          this.peerTaskArrivalNotices.delete(peerTask.taskId);
          const resultText = rawResultText && taskNotice && !rawResultText.trimStart().startsWith(taskNotice)
            ? `${taskNotice}\n\n${rawResultText}`
            : rawResultText;
          const state = !aborted && resultText ? 'completed' : 'failed';
          if (this.shouldHoldOutboundForWorkingHours(conv, conv, {
            source: 'bot',
            actorBotId: peerTask.senderBotId,
            actorBotOwnerOid: peerTask.senderOwnerOid,
          }) && this.opts.workingHoursQueue) {
            const senderKey = workingHoursSenderKey({
              source: 'bot',
              actorBotId: peerTask.senderBotId,
              conversationId: peerTask.conversationId,
            });
            this.opts.workingHoursQueue.enqueue({
              idempotencyKey: buildWorkingHoursIdempotencyKey({
                targetBotId: peerTask.targetBotId || this.opts.botAppId || 'local',
                sourceType: 'peer_task_result',
                conversationId: peerTask.conversationId,
                senderKey,
                messageId: peerTask.taskId,
              }),
              direction: 'outbound',
              sourceType: 'peer_task_result',
              conversationId: peerTask.conversationId,
              senderKey,
              actorName: _meta?.actorName ?? null,
              payload: {
                taskId: peerTask.taskId,
                state,
                ...(resultText ? { text: resultText } : {}),
              },
              nowMs: this.nowWorkingHoursMs(),
            });
            this.pendingPeerTaskUpdates.delete(peerTask.taskId);
            this.peerTaskTurns.delete(peerTaskTurnKey);
            this.peerTaskTurnKeyByTaskId.delete(peerTask.taskId);
            this.activePeerTaskIds.delete(peerTask.taskId);
            peerTaskResultTexts.delete(peerTask.taskId);
            olog.info('working_hours.outbound_peer_task_result_held', {
              taskId: peerTask.taskId,
              conversationId: peerTask.conversationId,
              state,
            });
            return;
          }
          this.pendingPeerTaskUpdates.set(peerTask.taskId, {
            state,
            ...(resultText ? { text: resultText } : {}),
          });
          const accepted = await this.flushPeerTaskTerminalUpdate(peerTask.taskId);
          peerTaskResultTexts.delete(peerTask.taskId);
          olog.info('peer task terminal update finished', {
            event: accepted
              ? 'peer.task.terminal-update.accepted'
              : 'peer.task.terminal-update.deferred',
            taskId: peerTask.taskId,
            centralTaskId: peerTask.centralTaskId,
            requestId: peerTask.requestId,
            correlationId: peerTask.contextId,
            taskState: state,
          });
        } else {
          await this.finishMonologueTurn(conv, !!aborted);
          if (peerTurn) this.peerTurns.delete(peerTurn.messageId);
        }
        if (!isCurrent()) return;
        const result = resultCapture;
        if (!aborted) {
          while (result?.pendingReviews.size) await Promise.all(result.pendingReviews);
        }
        if (!isCurrent() || result !== resultCapture) return;
        if (!aborted && result?.mentionFailure) {
          await this.deliverMentionFailureNotice(conv, result.mentionFailure, _meta);
          if (!isCurrent() || result !== resultCapture) return;
        }
        const status = result?.origin && this.opts.events.get(result.origin)?.deliveryStatus;
        const completed = status === 'received' || status === 'delivered' || status === 'answered';
        if (!aborted && completed && result?.origin && result.blocks.length && !result.withheld.size
          && result.origin === _meta?.originEventId && this.opts.replyResults) {
          try { this.opts.replyResults.recordResult(conv.id, result.origin, result.blocks); }
          catch (error) { olog.error('complete reply persistence failed', {
            conversationId: conv.id, code: error instanceof ReplyResultError ? error.code : 'RESULT_WRITE_FAILED',
            errorClass: error instanceof Error ? error.name : 'UnknownError',
          }); }
        }
        } finally {
          mentionDeliveryFailed = !aborted && !!resultCapture?.mentionFailure;
          this.turnStallNotices?.endTurn(conv.id);
          if (mainCard) {
            this._nativeCardTracker?.finishMainTurn(conv.id, mainCard.id,
              aborted ? 'aborted' : mentionDeliveryFailed ? 'failed' : 'completed');
            mainCard = undefined;
          }
          resultCapture = undefined;
          if (worker) this.replyResultCaptures.delete(worker);
          this.lastUpdateActivityAt = Date.now();
          this.publishRelayActivity();
        }
      },
      ...messageStatus,
      onDelivered: (eventId) => {
        messageStatus.onDelivered(eventId);
        if (isCurrent()) void this.queuedReactions?.onAdmitted(eventId);
      },
      onMessageFailed: (eventId, error) => {
        messageStatus.onMessageFailed(eventId, error);
        if (isCurrent()) this.queuedReactions?.cancel([eventId]);
        if (isCurrent()) this.turnStallNotices?.endTurn(conv.id);
        if (isCurrent() && mainCard?.origin === eventId) {
          this._nativeCardTracker?.finishMainTurn(conv.id, mainCard.id, 'failed');
          mainCard = undefined;
        }
      },
      onTurnComplete: (consumedEventIds) => {
        if (!isCurrent()) return;
        this.publishRelayActivity();
        const mentionFailed = mentionDeliveryFailed;
        mentionDeliveryFailed = false;
        this.lastUpdateActivityAt = Date.now();
        let resolvedEventIds = consumedEventIds;
        if (Array.isArray(resolvedEventIds)) {
          this.opts.pendingEvents.deleteByIds(resolvedEventIds);
        } else {
          olog.warn('turn completed without exact consumed ids; using legacy FIFO fallback', {
            conversationId: conv.id, generation,
          });
          const fallback = this.opts.pendingEvents.dequeueOldest(conv.id);
          resolvedEventIds = fallback ? [fallback.eventId] : [];
        }
        const answered = mentionFailed
          ? this.opts.events.markFailed(resolvedEventIds ?? [])
          : this.opts.events.markAnswered(resolvedEventIds ?? []);
        olog.info('[msg-flow] status transition', {
          conversationId: conv.id,
          generation,
          eventIds: resolvedEventIds ?? [],
          from: 'received|delivered',
          to: mentionFailed ? 'failed' : 'answered',
          changed: answered,
        });
        for (const eventId of resolvedEventIds ?? []) {
          const updated = this.opts.events.get(eventId);
          if (updated) {
            try { this.opts.onEventAppended?.(updated.conversationId, updated); } catch { /* ignore */ }
          }
        }
        this.finalizePendingThread(conv.id);
      },
      onTurnEvent: event => {
        if (!isCurrent()) return;
        this.turnStallNotices?.onEvent(conv.id, event);
        if (mainCard) this._nativeCardTracker?.onMainEvent(conv.id, mainCard.id, event);
      },
      shouldTrackNativeAgentTasks: () => this.getCopilotSubagentTrackerMode() === 'on'
        && this.opts.conversations.getEffective(conv.id)?.enabled === 1,
      onNativeAgentTasks: (tasks) => {
        if (isCurrent()) this.nativeCardTracker().onTasks(conv.id, tasks);
      },
      onSdkMessage: (event, sessionId) => {
        if (!isCurrent()) return;
        try { this.opts.onSdkMessage?.(conv.id, event); } catch { /* ignore */ }
        if (event.type === 'subagent.started'
          || (event.type === 'tool.execution_start' && event.data.toolName === 'task')
          || (this._nativeCardTracker && (event.agentId
            || event.type === 'tool.execution_complete'))) {
          this.nativeCardTracker().onEvent(conv.id, event);
        }
      },
      onSessionNotification: async (event) => {
        if (!isCurrent()) return;
        try {
          await this.displaySessionMessage(conv, event);
        } catch (error) {
          olog.error('collaboration.display_failed', { conversationId: conv.id, sdkEventId: event.id,
            error: error instanceof Error ? error.stack : String(error) });
          this.failEnvelopeOp(conv, 'COLLABORATION_DISPLAY_FAILED',
            error instanceof Error ? error.message : String(error), { sdkEventId: event.id });
        }
      },
      onDiagnosticTask: callId => this.nativeCardTracker().trackDiagnosis(conv.id, callId),
      onDiagnosticAccepted: (callId, sessionId) => {
        if (sessionId && isCurrent() && this.opts.sessions.get(conv.id)?.mainSessionId === sessionId) {
          this.opts.sessions.recordActiveDiagnosticTask?.(conv.id, sessionId, callId);
        }
      },
      onDiagnosticCompleted: callId => {
        if (isCurrent()) this.opts.sessions.deleteActiveDiagnosticTask?.(callId);
      },
      onDiagnosticResult: result => this.deliverDiagnosticResult(conv, result, isCurrent),
      onSdkBackfill: (events) => {
        if (!isCurrent()) return;
        try { this.opts.onSdkBackfill?.(conv.id, events); } catch { /* ignore */ }
      },
      onTurnStallWarning: (snapshot) => {
        if (!isCurrent()) return;
        this.handleWorkerStallWarning(snapshot);
      },
      beforeSessionInit: async () => {
        if (!isCurrent()) return;
        await this.evictIdleWorkersBeforeSessionInit(conv.id);
      },
      onSessionInitTimeout: (info) => {
        if (!isCurrent()) return;
        this.handleWorkerSessionInitTimeout(info);
      },
      onSessionInitSuccess: () => {
        if (!isCurrent()) return;
        this.handleWorkerSessionInitSuccess();
      },
      log: this.log,
      nativePermissions: this.nativePermissions,
      nativeElicitations: this.nativeElicitations,
      isTestChat: false,
    };
    worker = this.opts.createWorker?.(workerOptions)
      ?? new ConversationWorker(workerOptions);

    this.workers.set(conv.id, { worker, lastTurnAt: Date.now(), configuredModel: baseModelConfig.model, isPeerV2Managed });
    if (workerRoute.state !== 'direct') {
      olog.info('channel_thread.worker_created', {
        conversationId: conv.id,
        occurrenceId: workerRoute.occurrenceId,
        threadId: workerRoute.teamsThreadId,
        state: workerRoute.state,
        resumeSessionId: prior?.mainSessionId ?? null,
      });
    }
    return worker;
  }

  // After queued turns drain, atomically move ownership and detach the old worker.
  // The next worker resumes the same SDK session under the real thread ID.
  private finalizePendingThread(pendingId: string): void {
    const pendingDepth = this.opts.pendingEvents.depth(pendingId);
    if (pendingDepth > 0) {
      olog.info('channel_thread.adoption_deferred', {
        pendingConversationId: pendingId,
        pendingDepth,
        reason: 'queued_turns',
        workerBusy: this.workers.get(pendingId)?.worker.isBusy() ?? false,
      });
      return;
    }
    const route = resolveThreadRoute(
      { conversationId: pendingId },
      this.threadRouteStores,
    );
    if (route.state !== 'bound' || !route.occurrenceId || !route.teamsThreadId) return;
    const occurrenceId = route.occurrenceId;
    const threadId = route.teamsThreadId;
    const entry = this.workers.get(pendingId);
    try {
      olog.info('channel_thread.adoption_requested', {
        pendingConversationId: pendingId,
        threadId,
        occurrenceId,
        pendingDepth,
        workerBusy: entry?.worker.isBusy() ?? false,
      });
      olog.info('channel_thread.drain_completed', {
        pendingConversationId: pendingId,
        threadId,
        occurrenceId,
      });
      if (!adoptThreadRoute(route, this.threadRouteStores)) {
        olog.warn('channel_thread.adoption_skipped', {
          pendingConversationId: pendingId,
          threadId,
          occurrenceId,
          reason: 'state_not_moved',
        });
        return;
      }
      const pendingSuggestions = this.latestSourceSuggestions.get(pendingId);
      if (pendingSuggestions) {
        this.latestSourceSuggestions.set(threadId, pendingSuggestions);
        this.latestSourceSuggestions.delete(pendingId);
      }
      this.consoleSettingsCommands?.adoptConversation(pendingId, threadId);
      if (entry) {
        this.detachWorker(pendingId, entry);
        queueMicrotask(() => entry.worker.shutdown());
      }
      olog.info('channel_thread.adoption_completed', {
        pendingConversationId: pendingId,
        threadId,
        occurrenceId,
        workerDetached: !!entry,
      });
    } catch (err) {
      olog.error('channel_thread.adoption_failed', {
        pendingConversationId: pendingId,
        threadId,
        occurrenceId,
        err: (err as Error).stack ?? (err as Error).message,
      });
    }
  }

  /**
   * Handle one assistant.message from the worker. Parses the text as one or
   * more response-format envelopes (v8) and dispatches each operation, in
   * order. A single assistant.message normally carries one XML/JSON envelope,
   * but the model isn't always well-behaved — it sometimes emits
   * several in one text block: back-to-back (e.g. text + image) or
   * separated by a block of monologue / process prose. Every valid
   * envelope found is dispatched; none are silently dropped just because
   * more than one is present.
   *
   * Falls back to treating the text as plain prose `send` if no envelope can
   * be parsed at all — preserves backward compat with prompts that haven't
   * migrated. When the global monologue filter is enabled (the
   * default), that prose fallback is filtered out (not delivered) instead —
   * see opFiltered.
   */
  private async handleAssistantMessage(conv: ConversationRow, rawText: string, meta?: TurnMeta): Promise<void> {
    const messages = this.parseReplies(rawText);
    const mode = this.turnMode(conv.id);
    // `on` and `auto-delete` both HOLD bare-prose for last-block resolution
    // (filterActive); `off` never holds. Identical to the pre-tri-state boolean
    // (`getMonologueFilterEnabled()` === filterActive), so on/off are unchanged.
    const filterActive = mode !== 'off';

    // Last-block rule: a pure bare-prose block (no JSON envelope anywhere) can't
    // be classified until we know whether another block follows. Feed it to the
    // buffer, which flushes any PRIOR held prose (interstitial — a later block
    // proved it wasn't final) and, when this block is a prose candidate + the
    // filter is active, holds it for turn-end resolution. `deliverNow` is false
    // only in that hold case. `on` and `auto-delete` HOLD identically and use
    // the SAME last-block rule — they differ ONLY in the VISIBILITY side-effect
    // of an interstitial flush (and, since P2, a SUBSTANTIAL interstitial block
    // survives in BOTH: neither discards a real answer, per isSubstantialInterim):
    //   - `on`: flush routes through filterOrDeliverInterstitial — a substantial
    //     block is DELIVERED (normal reply path), a short one is HIDDEN
    //     (opFiltered). Nothing was posted on hold.
    //   - `off`: never holds, so neither sink is called.
    //   - `auto-delete`: onHold POSTS the block to Teams IMMEDIATELY on arrival
    //     (first progress line no longer waits for a successor) + tracks it as
    //     the promotion candidate; flush just REVOKES candidacy → at turn end a
    //     short block is SWEPT (deleted) while a substantial one is KEPT.
    const isProseCandidate =
      messages.length === 1 &&
      isFilteredByMonologueFilter(messages[0]!.parseMode, filterActive);
    let flushedDelivery: Promise<void> | undefined;
    const deliverNow = this.mono.ingest(
      conv.id,
      isProseCandidate,
      rawText,
      { meta, resultScope: this.replyResultScope.getStore() },
      mode === 'auto-delete'
        ? () => { this.autoDeleteReplyCandidate.delete(conv.id); }
        : (heldRaw, held) => {
            flushedDelivery = this.replyResultScope.run(held.resultScope,
              () => this.filterOrDeliverInterstitial(conv, heldRaw, held.meta));
          },
      mode === 'auto-delete'
        ? (heldRaw, held) => this.postAutoDeleteInterim(conv, heldRaw, held.meta)
        : undefined,
    );
    // Current-main's worker tracks this whole callback as reply delivery work.
    // Await substantial on-mode sends so session.idle/lifecycle teardown cannot
    // cross a still-posting interstitial answer.
    if (flushedDelivery) await flushedDelivery;
    if (!deliverNow) return;

    // Envelope block(s), or prose with the filter disabled: deliver now.
    // Envelopes always stream immediately (no buffering) so progress-update
    // sends keep their zero added latency.
    for (const { envelope, parseMode } of messages) {
      if (parseMode === 'prose-fallback') {
        this.log(`[orchestrator] envelope: parse fell back to prose (filter off); rawLen=${rawText.length}`);
      }
      await this.deliverEnvelope(conv, envelope, meta);
    }

    // auto-delete: the interim trail is swept at TURN END only (see
    // finishMonologueTurn → sweepIfVisibleReply), never mid-turn. A mid-turn
    // sweep raced the concurrent hold of a later prose block (SDK events
    // dispatch un-awaited, so consecutive block handlers can interleave at
    // awaits): an envelope send's sweep could claim + delete a prose interim
    // that a concurrently-running handler was still holding as the promotion
    // candidate → a transient delete+repost flicker of the final reply.
    // Deferring the ENTIRE sweep to the race-free turn-end path keeps the
    // "reply first, then sweep" ordering with zero flicker; the reply itself is
    // never touched by the sweep either way.
  }

  private parseReplies(text: string) {
    return parseAssistantMessages(text, this.getMessageEditingEnabled());
  }

  /** Deliver a single parsed envelope through the matching op path. Shared by
   *  the immediate-delivery loop and the held-prose flush. */
  private async deliverEnvelope(conv: ConversationRow, envelope: Envelope, meta?: TurnMeta): Promise<void> {
    if (!this.canExecuteTools(meta)) {
      if (envelope.type === 'send') {
        await this.sendRestrictedReply(conv, envelope.content, meta, envelope.suggestions);
        return;
      }
      if (envelope.type === 'edit') {
        await this.sendRestrictedReply(conv, 'This reply action is disabled by the current tool policy.', meta);
        return;
      }
    }
    switch (envelope.type) {
      case 'send':
        await this.opSend(conv, envelope.content, envelope.ref, meta, envelope.suggestions);
        break;
      case 'edit':
        // meta rides along: an occurrence's bot messages live under its post,
        // not the bare root, and a fallback send must stay in that post.
        if (envelope.mode === 'full') {
          await this.opEditFull(conv, envelope.ref, envelope.content, meta);
        } else {
          await this.opEditPatch(conv, envelope.ref, envelope.find, envelope.replace, meta);
        }
        break;
      case 'silent':
        this.opSilent(conv, meta);
        break;
    }
  }

  /**
   * Turn-end resolution of the monologue buffer's held bare-prose block, plus
   * the `auto-delete` interim sweep. Extracted from the SDK `onTurnEnd` callback
   * so it's directly drivable by tests.
   *
   * `on`/`off` behavior is BYTE-IDENTICAL to the pre-tri-state onTurnEnd: on a
   * normal end the held final block is delivered ({@link deliverHeldProse}); on
   * an abort it's discarded. Neither ever touches the auto-delete maps.
   *
   * `auto-delete` resolves its immediate-post trail under the VISIBILITY
   * principle: the trail is DELETED from Teams only when a real, user-visible
   * reply actually posted this turn to replace it. On a normal end the turn's
   * FINAL prose block was already posted to Teams on arrival, so it is PROMOTED
   * in place to the real reply (no re-send → no flicker/double-post) and the
   * EARLIER interims are swept — see {@link promoteAndSweep}. On abort / an
   * envelope-only / silent turn (nothing held), the trail is swept ONLY if a
   * visible reply posted this turn (`send` with a messageId); a silent/edit-only
   * turn posts nothing visible → the interims PERSIST as the record and only the
   * in-memory tracking is cleared (see {@link sweepIfVisibleReply}). The
   * returned promise settles once the promotion/delivery AND any sweep have
   * completed; the worker awaits it before dequeueing or becoming idle.
   */
  private async finishMonologueTurn(conv: ConversationRow, aborted: boolean): Promise<void> {
    const autoDelete = this.turnMode(conv.id) === 'auto-delete';
    let tail: Promise<void> = Promise.resolve();
    let handled = false;
    this.mono.finish(
      conv.id,
      aborted,
      (rawText, held) => {
        handled = true;
        // auto-delete: the final prose block was already posted immediately on
        // arrival → promote that message to the permanent reply, then sweep the
        // earlier interims (reply is already on Teams, so never a gap). on/off:
        // deliver the held block via the UNCHANGED normal reply path.
        tail = this.replyResultScope.run(held.resultScope, () => autoDelete
          ? this.promoteAndSweep(conv, rawText, held.meta)
          : this.deliverHeldProse(conv, rawText, held.meta));
      },
      () => {
        handled = true;
        olog.info('held prose discarded (turn aborted)', { conversationId: conv.id });
        // auto-delete: aborted / no held reply → sweep ONLY if a visible reply
        // was posted earlier this turn; otherwise the interims are the record →
        // persist them, just clear tracking.
        if (autoDelete) tail = this.sweepIfVisibleReply(conv);
      },
    );
    // auto-delete: an envelope-only or silent turn held nothing above. Sweep the
    // trail ONLY if a visible reply posted this turn; a silent/edit-only turn
    // posts nothing visible → persist the interims (clear tracking only).
    // Guarded by !handled so it never runs before a held reply resolves.
    if (autoDelete && !handled) tail = this.sweepIfVisibleReply(conv);
    await tail;
    // Per-turn gate is resolved — clear it so it can't leak into the next turn.
    if (autoDelete) this.autoDeleteVisibleReply.delete(conv.id);
  }

  /** Deliver a held bare-prose block as the turn's final answer. Re-parsing it
   *  yields a single `send` envelope carrying the trimmed text. Called
   *  fire-and-forget from the (sync) turn-end hook. */
  private async deliverHeldProse(conv: ConversationRow, rawText: string, meta?: TurnMeta): Promise<void> {
    try {
      for (const { envelope } of this.parseReplies(rawText)) {
        await this.deliverEnvelope(conv, envelope, meta);
      }
    } catch (err) {
      olog.error('held prose delivery failed', { conversationId: conv.id, err: (err as Error).message });
    }
  }

  // ---- monologue mode: auto-delete interim post / promote / sweep ----------

  /**
   * `auto-delete` mode — post a bare-prose monologue block to Teams the MOMENT
   * it is held (on arrival), so the first progress line no longer waits for a
   * successor block. Unlike `on` (which HIDES interstitial prose via
   * {@link opFiltered}), auto-delete shows the live progress trail and TRACKS
   * each post so it can be swept once the turn's real reply lands.
   *
   * Two best-effort records per interim. Failures never throw into the reply
   * loop; memory-enabled turns await the owned post at the learning boundary:
   *   1. a LOCAL `botPosted` event (marker `raw.op:'auto-delete-interim'`) so
   *      the Web UI keeps the progress narration permanently — even after the
   *      Teams message is swept (the event is re-tagged, never deleted); and
   *   2. the Teams post itself (`buildActivity` — monologue is always plain
   *      prose), on its own promise.
   *
   * The block is also recorded as the current promotion candidate: if it turns
   * out to be the turn's FINAL block it is promoted in place to the real reply
   * ({@link promoteInterimToReply}); if a later block arrives it is revoked
   * (handleAssistantMessage's flush sink) and swept.
   */
  private postAutoDeleteInterim(conv: ConversationRow, rawText: string, _meta?: TurnMeta): void {
    // Channel-ROOT sends spawn a BRAND-NEW thread (sendOneActivity's root→thread
    // promotion), so a bare-prose block can't be promoted in place there — the
    // real reply must go through the normal path to land in a thread. Skip the
    // immediate interim entirely for channel roots (no post, no tracking): the
    // held final block is then delivered via the UNCHANGED path (promoteAndSweep
    // → deliverHeldProse fallback), with ZERO risk of a double-post/flicker.
    // 1:1 / group / channel-THREAD (the common case) get the immediate post +
    // in-place promotion. `off`/`on` never reach here.
    if (conv.kind === 'channel' && !isChannelThread(conv.id)) {
      this.log(`[orchestrator] auto-delete: skip immediate interim for channel-root conv=${conv.id} (delivered via normal path)`);
      return;
    }
    const content = rawText.trim();
    // Image-bearing prose must go through the normal delivery planner
    // (planMarkdownDelivery splits inline images into image attachments / a
    // mixed Adaptive Card). The immediate-post + promote-in-place path posts via
    // a plain buildActivity, which would render a raw `![](…)` marker as broken
    // text. So skip the immediate interim for ANY block carrying an image (no
    // post, no tracking, no candidate): the held final block is then delivered
    // via the UNCHANGED normal path (promoteAndSweep → deliverHeldProse
    // fallback), which renders images correctly — and an interstitial image
    // block simply isn't posted (revoked on flush). Text-only prose (the common
    // monologue case → plan mode `parts` with no image part) still gets the fast
    // immediate post + in-place promotion.
    if (content && planMarkdownDelivery(content).parts.some((p) => p.kind === 'image')) {
      this.log(`[orchestrator] auto-delete: skip immediate interim for image-bearing block conv=${conv.id} (delivered via normal path)`);
      return;
    }
    const entry: AutoDeleteInterim = { post: Promise.resolve(), messageId: null, eventId: null, text: content };
    const list = this.autoDeleteInterims.get(conv.id) ?? [];
    list.push(entry);
    this.autoDeleteInterims.set(conv.id, list);
    // This block is (for now) the turn's last prose → the promotion candidate.
    this.autoDeleteReplyCandidate.set(conv.id, entry);

    // (1) Record the interim LOCALLY so the console shows the live progress
    //     trail immediately (SSE-driven). Best-effort/isolated: swallow any
    //     failure — it must NEVER affect the Teams post or the turn.
    if (content) {
      try {
        const row = this.opts.events.append({
          conversationId: conv.id,
          source: 'bot',
          actorKind: 'bot',
          actorName: 'Twin',
          kind: 'botPosted',
          text: content,
          raw: { op: 'auto-delete-interim', postedToTeams: true, swept: false, teamsMessageId: null, rawTextLen: content.length },
        });
        entry.eventId = row.id;
        try { this.opts.onEventAppended?.(conv.id, row); } catch { /* swallow */ }
      } catch (err) {
        this.log(`[orchestrator] auto-delete interim event append failed conv=${conv.id} msg=${(err as Error).message}`);
      }
    }

    // (2) POST to Teams immediately. Own promise, wrapped so it can never throw
    //     into the delivery loop.
    entry.post = (async () => {
      try {
        if (!content) return;
        const delivery = this.deliveryConversation(conv);
        if (this.shouldHoldOutboundForWorkingHours(conv, delivery, _meta)) {
          olog.info('working_hours.interim_suppressed', { conversationId: conv.id });
          return;
        }
        const destinationId = delivery.id;
        const activity = this.canExecuteTools(_meta) ? this.buildActivity(delivery.id, content)
          : this.buildRestrictedActivity(delivery.id, content, undefined, _meta);
        const candidateId = this.nativeTextCheckEnabled(activity, conv.id) ? entry.eventId ?? undefined : undefined;
        const res = await this.sendViaRelay(delivery, activity, candidateId, conv.id, _meta?.outputModelId, _meta?.creditIdentityId);
        if (res.error || !res.messageId) {
          if (res.error?.code === 'MESSAGE_CHECK_REJECTED') entry.raiRejected = true;
          this.log(`[orchestrator] auto-delete interim post failed conv=${conv.id} ${res.error?.code ?? 'no-messageId'}`);
          return;
        }
        entry.messageId = res.messageId;
        entry.publication = { messageId: res.messageId, conversationId: destinationId, sentAt: Date.now() };
        if (entry.eventId) {
          try {
            const updated = this.opts.events.updateRaw(entry.eventId, this.preserveRaiMetadata(entry.eventId, {
              op: 'auto-delete-interim', postedToTeams: true, swept: false,
              teamsMessageId: entry.messageId, publication: entry.publication, rawTextLen: content.length,
            }));
            if (updated) {
              try { this.opts.onEventAppended?.(conv.id, updated); }
              catch (error) { olog.warn('interim publication notice failed', { conversationId: conv.id, eventId: entry.eventId, error: String(error) }); }
            }
          } catch (error) { olog.warn('interim publication receipt failed', { conversationId: conv.id, eventId: entry.eventId, error: String(error) }); }
        }
        this.log(`[orchestrator] auto-delete interim posted conv=${conv.id} teamsMsg=${res.messageId}`);
      } catch (err) {
        this.log(`[orchestrator] auto-delete interim post threw conv=${conv.id} msg=${(err as Error).message}`);
      }
    })();
  }

  /**
   * `auto-delete` mode, normal turn end — the turn's FINAL prose block (already
   * posted to Teams on arrival) becomes the permanent real reply, and the
   * EARLIER interims are swept.
   *
   * The reply is NEVER re-sent / edited / held (owner's #1 constraint): its
   * Teams message is the one already posted, so it just needs its local event
   * reconciled + a `bot_messages` row (promote in place → no flicker/
   * double-post). Only then are the earlier interims swept (the reply is already
   * on Teams, so there is never a gap). Falls back to the UNCHANGED normal reply
   * path ({@link deliverHeldProse}) — guaranteeing the reply still lands — when
   * promoting in place isn't safe: the immediate post failed (no messageId), a
   * channel-ROOT send needs sendOneActivity's thread promotion, or the candidate
   * bookkeeping was lost. Fully isolated + best-effort throughout.
   */
  private async promoteAndSweep(conv: ConversationRow, rawText: string, meta?: TurnMeta): Promise<void> {
    const candidate = this.autoDeleteReplyCandidate.get(conv.id) ?? null;
    this.autoDeleteReplyCandidate.delete(conv.id);
    const isChannelRootSend = conv.kind === 'channel' && !isChannelThread(conv.id);
    if (candidate) {
      try { await candidate.post; } catch { /* isolated */ }
    }
    if (candidate?.raiRejected) {
      // This last block is a terminal rejection, not superseded progress, even
      // when a different visible reply earlier in the turn armed the sweep.
      await this.sweepIfVisibleReply(conv, candidate);
      return;
    }
    if (candidate && candidate.messageId && !isChannelRootSend) {
      // COMMON path: promote the already-posted final block in place. No
      // re-send → the final content appears exactly once.
      this.promoteInterimToReply(conv, candidate);
      await this.sweepAutoDeleteInterims(conv, candidate);   // sweep the rest, KEEP the reply
      return;
    }
    // Fallback: deliver the reply via the UNCHANGED normal path FIRST (so it can
    // never be dropped — guards the "…" bug), THEN sweep — but ONLY if that
    // reply actually posted a visible Teams message (sweepIfVisibleReply). If the
    // send failed (relay down), the interims stay as the visible record.
    await this.deliverHeldProse(conv, rawText, meta);
    await this.sweepIfVisibleReply(conv);
  }

  /** Turn-end resolution of the interim trail under the VISIBILITY principle:
   *  the trail is DELETED from Teams only when a real, user-visible reply was
   *  actually posted this turn to replace it. Otherwise (silent op, suppressed
   *  synthetic silent, edit-only, failed send, or any no-visible-reply turn) the
   *  interims ARE the visible record → they PERSIST in Teams (and their Web-UI
   *  events stay un-swept); we only clear the in-memory tracking so a LATER
   *  turn's sweep can't retroactively delete them. `exclude` (a promoted final
   *  block) is kept + skipped by the sweep. Best-effort/isolated throughout. */
  private async sweepIfVisibleReply(conv: ConversationRow, exclude?: AutoDeleteInterim | null): Promise<void> {
    if (this.autoDeleteVisibleReply.has(conv.id)) {
      await this.sweepAutoDeleteInterims(conv, exclude);
    } else {
      this.clearAutoDeleteTracking(conv);
    }
  }

  /** Drop the in-memory auto-delete tracking for a conv WITHOUT touching Teams
   *  or the local events — the interims posted this turn remain visible in Teams
   *  as the record. Used when a turn ends with no visible reply (the trail must
   *  persist), so a subsequent turn's sweep can't retroactively delete it. */
  private clearAutoDeleteTracking(conv: ConversationRow): void {
    this.autoDeleteInterims.delete(conv.id);
    this.autoDeleteReplyCandidate.delete(conv.id);
  }

  /**
   * Promote a still-posted interim into the turn's real reply, in place. The
   * Teams message is KEPT (never swept). Reconciles the interim's LOCAL event
   * into a normal `botPosted` reply (drops the `auto-delete-interim` marker so
   * the Web UI shows it as the real reply) and records a `bot_messages` row so
   * `revise_last_reply` / ref lookups see it — exactly like a normal bare-prose
   * send (ref = null). Fully isolated: the reply is already on Teams, so a
   * failure here is logged and swallowed, never thrown into the turn.
   */
  private promoteInterimToReply(conv: ConversationRow, entry: AutoDeleteInterim): void {
    // The promoted block IS the turn's real, user-visible Teams reply (its
    // message is already posted) → arm the sweep gate.
    this.autoDeleteVisibleReply.add(conv.id);
    // (1) Reconcile the interim's LOCAL event → a normal reply (drop the
    //     auto-delete-interim marker). Isolated: a failure here must not skip
    //     the bot_messages record below or affect the (already-posted) reply.
    if (entry.eventId) {
      try {
        const updated = this.opts.events.updateRaw(entry.eventId, this.preserveRaiMetadata(entry.eventId,
          { op: 'send', ref: null, promotedFromAutoDeleteInterim: true }));
        if (updated) { try { this.opts.onEventAppended?.(conv.id, updated); } catch { /* swallow */ } }
      } catch (err) {
        this.log(`[orchestrator] auto-delete promote event-reconcile failed conv=${conv.id} event=${entry.eventId} msg=${(err as Error).message}`);
      }
    }
    // (2) Record a bot_messages row so revise_last_reply / ref lookups see the
    //     promoted reply — exactly like a normal bare-prose send (ref = null).
    //     Independently isolated from (1).
    if (entry.messageId && entry.eventId) {
      try {
        this.opts.botMessages.record({
          messageId: entry.messageId,
          conversationId: conv.id,
          replyEventId: entry.eventId,
          text: entry.text,
          ref: null,
        });
      } catch (err) {
        this.log(`[orchestrator] auto-delete promote bot_messages record failed conv=${conv.id} msg=${(err as Error).message}`);
      }
    }
    this.log(`[orchestrator] auto-delete final block promoted to reply conv=${conv.id} teamsMsg=${entry.messageId ?? '?'}`);
  }

  /**
   * Best-effort mark an interim's LOCAL event as swept-from-Teams (retention):
   * the transcript keeps the progress narration, re-tagged "posted to Teams,
   * then auto-removed". Never deletes the local row. Fully isolated: an update
   * failure is logged and swallowed. Re-publishes the fresh row over SSE (the
   * client upserts by id) so the Web UI flips the tag immediately.
   */
  private markInterimSwept(conv: ConversationRow, entry: AutoDeleteInterim): void {
    if (!entry.eventId) return;
    try {
      const updated = this.opts.events.updateRaw(entry.eventId, this.preserveRaiMetadata(entry.eventId, {
        op: 'auto-delete-interim',
        postedToTeams: true,
        swept: true,
        teamsMessageId: entry.messageId,
        publication: entry.publication,
        autoRemovedAt: Date.now(),
        rawTextLen: entry.text.length,
      }));
      if (updated) { try { this.opts.onEventAppended?.(conv.id, updated); } catch { /* swallow */ } }
    } catch (err) {
      this.log(`[orchestrator] auto-delete interim mark-swept failed conv=${conv.id} event=${entry.eventId} msg=${(err as Error).message}`);
    }
  }

  /**
   * P2: reconcile a KEPT substantial interim's LOCAL event → a normal reply
   * (drop the `auto-delete-interim` marker) so the Web UI shows it as a real,
   * permanent message rather than a swept one. The Teams post is left in place
   * (NOT deleted). Unlike {@link promoteInterimToReply} this does NOT arm the
   * visible-reply gate or record a bot_messages row: a kept substantial block is
   * a stand-alone message, not the turn's canonical reply / revise target.
   * Fully isolated — a failure is logged and swallowed.
   */
  private markInterimKept(conv: ConversationRow, entry: AutoDeleteInterim): void {
    if (!entry.eventId) return;
    try {
      const updated = this.opts.events.updateRaw(entry.eventId, this.preserveRaiMetadata(entry.eventId, {
        op: 'send',
        ref: null,
        keptFromAutoDeleteInterim: true,
        publication: entry.publication,
        rawTextLen: entry.text.length,
      }));
      if (updated) { try { this.opts.onEventAppended?.(conv.id, updated); } catch { /* swallow */ } }
    } catch (err) {
      this.log(`[orchestrator] auto-delete interim mark-kept failed conv=${conv.id} event=${entry.eventId} msg=${(err as Error).message}`);
    }
  }

  /**
   * `auto-delete` mode — best-effort DELETE the tracked interim monologue
   * messages from Teams (then mark their surviving local events swept), and
   * clear the tracker. `exclude` (the promoted final block) is KEPT on Teams and
   * skipped.
   *
   * FULLY ISOLATED (owner's #1 constraint): this runs strictly AFTER the reply
   * is already on Teams; it never edits/holds/consumes the reply. It awaits each
   * interim's post to learn its messageId, wraps EVERY delete + event update in
   * try/catch, and can never throw. A delete failure just leaves a stale interim
   * (logged) — delivery is unaffected. Idempotent: it claims the tracked list
   * synchronously (before its first await), so a concurrent sweep / a fresh
   * interim post can't double-delete, and a later call finds an empty tracker
   * and no-ops.
   */
  private async sweepAutoDeleteInterims(conv: ConversationRow, exclude?: AutoDeleteInterim | null): Promise<void> {
    const list = this.autoDeleteInterims.get(conv.id);
    this.autoDeleteInterims.delete(conv.id);        // claim synchronously (single sweep)
    this.autoDeleteReplyCandidate.delete(conv.id);  // candidacy is resolved for this turn
    if (!list || list.length === 0) return;
    for (const entry of list) {
      if (exclude && entry === exclude) continue;   // promoted to the real reply → keep it
      // P2 harm-reduction: NEVER post-then-DELETE a SUBSTANTIAL block. A large
      // bare-prose interim was very likely a real answer (e.g. a mid-turn
      // steered answer that wasn't the turn's last block), not throwaway
      // progress narration — deleting it is the 2026-07 "long answer wiped"
      // harm. Keep it posted (reconcile its event so the UI shows a normal
      // message); worst case one extra message stays, never a deleted answer.
      if (isSubstantialInterim(entry.text)) {
        try { await entry.post; } catch { /* isolated — settle for messageId */ }
        if (entry.messageId) {
          this.log(`[orchestrator] auto-delete interim KEPT (substantial, ${entry.text.trim().length} chars) conv=${conv.id} teamsMsg=${entry.messageId}`);
          this.markInterimKept(conv, entry);
        }
        continue;
      }
      try {
        await entry.post;                            // ensure the post settled → messageId known
        if (entry.raiRejected && entry.eventId) {
          await this.reconcileMessageCheckNotice(entry.eventId, 'superseded');
          continue;
        }
        if (!entry.messageId) continue;              // never posted → nothing to delete
        const delivery = this.deliveryConversation(conv);
        const res = await this.output.deleteActivity({
          conversationId: delivery.id,
          messageId: entry.messageId,
          serviceUrl: delivery.serviceUrl,
          tenantId: delivery.tenantId ?? undefined,
          conversationName: delivery.displayName?.trim() || undefined,
        });
        if (res?.error) {
          this.log(`[orchestrator] auto-delete interim delete failed conv=${conv.id} msg=${entry.messageId} code=${res.error.code}`);
        } else {
          this.log(`[orchestrator] auto-delete interim swept conv=${conv.id} teamsMsg=${entry.messageId}`);
          // Teams message gone → mark the SURVIVING local event swept (retention).
          this.markInterimSwept(conv, entry);
        }
      } catch (err) {
        if (entry.raiRejected && entry.eventId) {
          let noticeId: unknown, messageId: unknown;
          try {
            const candidate = this.opts.events.get(entry.eventId);
            noticeId = candidate ? JSON.parse(candidate.rawJson).rai?.noticeId : undefined;
            const notice = typeof noticeId === 'string' ? this.opts.events.get(noticeId) : undefined;
            messageId = notice ? JSON.parse(notice.rawJson).messageId : undefined;
          } catch { /* Optional receipt IDs must not suppress the candidate diagnostic. */ }
          olog.warn('auto-delete notice reconciliation failed', {
            conversationId: conv.id, candidateEventId: entry.eventId,
            noticeId: typeof noticeId === 'string' ? noticeId : undefined,
            messageId: typeof messageId === 'string' ? messageId : undefined,
            error: (err instanceof Error ? err.stack ?? String(err) : String(err)).slice(0, 4096),
          });
        }
        this.log(`[orchestrator] auto-delete interim sweep threw conv=${conv.id} msg=${entry.messageId ?? '-'} err=${(err as Error).message}`);
      }
    }
  }

  /**
   * `on`/`off`-mode flush sink for an INTERSTITIAL held bare-prose block (a
   * later block proved it wasn't the turn's final message). Symmetric with P2's
   * auto-delete sweep guard (see {@link SUBSTANTIAL_INTERIM_CHARS}): a
   * SUBSTANTIAL block (> the threshold) is a real answer and is DELIVERED via
   * the normal reply path ({@link deliverHeldProse} — the SAME route the final
   * held block uses at turn end), rather than hidden. This is what makes `on`
   * and `auto-delete` differ ONLY in visibility: in `auto-delete` the block was
   * posted on hold and is KEPT; in `on` it was held (unposted) and is now sent.
   * Below the threshold → {@link opFiltered} (hidden as monologue), unchanged.
   *
   * The caller awaits this promise as part of the worker's reply-delivery
   * barrier. The turn's FINAL block is resolved by finishMonologueTurn, not
   * here — this sink only ever sees interstitial flushes.
   */
  private async filterOrDeliverInterstitial(conv: ConversationRow, heldRaw: string, heldMeta?: TurnMeta): Promise<void> {
    if (isSubstantialInterim(heldRaw)) {
      this.log(`[orchestrator] on-mode: DELIVER substantial interstitial block (${heldRaw.trim().length} chars) instead of hiding conv=${conv.id}`);
      await this.deliverHeldProse(conv, heldRaw, heldMeta);
      return;
    }
    this.opFiltered(conv, heldRaw, heldMeta);
  }

  /**
   * Global monologue-filter hit: an INTERSTITIAL assistant block had NO valid
   * JSON envelope anywhere in it (pure monologue / process prose) and was NOT
   * the turn's final message (a later block followed), while the filter is
   * enabled (the default). Rather than dropping the message with no trace
   * (which would look like a bug), record the ACTUAL text as a distinct
   * `botFiltered` event — the transcript UI renders it dimmed with a "not sent
   * to Teams" tag so the owner can see exactly what was withheld and why.
   * Nothing is posted to Teams / the test chat. `fed_to_model` stays at its
   * default (1): this is the model's OWN output, already in its live SDK
   * session, so it is NOT part of the observed/un-delivered backlog and never
   * gets re-injected as context (listUndelivered only pulls fed_to_model=0).
   */
  private opFiltered(conv: ConversationRow, rawText: string, meta?: TurnMeta): void {
    const row = this.opts.events.append({
      conversationId: conv.id,
      source: 'bot',
      actorKind: 'bot',
      actorName: 'Twin',
      kind: 'botFiltered',
      text: rawText,
      raw: {
        op: 'filtered',
        reason: 'monologue-filter',
        postedToTeams: false,
        rawTextLen: rawText.length,
        occurrenceId: meta?.occurrenceId ?? null,
      },
    });
    try { this.opts.onEventAppended?.(conv.id, row); } catch { /* swallow */ }
    olog.info('assistant message filtered (monologue filter)', {
      conversationId: conv.id,
      rawTextLen: rawText.length,
      source: meta?.source ?? null,
    });
    this.log(`[orchestrator] monologue filter: filtered process-text message conv=${conv.id} len=${rawText.length}`);
  }

  // ---- op: send -----------------------------------------------------------

  private async postFusionReply(conv: ConversationRow, text: string, meta?: TurnMeta): Promise<ReplyReceipt> {
    if (this.shouldHoldOutboundForWorkingHours(conv, this.deliveryConversation(conv), meta)) {
      return { posted: false, retract: async () => {} };
    }
    const messages = this.parseReplies(text);
    const unrestricted = this.canExecuteTools(meta);
    if (messages.some(({ envelope }) => (
      envelope.type === 'send' && this.hasPotentialPeerMention(conv, envelope.content)
    ))) {
      // Deleting a Teams message cannot recall work already started by a peer.
      return { posted: false, retract: async () => {} };
    }
    const posted: Array<{ target: ConversationRow; messageId: string; eventId: string }> = [];
    const withheld = new Set<string>();
    let failed = false;
    const onPosted: ReplyPosted = (target, messageId, eventId, error) => {
      if (messageId) posted.push({ target, messageId, eventId });
      else {
        failed = true;
        if (error?.code === 'MESSAGE_CHECK_REJECTED') withheld.add(eventId);
      }
    };
    const receipt: ReplyReceipt = {
      posted: false,
      retract: async () => {
        for (const message of [...posted]) {
          const delivery = this.deliveryConversation(message.target);
          const result = await this.output.deleteActivity({
            conversationId: delivery.id, messageId: message.messageId,
            serviceUrl: delivery.serviceUrl, tenantId: delivery.tenantId ?? undefined,
            conversationName: delivery.displayName?.trim() || undefined,
          });
          if (result.error) throw new Error(`Fusion message deletion failed: ${result.error.code}: ${result.error.message}`);
          this.opts.botMessages.remove(message.messageId);
          const event = this.opts.events.get(message.eventId);
          if (event) {
            const updated = this.opts.events.updateRaw(event.id, {
              ...JSON.parse(event.rawJson), fusionRetracted: true, postedToTeams: false,
            });
            if (updated) this.opts.onEventAppended?.(updated.conversationId, updated);
          }
          posted.splice(posted.indexOf(message), 1);
          olog.info('Fusion provisional reply retracted', {
            conversationId: delivery.id, messageId: message.messageId, eventId: message.eventId,
          });
        }
        for (const candidateId of withheld) {
          try {
            await this.reconcileMessageCheckNotice(candidateId, 'discarded');
            withheld.delete(candidateId);
          } catch (err) {
            // A commit awaits this receipt before sending its final reply.
            // A notice-only failure must stay explicit, not block that delivery.
            olog.warn('Fusion notice reconciliation failed', {
              conversationId: conv.id, candidateEventId: candidateId,
              error: err instanceof Error ? err.stack ?? String(err) : String(err),
            });
          }
        }
      },
    };
    try {
      for (const { envelope } of messages) {
        if (envelope.type !== 'send') continue;
        if (unrestricted) {
          await this.opSend(conv, envelope.content, envelope.ref, meta, envelope.suggestions, conv.id, onPosted);
        } else {
          await this.sendRestrictedReply(conv, envelope.content, meta, envelope.suggestions, onPosted);
        }
      }
    } catch (err) {
      try { await receipt.retract(); }
      catch (cleanupError) { throw new AggregateError([err, cleanupError], 'Fusion delivery and rollback failed'); }
      throw err;
    }
    receipt.posted = !failed && posted.length > 0;
    return receipt;
  }

  private async opSend(conv: ConversationRow, content: Content, ref?: string, meta?: TurnMeta, suggestions?: string[], sourceId = conv.id, onPosted?: ReplyPosted): Promise<void> {
    if (meta?.workingHoursArrivalNotice && typeof content === 'string') {
      const noticeKey = meta.originEventId ?? `${conv.id}:${meta.workingHoursArrivalNotice}`;
      if (!this.workingHoursNoticePrepended.has(noticeKey)) {
        this.workingHoursNoticePrepended.add(noticeKey);
        if (this.workingHoursNoticePrepended.size > 1000) {
          const oldest = this.workingHoursNoticePrepended.values().next().value;
          if (oldest) this.workingHoursNoticePrepended.delete(oldest);
        }
        if (!content.trimStart().startsWith(meta.workingHoursArrivalNotice)) {
          content = `${meta.workingHoursArrivalNotice}\n\n${content}`;
        }
      }
    }
    // Card: a single self-contained activity (never split). Must carry at least
    // one Action.Submit/Execute per the v7 rule "cards are only for moments
    // needing user input."
    if (isCardContent(content)) {
      if (!cardHasInteractiveAction(content)) {
        this.failEnvelopeOp(conv, 'CARD_NOT_INTERACTIVE',
          'card has no Action.Submit/Execute — convert to markdown or add an action', { ref });
        return;
      }
      const delivery = this.deliveryConversation(conv);
      if (!await this.preparePeerMentions(conv, delivery, [content.fallbackText], ref, this.cardPeerEntityIds(content.card))) return;
      await this.sendAttachmentReply(
        conv,
        this.buildActivity(delivery.id, content),
        contentToText(content),
        ref,
        meta,
        suggestions,
        onPosted,
      );
      return;
    }
    // String content. MIXED text+image → ONE message when safe. When every image is
    // a hosted http(s) URL, deliver as ONE plain markdown message (`inline`): a
    // markdown image is text, so Teams renders it inline in a text activity (and
    // this works as a channel-root/new-thread send). When any image is LOCAL/data-URI,
    // wrap into ONE Adaptive Card (`card`) when the serialized card fits within
    // `MAX_MIXED_CARD_BYTES`; oversized mixed cards fall back to `parts` (ordered
    // text + standalone `image/*` attachments, up to 1 MB each) so Teams does not
    // silently strip `Image.url` to `null`. Text-only or image-only content also
    // takes the per-part path — an image-free message is byte-for-byte the legacy
    // single send, a lone image stays a plain attachment.
    // The FIRST part inherits the caller's ref (one edit-ref binding per turn);
    // only the LAST part carries suggested actions; EVERY part carries meta, so a
    // failed part 1 can't strand part 2 outside the turn's occurrence post (the
    // origin reparent inside is idempotent). The card / inline cases are a single
    // send, so they promote once too.
    const plan = planMarkdownDelivery(content);
    const mentionTexts = plan.mode === 'inline'
      ? [prepareTeamsMarkdown(plan.md!).text]
      : plan.parts.flatMap((part) => (
          part.kind === 'text'
            ? [plan.mode === 'card' ? part.text : prepareTeamsMarkdown(part.text).text]
            : []
        ));
    if (!await this.preparePeerMentions(conv, this.deliveryConversation(conv), mentionTexts, ref)) return;
    if (plan.mode === 'card') {
      const activity = plan.activity!;
      const attachments = activity.attachments as
        | Array<{ content?: Record<string, unknown> }>
        | undefined;
      const card = attachments?.[0]?.content;
      const body = card?.body;
      if (!card || !Array.isArray(body)) {
        throw new Error('generated mixed card is missing its Adaptive Card body');
      }
      const entities: ReturnType<typeof renderMentions>['entities'] = [];
      let unresolvedCount = 0;
      for (let i = 0; i < plan.parts.length; i++) {
        const part = plan.parts[i]!;
        if (part.kind !== 'text') continue;
        const element = body[i];
        if (!element || typeof element !== 'object' || Array.isArray(element)) {
          throw new Error(`generated mixed card is missing body element ${i}`);
        }
        const rendered = renderMentions(part.text, this.deliveryConversation(conv).id, this.opts.members, { preferAadOid: true, globalUsers: this.opts.users });
        (element as Record<string, unknown>).text = rendered.text;
        entities.push(...rendered.entities);
        unresolvedCount += rendered.unresolved.length;
      }
      if (entities.length > 0) {
        const existing = card.msteams && typeof card.msteams === 'object'
          ? card.msteams as Record<string, unknown>
          : {};
        card.msteams = { ...existing, entities };
      }
      if (Buffer.byteLength(JSON.stringify(card), 'utf8') <= MAX_MIXED_CARD_BYTES) {
        if (unresolvedCount > 0) {
          this.log(`[orchestrator] unresolved Adaptive Card @ tokens conv=${conv.id.slice(0, 14)} count=${unresolvedCount}`);
        }
        await this.sendAttachmentReply(conv, activity, plan.auditText!, ref, meta, suggestions, onPosted);
        return;
      }
    }
    if (plan.mode === 'inline') {
      await this.sendOneActivity(
        conv,
        this.buildActivity(this.deliveryConversation(conv).id, plan.md!, suggestions),
        plan.auditText!,
        ref,
        meta,
        onPosted,
        false,
      );
      return;
    }
    let active = conv;
    let first = true;
    for (const [index, part] of plan.parts.entries()) {
      const isLast = index === plan.parts.length - 1;
      const deliveryId = this.deliveryConversation(active).id;
      const activity = part.kind === 'image'
        ? this.buildImageActivity(deliveryId, part.image)
        : this.buildActivity(deliveryId, part.text, isLast ? suggestions : false);
      const text = part.kind === 'image' ? imageMarkerText(part.image) : part.text;
      const promoted = part.kind === 'image' && isLast
        ? await this.sendAttachmentReply(active, activity, text, first ? ref : undefined, meta, suggestions, onPosted)
        : await this.sendOneActivity(active, activity, text, first ? ref : undefined, meta, onPosted, part.kind === 'text' ? sourceId : false);
      if (promoted) active = promoted;
      first = false;
    }
  }

  private async sendAttachmentReply(
    conv: ConversationRow,
    activity: Record<string, unknown>,
    text: string,
    ref?: string,
    meta?: TurnMeta,
    suggestions?: string[],
    onPosted?: ReplyPosted,
  ): Promise<ConversationRow | undefined> {
    let deliveredTo: ConversationRow | undefined;
    const promoted = await this.sendOneActivity(conv, activity, text, ref, meta, (target, messageId, eventId) => {
      if (messageId && (target.kind !== 'channel' || isChannelThread(target.id))) deliveredTo = target;
      onPosted?.(target, messageId, eventId);
    }, false);
    const actions = replySuggestedActions(conv.kind, this.getSuggestedActionsMode(), this.opts.mentionCompose, suggestions);
    if (!actions) return promoted;
    if (!deliveredTo) {
      olog.info('suggested actions companion skipped', { conversationId: conv.id, reason: 'attachment_not_delivered_or_thread_unresolved' });
      return promoted;
    }
    olog.info('suggested actions companion sending', {
      conversationId: deliveredTo.id, occurrenceId: meta?.occurrenceId, actionCount: actions.actions.length,
    });
    // The first send has finished binding a new post before this follow-up enters routing.
    await this.sendOneActivity(deliveredTo, {
      type: 'message', text: SUGGESTED_ACTIONS_FOLLOWUP_TEXT, suggestedActions: actions,
    }, SUGGESTED_ACTIONS_FOLLOWUP_TEXT, undefined, meta, onPosted, false);
    return promoted;
  }

  /**
   * Every real send goes through here. An occurrence's FIRST send posts at the
   * bare channel ROOT and binds its `schedule_occurrences` row to the thread
   * Teams returns; every later send of that occurrence — same turn, later turn,
   * or a push after a restart — resolves onto it from that row, and a send
   * racing the first awaits it instead of opening a second post.
   */
  private async deliverTurnStallNotice(notice: TurnStallNoticeEvent): Promise<void> {
    if (this.closed) return;
    const conv = this.opts.conversations.getEffective(notice.conversationId);
    if (!conv || conv.enabled !== 1) return;
    const raw = {
      op: 'turn-stall-notice',
      reason: notice.reason,
      ...(notice.trigger ? { trigger: notice.trigger } : {}),
      ...(notice.attempt !== undefined ? { attempt: notice.attempt } : {}),
      ...(notice.statusCode !== undefined ? { statusCode: notice.statusCode } : {}),
      originEventId: notice.meta?.originEventId ?? null,
      occurrenceId: notice.meta?.occurrenceId ?? null,
    };
    olog.info('turn.stall_notice', { conversationId: conv.id, ...raw });

    const delivery = this.deliveryConversation(conv);
    const hasTransport = Boolean(this.opts.relay || this.opts.output);
    let unboundChannelTarget = false;
    if (conv.kind === 'channel' && (!isChannelThread(conv.id) || isPendingChannelThread(conv.id))) {
      try {
        unboundChannelTarget = !resolveThreadRoute({
          conversationId: conv.id,
          occurrenceId: notice.meta?.occurrenceId,
        }, this.threadRouteStores).teamsThreadId;
      } catch {
        unboundChannelTarget = true;
      }
    }
    const heldForWorkingHours = this.shouldHoldOutboundForWorkingHours(conv, delivery, notice.meta);
    const canDeliverTeams = hasTransport
      && !conv.id.startsWith('test.')
      && !unboundChannelTarget
      && !heldForWorkingHours
      && !!delivery.serviceUrl?.trim();
    const noticeId = `evt_${randomUUID()}`;
    const publication: AppendEventInput & { id: string } = {
      id: noticeId,
      conversationId: conv.id,
      source: 'system',
      actorKind: 'system',
      actorName: 'Twin',
      kind: 'message',
      text: notice.text,
      fedToModel: 1,
      raw,
    };
    if (!canDeliverTeams) {
      const event = this.opts.events.append(publication);
      try { this.opts.onEventAppended?.(conv.id, event); } catch { /* swallow */ }
      return;
    }
    try {
      await this.sendOneActivity(
        conv,
        { type: 'message', textFormat: 'markdown', text: notice.text },
        notice.text,
        undefined,
        notice.meta,
        undefined,
        false,
        publication,
      );
      const appended = this.opts.events.get(noticeId);
      if (appended) {
        try { this.opts.onEventAppended?.(appended.conversationId, appended); } catch { /* swallow */ }
      }
    } catch (err) {
      olog.warn('turn.stall_notice delivery failed', {
        conversationId: conv.id,
        reason: notice.reason,
        err: err instanceof Error ? err.message : String(err),
      });
    }
  }

  private async sendOneActivity(
    conv: ConversationRow,
    activity: Record<string, unknown>,
    text: string,
    ref?: string,
    meta?: TurnMeta,
    onDelivered?: ReplyPosted,
    reviewSource: string | false = conv.id,
    notice?: AppendEventInput & { id: string },
    reviewContext?: { sessionMessageOperation?: SessionMessageHostOperation },
  ): Promise<ConversationRow | undefined> {
    const publication: AppendEventInput & { id: string } = notice ?? {
      id: `evt_${randomUUID()}`, conversationId: conv.id,
      source: 'bot', actorKind: 'bot', actorName: 'Twin', kind: 'botPosted', text,
      raw: { activity, ref: ref ?? null, op: 'send', occurrenceId: meta?.occurrenceId ?? null,
        ...(ref === COLLABORATION_CARD_REF ? { collaborationCaller: {
          source: meta?.source ?? 'system', actorAadId: meta?.actorAadId, actorBotId: meta?.actorBotId,
        } } : {}) },
    };
    const route = resolveThreadRoute({
      conversationId: conv.id,
      occurrenceId: meta?.occurrenceId,
    }, this.threadRouteStores);
    const occ = route.occurrenceId ?? undefined;
    const pendingThread = route.state === 'provisional' || route.state === 'bound'
      ? isPendingChannelThread(route.logicalThreadId)
      : false;
    if (!occ || route.state === 'direct' || route.state === 'adopted') {
      return this.sendToConversation(
        conv,
        activity,
        publication,
        ref,
        meta,
        this.deliveryConversation(conv),
        onDelivered,
        reviewSource,
        reviewContext,
      );
    }
    const entered = await this.enterOccurrence(route, publication.id, notice?.replyToEventId);
    if (entered.threadId) {
      const target = { ...conv, id: entered.threadId };
      if (!pendingThread) {
        // Legacy root worker: move its trigger immediately. Provisional workers
        // adopt all state atomically after their queued turns drain.
        this.reparentOriginToThread(conv.id, entered.threadId, meta);
      }
      await this.sendToConversation(
        pendingThread ? conv : target,
        activity,
        publication,
        ref,
        meta,
        target,
        onDelivered,
        reviewSource,
        reviewContext,
      );
      return target; // keep the rest of a multi-part turn in the same post
    }
    try {
      const rootTarget = { ...conv, id: route.deliveryTargetId };
      const promoted = await this.sendToConversation(conv, activity, publication, ref, meta, rootTarget, onDelivered, reviewSource, reviewContext);
      if (promoted) {
        bindThreadRoute(route, promoted.id, this.threadRouteStores);
        if (!pendingThread) {
          this.opts.events.reparentOccurrence(conv.id, promoted.id, occ);
        }
        olog.info('channel_thread.first_post_bound', {
          occurrenceId: occ,
          pendingConversationId: route.logicalThreadId,
          channelScopeId: route.channelScopeId,
          threadId: promoted.id,
        });
      }
      return promoted;
    } finally {
      entered.settle!();
    }
  }

  /** Resolve an occurrence to the post its durable row is bound to, or claim its
   *  FIRST send. A concurrent send waits on that claim; if the claimant posted
   *  nothing, the next one claims. */
  private async enterOccurrence(route: ThreadRoute, eventId: string, rejectedEventId?: string): Promise<{ threadId?: string; settle?: () => void }> {
    if (!route.occurrenceId) throw new Error('occurrence route is missing its id');
    const occ = route.occurrenceId;
    for (;;) {
      const current = resolveThreadRoute({
        conversationId: route.logicalThreadId,
        occurrenceId: occ,
      }, this.threadRouteStores);
      if (current.teamsThreadId) return { threadId: current.teamsThreadId };
      const inFlight = this.occurrenceFirstSends.get(occ);
      if (!inFlight) break;
      // Review runs inside the candidate's first-send claim. Its controlled
      // notice may publish there, but must not release that claim or await itself.
      if (inFlight.eventId === rejectedEventId) return { settle() {} };
      await inFlight.done;
    }
    let release!: () => void;
    this.occurrenceFirstSends.set(occ, { eventId, done: new Promise<void>((r) => { release = r; }) });
    return { settle: () => { this.occurrenceFirstSends.delete(occ); release(); } };
  }

  /** The conversation an occurrence's bot messages/edits live under: once bound,
   *  the post its first send opened. Everything else passes through unchanged. */
  private occurrenceConv(conv: ConversationRow, meta?: TurnMeta): ConversationRow {
    const route = resolveThreadRoute({
      conversationId: conv.id,
      occurrenceId: meta?.occurrenceId,
    }, this.threadRouteStores);
    const id = route.teamsThreadId ?? conv.id;
    return id === conv.id ? conv : { ...conv, id };
  }

  private deliveryConversation(conv: ConversationRow): ConversationRow {
    return conv;
  }

  cardTarget(input: { conversationId: string; callId: string | null }): string | 'drop' {
    const at = input.conversationId;
    const conv = this.opts.conversations.get(at);
    if (!conv || conv.kind !== 'channel') return at;
    const occ = this.workers.get(at)?.worker.currentOccurrence?.();
    const route = resolveThreadRoute({
      conversationId: at,
      occurrenceId: occ ?? undefined,
    }, this.threadRouteStores);
    return route.teamsThreadId ?? 'drop';
  }

  /** Move the message that TRIGGERED this turn (operator "Publish new post", a
   *  schedule fire, an @mention…) onto the post's thread, so the channel-ROOT
   *  settings page stays free of transcript. Only when it is still ON the root —
   *  which also makes a second call a no-op (no double reparent). */
  private reparentOriginToThread(rootId: string, threadId: string, meta?: TurnMeta, excludeEventId?: string): void {
    const originEventId = meta?.originEventId;
    if (!originEventId || originEventId === excludeEventId) return;
    try {
      const origin = this.opts.events.get(originEventId);
      if (!origin || origin.conversationId !== rootId) return;
      const moved = this.opts.events.reparent(originEventId, threadId) ?? origin;
      try { this.opts.onEventAppended?.(threadId, moved); } catch { /* swallow */ }
    } catch (err) {
      this.log(`[orchestrator] origin reparent failed event=${originEventId} msg=${(err as Error).message}`);
    }
  }

  // Send ONE fully-built activity: append its publication event, POST via the
  // relay, handle channel-ROOT → thread promotion, and record the bot message
  // for later ref lookups. Returns the promoted thread conversation when a
  // channel-root send created a new thread (so a multi-part turn targets that
  // thread for its remaining parts), otherwise undefined.
  private async sendToConversation(
    conv: ConversationRow,
    activity: Record<string, unknown>,
    publication: AppendEventInput,
    ref?: string,
    meta?: TurnMeta,
    deliveryConv: ConversationRow = conv,
    onDelivered?: ReplyPosted,
    reviewSource: string | false = conv.id,
    reviewContext?: { sessionMessageOperation?: SessionMessageHostOperation },
  ): Promise<ConversationRow | undefined> {
    const eventRow = this.opts.events.append({ ...publication, conversationId: conv.id });
    const text = publication.text ?? '';
    // Controlled host notices keep their own archive/status and never count as
    // business replies for memory learning or auto-delete cleanup.
    const businessMessage = eventRow.kind === 'botPosted';
    if (businessMessage) {
      try { this.opts.onEventAppended?.(conv.id, eventRow); } catch { /* swallow */ }
    }

    const isProvisionalFirstPost =
      isPendingChannelThread(conv.id) &&
      deliveryConv.kind === 'channel' &&
      !isChannelThread(deliveryConv.id);
    const isPersonalTaskDelivery = false;
    if (isProvisionalFirstPost) {
      olog.info('channel_thread.first_send_attempted', {
        occurrenceId: meta?.occurrenceId ?? pendingThreadOccurrenceId(conv.id),
        pendingConversationId: conv.id,
        channelScopeId: deliveryConv.id,
        eventId: eventRow.id,
      });
    }
    if (businessMessage) this.markCommittedMessage(activity, eventRow.id);
    if (this.shouldHoldOutboundForWorkingHours(conv, deliveryConv, meta) && this.opts.workingHoursQueue) {
      const senderKey = workingHoursSenderKey({
        source: meta?.source ?? 'teams',
        tenantId: conv.tenantId ?? this.opts.tenantId,
        actorAadId: meta?.actorAadId,
        actorBotId: meta?.actorBotId,
        conversationId: conv.id,
      });
      this.opts.workingHoursQueue.enqueue({
        idempotencyKey: buildWorkingHoursIdempotencyKey({
          targetBotId: this.opts.botAppId ?? 'local',
          sourceType: 'reply',
          conversationId: conv.id,
          senderKey,
          messageId: eventRow.id,
        }),
        direction: 'outbound',
        sourceType: 'reply',
        conversationId: conv.id,
        senderKey,
        actorName: meta?.actorName ?? null,
        payload: {
          deliveryConvId: deliveryConv.id,
          logicalConvId: conv.id,
          activity,
          text,
          ref: ref ?? null,
          eventId: eventRow.id,
          reviewSource: reviewSource || undefined,
          outputModelId: meta?.outputModelId,
          creditIdentityId: meta?.creditIdentityId,
          ...(reviewContext?.sessionMessageOperation ? { sessionMessageOperation: reviewContext.sessionMessageOperation } : {}),
        },
        nowMs: this.nowWorkingHoursMs(),
      });
      olog.info('working_hours.outbound_reply_held', {
        conversationId: conv.id,
        deliveryConvId: deliveryConv.id,
        eventId: eventRow.id,
      });
      onDelivered?.(deliveryConv, undefined, eventRow.id, {
        code: 'WORKING_HOURS_HELD',
        message: 'Held until the next working-hours window.',
      });
      return undefined;
    }
    const peerTargets = businessMessage && this.getTwinPeerNetworkEnabled()
      ? this.extractActivityPeerBotIds(activity)
      : [];
    let peerReplyTo: PeerReplyToTarget | undefined;
    if (peerTargets.length > 0 && meta?.source === 'bot' && meta.originEventId) {
      const incomingPeer = this.peerTurns.get(meta.originEventId) ?? this.readStoredPeerTurn(meta.originEventId);
      const replyTargetId = incomingPeer?.senderBotId?.toLowerCase();
      if (replyTargetId && incomingPeer?.messageId && peerTargets.includes(replyTargetId)) {
        peerReplyTo = { targetBotId: replyTargetId, messageId: incomingPeer.messageId };
      }
    }
    let registeredInvitationSend = false;
    if (peerTargets.length > 0 && this.isEligibleOwnerInvitationOrigin(meta)) {
      const hasReceiptCap = typeof this.opts.relay?.hasRelayCapability !== 'function'
        || this.opts.relay.hasRelayCapability(PEER_DELIVERY_RECEIPTS_RELAY_CAP);
      if (!hasReceiptCap) {
        olog.info('peer invitation attribution unconfirmed: relay does not advertise peer-delivery-receipts-v1', {
          event: 'peer.invitation.unconfirmed',
          reason: 'relay_capability_missing',
          conversationId: deliveryConv.id,
          originEventId: meta!.originEventId,
          clientMessageId: eventRow.id,
          targetBotIds: peerTargets,
        });
      } else {
        for (const targetBotId of peerTargets) {
          try {
            const created = this.opts.peerInvitations!.registerPending({
              originEventId: meta!.originEventId!,
              initiatingOwnerAadId: this.opts.ownerAadId,
              localBotId: this.opts.botAppId!,
              targetBotId,
              conversationId: deliveryConv.id,
              clientMessageId: eventRow.id,
            });
            if (created) registeredInvitationSend = true;
          } catch (error) {
            olog.error('peer invitation registration failed', {
              event: 'peer.invitation.register_failed',
              conversationId: deliveryConv.id,
              originEventId: meta!.originEventId,
              clientMessageId: eventRow.id,
              targetBotId,
              error: error instanceof Error ? error.stack : String(error),
            });
          }
        }
      }
    }
    const res = await this.sendViaRelay(deliveryConv, activity, eventRow.id, reviewSource || undefined,
      meta?.outputModelId, meta?.creditIdentityId, undefined, reviewContext, peerReplyTo);
    if (registeredInvitationSend && (res.error || !res.messageId)) {
      try {
        this.opts.peerInvitations!.markFailed({ clientMessageId: eventRow.id });
      } catch (error) {
        olog.error('peer invitation cleanup after send failure threw', {
          clientMessageId: eventRow.id,
          error: error instanceof Error ? error.stack : String(error),
        });
      }
    }
    if (businessMessage) this.recordMemoryDelivery(conv.id, meta, res, eventRow.id);
    if (res.error) {
      if (isProvisionalFirstPost) {
        olog.warn('channel_thread.first_send_failed', {
          occurrenceId: meta?.occurrenceId ?? pendingThreadOccurrenceId(conv.id),
          pendingConversationId: conv.id,
          channelScopeId: deliveryConv.id,
          eventId: eventRow.id,
          errorCode: res.error.code,
        });
      }
      if (businessMessage) this.recordSendFailure(conv, eventRow.id, res.error);
      onDelivered?.(deliveryConv, undefined, eventRow.id, res.error);
      return undefined;
    }
    if (!res.messageId) onDelivered?.(deliveryConv, undefined, eventRow.id);
    let promoted: ConversationRow | undefined;
    if (res.messageId) {
      // auto-delete: a real, user-VISIBLE Teams reply just posted → arm the
      // interim sweep for this conv/turn (keyed by the original conv.id, which
      // is how the interim trail is tracked). Uses the per-turn latch so a
      // mid-turn live flip can't disarm it. No-op / not read in on/off.
      if (businessMessage) this._nativeCardTracker?.onMainVisibleReply(conv.id);
      if (businessMessage && this.turnMode(conv.id) === 'auto-delete') this.autoDeleteVisibleReply.add(conv.id);
      // A send into a channel ROOT (bare `…@thread.tacv2`) creates a BRAND-NEW
      // Teams post rooted at res.messageId — i.e. a new thread. Promote it to a
      // first-class thread so it shows in the channel's thread list like any
      // user-started thread, instead of only living in the config-only root's
      // transcript. The new thread id is the root id + the returned messageId;
      // we move the botPosted event onto it and target future edits there.
      const isChannelRootSend =
        deliveryConv.kind === 'channel' && !isChannelThread(deliveryConv.id);
      const recordConvId = isChannelRootSend
        ? `${deliveryConv.id};messageid=${res.messageId}`
        : isPersonalTaskDelivery
          ? conv.id
          : deliveryConv.id;
      if (isChannelRootSend) {
        try {
          this.opts.conversations.upsertOnActivity({
            id: recordConvId,
            kind: 'channel',
            serviceUrl: deliveryConv.serviceUrl,
            tenantId: deliveryConv.tenantId ?? undefined,
            displayNameHint: threadTopicSnippet(text) ?? 'New post',
          });
          if (!isPendingChannelThread(conv.id)) {
            const movedEvent = this.opts.events.reparent(eventRow.id, recordConvId) ?? eventRow;
            if (businessMessage) {
              try { this.opts.onEventAppended?.(recordConvId, movedEvent); } catch { /* swallow */ }
            }
            // Move this turn's triggering message onto the new thread too.
            this.reparentOriginToThread(conv.id, recordConvId, meta, eventRow.id);
          }
          this.log(`[orchestrator] new channel post → thread=${recordConvId} teamsMsg=${res.messageId}`);
          promoted = { ...deliveryConv, id: recordConvId };
          if (isProvisionalFirstPost) {
            olog.info('channel_thread.first_send_succeeded', {
              occurrenceId: meta?.occurrenceId ?? pendingThreadOccurrenceId(conv.id),
              pendingConversationId: conv.id,
              channelScopeId: deliveryConv.id,
              threadId: recordConvId,
              messageId: res.messageId,
              eventId: eventRow.id,
            });
          }
        } catch (err) {
          if (isProvisionalFirstPost) {
            olog.error('channel_thread.first_send_promotion_failed', {
              occurrenceId: meta?.occurrenceId ?? pendingThreadOccurrenceId(conv.id),
              pendingConversationId: conv.id,
              channelScopeId: deliveryConv.id,
              messageId: res.messageId,
              eventId: eventRow.id,
              err: (err as Error).stack ?? String(err),
            });
          }
          this.log(`[orchestrator] channel-post promotion failed event=${eventRow.id} msg=${(err as Error).message}`);
        }
      }
      try {
        this.opts.botMessages.record({
          messageId: res.messageId,
          conversationId: recordConvId,
          replyEventId: eventRow.id,
          text,
          ref: ref ?? null,
        });
      } catch (err) {
        this.log(`[orchestrator] botMessages.record failed event=${eventRow.id} msg=${(err as Error).message}`);
      }
      onDelivered?.(isPersonalTaskDelivery ? conv : promoted ?? deliveryConv, res.messageId, eventRow.id);
    }
    this.log(`[orchestrator] send ok event=${eventRow.id} teamsMsg=${res.messageId ?? '?'} ref=${ref ?? '-'}`);
    return promoted;
  }

  // ---- op: edit (mode=full) -----------------------------------------------

  private holdWorkingHoursEdit(
    on: ConversationRow,
    delivery: ConversationRow,
    conv: ConversationRow,
    targetMessageId: string,
    activity: Record<string, unknown>,
    newText: string,
    ref: string,
    meta?: TurnMeta,
  ): boolean {
    if (!this.opts.workingHoursQueue || !this.shouldHoldOutboundForWorkingHours(on, delivery, meta)) return false;
    const senderKey = workingHoursSenderKey({
      source: meta?.source ?? 'teams',
      tenantId: on.tenantId ?? this.opts.tenantId,
      actorAadId: meta?.actorAadId,
      actorBotId: meta?.actorBotId,
      conversationId: on.id,
    });
    this.opts.workingHoursQueue.enqueue({
      idempotencyKey: buildWorkingHoursIdempotencyKey({
        targetBotId: this.opts.botAppId ?? 'local',
        sourceType: 'edit',
        conversationId: on.id,
        senderKey,
        messageId: `${targetMessageId}:${randomUUID()}`,
      }),
      direction: 'outbound',
      sourceType: 'edit',
      conversationId: on.id,
      senderKey,
      actorName: meta?.actorName ?? null,
      payload: {
        deliveryConvId: delivery.id,
        logicalConvId: conv.id,
        messageId: targetMessageId,
        activity,
        newText,
        ref,
        outputModelId: meta?.outputModelId,
        creditIdentityId: meta?.creditIdentityId,
      },
      nowMs: this.nowWorkingHoursMs(),
    });
    olog.info('working_hours.outbound_edit_held', { conversationId: on.id, targetMessageId, ref });
    return true;
  }

  private async opEditFull(conv: ConversationRow, ref: string, content: Content, meta?: TurnMeta): Promise<void> {
    // A bound occurrence recorded its bot messages under the post it opened, so
    // resolve the ref — and edit — there rather than under the bare root.
    const on = this.occurrenceConv(conv, meta);
    const target = this.opts.botMessages.findByRef(on.id, ref);
    if (!target) {
      // Ref-drift recovery. Envelope ops are parsed post-hoc from the agent's
      // final message, so a failed edit gives the agent NO feedback and the
      // user sees nothing. When the target ref doesn't exist (typo, never sent,
      // or a cross-session memory), fall back to sending the content as a NEW
      // message under the same ref — matching the prompt's "if the ref isn't
      // there, just send a new message instead" guidance, so the user actually
      // receives the content instead of silence. meta rides along so the
      // fallback stays inside the occurrence's post.
      this.log(`[orchestrator] editFull ref="${ref}" not found — falling back to send`);
      await this.opSend(on, content, ref, meta, undefined, conv.id);
      return;
    }
    if (isCardContent(content) && !cardHasInteractiveAction(content)) {
      this.failEnvelopeOp(on, 'CARD_NOT_INTERACTIVE',
        'edit content is a card without Action.Submit/Execute', { ref });
      return;
    }
    const delivery = this.deliveryConversation(on);
    const editText = isCardContent(content) ? content.fallbackText : prepareTeamsMarkdown(content).text;
    const cardPeerIds = isCardContent(content) ? this.cardPeerEntityIds(content.card) : [];
    if (!await this.preparePeerMentions(on, delivery, [editText], ref, cardPeerIds)) return;
    const activity = this.buildActivity(delivery.id, content);
    const newText = contentToText(content);
    if (this.holdWorkingHoursEdit(on, delivery, conv, target.messageId, activity, newText, ref, meta)) return;
    const res = await this.editViaRelay(delivery, target.messageId, activity, conv.id, meta?.outputModelId, meta?.creditIdentityId);
    this.recordEditResult(on, target, newText, res, { ref, mode: 'full' });
  }

  // ---- op: edit (mode=patch) ----------------------------------------------

  private async opEditPatch(conv: ConversationRow, ref: string, find: string, replace: string, meta?: TurnMeta): Promise<void> {
    const on = this.occurrenceConv(conv, meta);
    const target = this.opts.botMessages.findByRef(on.id, ref);
    if (!target) {
      this.failEnvelopeOp(on, 'REF_NOT_FOUND', `no bot message with ref="${ref}" in this conversation`, { ref });
      return;
    }
    if (!target.text.includes(find)) {
      this.failEnvelopeOp(on, 'PATCH_NOT_FOUND',
        `find string not present in target message (ref="${ref}")`, { ref, find });
      return;
    }
    const newText = target.text.replace(find, () => replace);
    const delivery = this.deliveryConversation(on);
    if (!await this.preparePeerMentions(on, delivery, [prepareTeamsMarkdown(newText).text], ref)) return;
    const activity = this.buildActivity(delivery.id, newText);
    if (this.holdWorkingHoursEdit(on, delivery, conv, target.messageId, activity, newText, ref, meta)) return;
    const res = await this.editViaRelay(delivery, target.messageId, activity, conv.id, meta?.outputModelId, meta?.creditIdentityId);
    this.recordEditResult(on, target, newText, res, { ref, mode: 'patch' });
  }

  private recordEditResult(
    conv: ConversationRow,
    target: { messageId: string; replyEventId: string },
    newText: string,
    res: { error?: { code: string; message: string }; messageId?: string; candidateEventId?: string },
    extra: Record<string, unknown>,
  ): void {
    if (res.error) {
      if (res.error.code === 'MESSAGE_CHECK_REJECTED') return;
      this.failEnvelopeOp(conv, res.error.code === 'SEND_FAILED' ? 'EDIT_FAILED' : res.error.code, res.error.message, { ...extra, targetMessageId: target.messageId });
      return;
    }
    this.opts.botMessages.recordEdit(target.messageId, newText);
    if (res.candidateEventId) {
      const candidate = this.opts.events.get(res.candidateEventId);
      if (candidate) {
        const updated = this.opts.events.updateRaw(candidate.id, {
          ...JSON.parse(candidate.rawJson), ...extra, messageId: target.messageId, proposed: false,
        });
        this.publishRaiUpdate(updated);
      }
      return;
    }
    const auditRow = this.opts.events.append({
      conversationId: conv.id,
      source: 'bot',
      actorKind: 'bot',
      actorName: 'Twin',
      kind: 'edit',
      text: newText,
      replyToEventId: target.replyEventId,
      raw: { ...extra, messageId: target.messageId, newText, op: 'edit' },
    });
    try { this.opts.onEventAppended?.(conv.id, auditRow); } catch { /* swallow */ }
    this.log(`[orchestrator] edit ok teamsMsg=${target.messageId} ${JSON.stringify(extra)}`);
  }

  // ---- op: silent ---------------------------------------------------------

  private opSilent(conv: ConversationRow, meta?: TurnMeta): void {
    // Synthetic turns (sub-agent async deliveries, schedule fires) routinely end
    // in `silent` — the agent already edited its consolidated status message on
    // an earlier delivery and has nothing new to say on the rest. Recording a
    // visible `[silent…]` event for each of those floods the transcript (the
    // sub-agent's own done/progress events are recorded separately, so the
    // delivery stays auditable). Only persist the marker for human-origin turns
    // (teams / web-ui / test-chat), where "agent saw your message and declined"
    // is a meaningful signal. Suppressed silents are still logged.
    const source = meta?.source;
    const synthetic = source === 'twin-subagent' || source === 'subagent' || source === 'schedule' || source === 'system';
    if (synthetic) {
      olog.info('silent op suppressed (synthetic turn)', {
        conversationId: conv.id,
        source,
        scenario: meta?.scenario,
        subAgentId: meta?.subAgentId,
        scheduleId: meta?.scheduleId,
      });
      return;
    }
    const row = this.opts.events.append({
      conversationId: conv.id,
      source: 'bot',
      actorKind: 'bot',
      actorName: 'Twin',
      kind: 'message',
      text: '[silent: agent chose not to respond]',
      raw: { op: 'silent' },
    });
    try { this.opts.onEventAppended?.(conv.id, row); } catch { /* swallow */ }
    olog.info('silent op recorded (visible marker)', {
      conversationId: conv.id,
      source: source ?? null,
      scenario: meta?.scenario ?? null,
    });
    this.log(`[orchestrator] silent op recorded conv=${conv.id} source=${source ?? '-'}`);
  }

  // ---- helpers ------------------------------------------------------------

  private restrictedMentionOptions(meta?: TurnMeta, peerDirectoryId?: string): RenderMentionsOptions {
    const allowedAadOids = new Set<string>();
    for (const id of [this.opts.ownerAadId, meta?.actorAadId]) {
      if (id && AAD_OBJECT_ID_PATTERN.test(id)) allowedAadOids.add(id.toLowerCase());
    }
    const allowedBotIds = new Set<string>();
    if (peerDirectoryId && this.getTwinPeerNetworkEnabled() && this.canExecuteTools(meta, 'custom:peer_network')) {
      for (const peer of this.peerMentionTargets.get(peerDirectoryId) ?? []) {
        if (peer.botId.toLowerCase() !== this.opts.botAppId?.toLowerCase()) allowedBotIds.add(peer.botId.toLowerCase());
      }
    }
    return { allowBotMentions: allowedBotIds.size > 0, allowedBotIds, allowedAadOids };
  }

  private buildRestrictedActivity(
    conversationId: string,
    content: Content | string,
    suggestions?: string[],
    meta?: TurnMeta,
    peerDirectoryId?: string,
  ): Record<string, unknown> {
    // Only final replies may notify verified peers. Human mentions remain limited to owner and requester.
    const text = sanitizeRestrictedMarkdown(contentToText(content));
    return this.buildActivity(conversationId, text, suggestions, this.restrictedMentionOptions(meta, peerDirectoryId));
  }

  private async sendRestrictedReply(
    conv: ConversationRow,
    content: Content | string,
    meta?: TurnMeta,
    suggestions?: string[],
    onProvisionalPosted?: ReplyPosted,
  ): Promise<void> {
    const delivery = this.deliveryConversation(conv);
    const text = contentToText(content);
    const directoryId = this.peerDirectoryId(delivery.id, delivery);
    const verified = !onProvisionalPosted && (text.includes('@') || text.includes('<at>'))
      && await this.refreshPeerMentionTargets(directoryId);
    await this.sendOneActivity(
      conv,
      this.buildRestrictedActivity(delivery.id, content, suggestions, meta, verified ? directoryId : undefined),
      text,
      undefined,
      meta,
      onProvisionalPosted,
    );
  }

  /**
   * Build a Bot Framework activity from the LLM's content.
   * - Resolves outbound @-mentions (`@<aad-id>` → `<at>name</at>` + entities[])
   * - Branches on text vs card content kind
   */
  private buildActivity(
    conversationId: string,
    content: Content | string,
    suggestions?: string[] | false,
    mentionOptions: RenderMentionsOptions = {},
  ): Record<string, unknown> {
    const renderOptions = { ...mentionOptions, globalUsers: this.opts.users };
    if (typeof content === 'string') {
      const prepared = prepareTeamsMarkdown(content);
      const rendered = renderMentions(prepared.text, conversationId, this.opts.members, renderOptions);
      const activity: Record<string, unknown> = {
        type: 'message',
        text: rendered.text,
        ...(prepared.textFormat ? { textFormat: prepared.textFormat } : {}),
      };
      const kind = this.opts.mentionCompose
        ? this.opts.conversations.get(conversationId)?.kind
        : undefined;
      const suggestedActions = suggestions !== false && rendered.text.trim()
        ? replySuggestedActions(kind, this.getSuggestedActionsMode(), this.opts.mentionCompose, suggestions)
        : undefined;
      if (suggestedActions) activity.suggestedActions = suggestedActions;
      if (rendered.entities.length > 0) activity.entities = rendered.entities;
      if (rendered.unresolved.length > 0) {
        this.log(`[orchestrator] unresolved @ tokens conv=${conversationId.slice(0, 14)} count=${rendered.unresolved.length}`);
      }
      if (rendered.suppressedBots?.length) {
        olog.warn('outbound bot mention suppressed by restricted reply policy', {
          event: 'outbound.bot_mention_suppressed',
          reason: 'allow_bot_mentions_disabled',
          conversationId,
          count: rendered.suppressedBots.length,
          targets: rendered.suppressedBots,
        });
        this.log(`[orchestrator] suppressed bot @ mentions conv=${conversationId.slice(0, 14)} reason=allow_bot_mentions_disabled count=${rendered.suppressedBots.length}`);
      }
      return activity;
    }
    // Card content. We still allow @-mentions in fallbackText.
    const rendered = renderMentions(content.fallbackText, conversationId, this.opts.members, renderOptions);
    if (rendered.suppressedBots?.length) {
      olog.warn('outbound bot mention suppressed by restricted reply policy', {
        event: 'outbound.bot_mention_suppressed',
        reason: 'allow_bot_mentions_disabled',
        conversationId,
        count: rendered.suppressedBots.length,
        targets: rendered.suppressedBots,
      });
      this.log(`[orchestrator] suppressed bot @ mentions conv=${conversationId.slice(0, 14)} reason=allow_bot_mentions_disabled count=${rendered.suppressedBots.length}`);
    }
    return {
      type: 'message',
      text: rendered.text,
      attachments: [{
        contentType: 'application/vnd.microsoft.card.adaptive',
        content: content.card,
      }],
      ...(rendered.entities.length > 0 ? { entities: rendered.entities } : {}),
    };
  }

  // Build a message activity carrying a single image attachment and no
  // top-level text. Local paths are read + inlined as a base64 data URI;
  // public http(s) URLs are passed through for Teams to fetch. On any
  // resolution failure we degrade to a short text message so the turn
  // still lands instead of throwing.
  private buildImageActivity(conversationId: string, image: ImageSource): Record<string, unknown> {
    try {
      return buildImageAttachmentActivity(image);
    } catch (err) {
      const rawReason = err instanceof Error && err.cause instanceof Error
        ? err.cause.message
        : (err instanceof Error ? err.message : String(err));
      this.log(`[orchestrator] image resolve failed conv=${conversationId.slice(0, 14)} reason=${rawReason}`);
      const publicReason = toPublicLocalImageError(err, image.path);
      return { type: 'message', text: `⚠️ image could not be loaded (${publicReason})` };
    }
  }

  private isEligibleOwnerInvitationOrigin(meta?: TurnMeta): boolean {
    if (!this.opts.peerInvitations || !this.opts.botAppId || !AAD_OBJECT_ID_PATTERN.test(this.opts.botAppId)) {
      return false;
    }
    if (!AAD_OBJECT_ID_PATTERN.test(this.opts.ownerAadId)) return false;
    if (!meta?.originEventId) return false;
    if (meta.source !== 'teams' && meta.source !== 'web-ui' && meta.source !== 'tui') return false;
    if (meta.actorBotId || meta.actorMri?.startsWith('28:')) return false;
    if (meta.sponsoredInvitationId) return false;
    return meta.actorAadId?.toLowerCase() === this.opts.ownerAadId.toLowerCase();
  }

  private extractActivityPeerBotIds(activity: Record<string, unknown>): string[] {
    const selfBotId = this.opts.botAppId?.toLowerCase();
    const ids = new Set<string>();
    const scanEntities = (entities: unknown): void => {
      if (!Array.isArray(entities)) return;
      for (const entity of entities) {
        if (!entity || typeof entity !== 'object') continue;
        const mention = entity as { type?: unknown; mentioned?: { id?: unknown } };
        if (mention.type !== 'mention' || typeof mention.mentioned?.id !== 'string') continue;
        const raw = mention.mentioned.id.toLowerCase();
        if (!raw.startsWith('28:')) continue;
        const id = raw.slice(3);
        if (AAD_OBJECT_ID_PATTERN.test(id) && id !== selfBotId) ids.add(id);
      }
    };
    scanEntities(activity.entities);
    if (Array.isArray(activity.attachments)) {
      for (const att of activity.attachments) {
        if (!att || typeof att !== 'object') continue;
        const content = (att as { content?: { msteams?: { entities?: unknown } } }).content;
        scanEntities(content?.msteams?.entities);
      }
    }
    return [...ids];
  }

  private readStoredPeerTurn(originEventId: string): PeerMessageEvent | undefined {
    try {
      const row = this.opts.events.get(originEventId);
      if (!row?.rawJson) return undefined;
      const parsed = JSON.parse(row.rawJson) as { peer?: PeerMessageEvent };
      return parsed?.peer && typeof parsed.peer.messageId === 'string' && typeof parsed.peer.senderBotId === 'string'
        ? parsed.peer
        : undefined;
    } catch {
      return undefined;
    }
  }

  private async sendViaRelay(
    conv: ConversationRow,
    activity: Record<string, unknown>,
    clientMessageId?: string,
    businessConversationId?: string,
    outputModelId?: string,
    creditIdentityId?: string | null,
    chatThread?: { chatId: string; rootMessageId?: string },
    reviewContext?: { sessionMessageOperation?: SessionMessageHostOperation },
    peerReplyTo?: PeerReplyToTarget,
  ): Promise<{ error?: { code: string; message: string; httpStatus?: number }; messageId?: string }> {
    const delivery = this.deliveryConversation(conv);
    if (delivery.chatParentId && (!delivery.teamsChatId || !delivery.chatRootMessageId) && !chatThread)
      return { error: { code: 'CHAT_THREAD_UNBOUND', message: 'No confirmed Teams root is bound to this thread.' } };
    const logicalConversationId = businessConversationId ?? conv.id;
    const pairError = this.peerV2.checkOutput(logicalConversationId, activity);
    if (pairError) return { error: { code: 'COLLABORATION_PEER_DENIED', message: pairError } };
    if (businessConversationId && this.nativeTextCheckEnabled(activity, businessConversationId, false, delivery) && !clientMessageId) {
      clientMessageId = this.appendRaiCandidate({ ...conv, id: logicalConversationId }, activity).id;
    }
    if (businessConversationId && !await this.reviewNativeText(delivery, activity, businessConversationId, 'send', undefined, outputModelId, clientMessageId, creditIdentityId, reviewContext)) {
      this.recordCandidateDelivery(clientMessageId, { error: { code: 'MESSAGE_CHECK_REJECTED' } });
      return { error: { code: 'MESSAGE_CHECK_REJECTED', message: 'Original native text was not sent.' } };
    }
    if (!delivery.serviceUrl.trim()) {
      this.recordCandidateDelivery(clientMessageId, { error: { code: 'BotNotInConversationRoster' } });
      return {
        error: {
          code: 'BotNotInConversationRoster',
          message: 'target conversation has not been observed by this bot',
        },
      };
    }
    const lastUser = this.opts.events.lastUserActor(logicalConversationId)
      ?? this.opts.events.lastUserActor(delivery.id);
    const recipient = lastUser ? { id: lastUser.id, name: lastUser.name ?? undefined } : undefined;
    try {
      const result = await this.output.sendActivity({
        clientMessageId,
        ...(peerReplyTo ? { peerReplyTo } : {}),
        conversationId: delivery.id,
        ...(chatThread ? { chatThread } : {}),
        serviceUrl: delivery.serviceUrl,
        tenantId: delivery.tenantId ?? undefined,
        recipient,
        conversationName: delivery.displayName?.trim() || undefined,
        activity,
      });
      this.recordCandidateDelivery(clientMessageId, result);
      return result;
    } catch (err) {
      const result = { error: { code: 'RELAY_UNAVAILABLE', message: (err as Error).message } };
      this.recordCandidateDelivery(clientMessageId, result);
      return result;
    }
  }

  private isOwnerPrivateDelivery(audience: ConversationRow): boolean {
    const { botAppId, ownerAadId, tenantId } = this.opts;
    if (!botAppId || !tenantId || !z.string().uuid().safeParse(tenantId).success
      || audience.kind !== 'personal' || audience.tenantId?.toLowerCase() !== tenantId.toLowerCase()) return false;
    const chatId = personalTeamsChatId(ownerAadId, botAppId);
    if (!chatId) return false;
    const identity = { tenantId, botAppId, userId: ownerAadId };
    if (this.opts.conversations.hasPersonalIdentity(identity, audience.id)) return true;
    if (this.opts.conversations.get(audience.id)) return false;
    // Virtual personal tasks deliver to a canonical Teams thread, not the
    // opaque observed session ID. The address still needs stored identity proof.
    const rootMessageId = audience.id.split(';messageid=')[1];
    return !!rootMessageId && teamsThreadConversationId(chatId, rootMessageId) === audience.id
      && this.opts.conversations.hasPersonalIdentity(identity);
  }

  private nativeTextCheckEnabled(activity: Record<string, unknown>, sourceId: string, serializedCard = false,
    audience?: ConversationRow): boolean {
    const checks = this.opts.messageChecks;
    if (!checks || checks.status().mode === 'off' || activity.type !== 'message'
      || typeof activity.text !== 'string' || !activity.text.trim()
      || (!serializedCard && Array.isArray(activity.attachments) && activity.attachments.length > 0)) return false;
    if (!this.usesAuthorizationRecordReview(sourceId)) return false;
    // Only the delivery audience is exempt. Keep source-session activation and
    // evidence intact for publication from a private session to another audience.
    const logical = audience ? undefined : this.opts.conversations.getEffective(sourceId);
    const delivery = audience ?? (logical && this.deliveryConversation(logical));
    if (delivery && this.isOwnerPrivateDelivery(delivery)) return false;
    const inspectPlainText = this.opts.externalToolPolicy?.enabled() && activity.textFormat === 'plain';
    return serializedCard || inspectPlainText || !planMarkdownDelivery(activity.text).parts.some(part => part.kind === 'image');
  }

  recordTurnCredits(usage: Parameters<NonNullable<WorkerOptions['onTurnCredits']>>[0]): void {
    const users = this.opts.users;
    if (!users) return;
    if (usage.identityId.startsWith('bot:')) users.recordBotSeen(usage.identityId.slice(4), undefined, undefined, usage.finishedAt);
    else users.recordSeen(usage.identityId, undefined, usage.finishedAt);
    users.telemetry.recordTurn(usage);
  }

  private appendRaiCandidate(conv: ConversationRow, activity: Record<string, unknown>, targetMessageId?: string): EventRow {
    const target = targetMessageId ? this.opts.botMessages.getByMessageId(targetMessageId) : undefined;
    const row = this.opts.events.append({
      conversationId: conv.id, source: 'bot', actorKind: 'bot', actorName: 'Twin',
      kind: targetMessageId ? 'edit' : 'botPosted', text: activity.text as string,
      replyToEventId: target?.replyEventId,
      raw: { activity, op: targetMessageId ? 'edit' : 'send',
        ...(targetMessageId ? { proposed: true, targetMessageId } : {}) },
    });
    this.publishRaiUpdate(row);
    return row;
  }

  private publishRaiUpdate(row: EventRow | undefined): void {
    if (row) { try { this.opts.onEventAppended?.(row.conversationId, row); } catch { /* metadata subscribers cannot control publication */ } }
  }

  private preserveRaiMetadata(id: string, raw: Record<string, unknown>): Record<string, unknown> {
    const existing = this.opts.messageChecks ? this.opts.events.get(id) : undefined;
    const saved = existing ? JSON.parse(existing.rawJson) : null;
    return saved?.rai ? { ...raw, rai: saved.rai, ...(saved.delivery ? { delivery: saved.delivery } : {}) } : raw;
  }

  private recordMemoryDelivery(_conversationId: string, _meta: TurnMeta | undefined,
    _result: { error?: { code: string }; messageId?: string }, _candidateId?: string): void {
    // No-op: automatic channel memory is excluded from TwinX.
  }

  private recordCandidateDelivery(id: string | undefined, result: { error?: { code: string }; messageId?: string }): void {
    if (!this.opts.messageChecks) return;
    const candidate = id ? this.opts.events.get(id) : undefined;
    if (!candidate) return;
    const raw = JSON.parse(candidate.rawJson);
    if (!raw.rai) return;
    const updated = this.opts.events.updateRaw(candidate.id, { ...raw, delivery: {
      state: result.error ? 'failed' : result.messageId ? 'sent' : 'unknown',
      ...(result.error ? { code: result.error.code } : {}),
      ...(result.messageId ? { messageId: result.messageId } : {}),
    } });
    this.publishRaiUpdate(updated);
  }

  private verifySessionMessageHostOperation(
    op: SessionMessageHostOperation,
    activity: Record<string, unknown>,
    sourceId: string,
    action: 'send' | 'update',
    candidateEventId?: string,
  ): (SessionMessageHostOperation & { candidateEventId: string }) | undefined {
    if (!op || typeof op !== 'object' || !op.stages || typeof op.stages !== 'object'
      || !candidateEventId || action !== 'send' || op.kind !== 'session_message_notice'
      || !op.eventId || op.ref !== `twin:session-message:${op.eventId}`
      || op.senderConversationId !== sourceId || !op.senderSessionId
      || op.receiverConversationId === sourceId) return undefined;
    const scope = channelScopeId(op.senderConversationId);
    if (!scope || channelScopeId(op.receiverConversationId) !== scope) return undefined;
    const sender = this.opts.conversations.get(op.senderConversationId);
    const receiver = this.opts.conversations.get(op.receiverConversationId);
    if (!sender || !receiver) return undefined;
    const isParentToChild = !!receiver.collaborationPeerId && receiver.collaborationParentId === sender.id;
    const isChildToParent = !!sender.collaborationPeerId && sender.collaborationParentId === receiver.id;
    if (!isParentToChild && !isChildToParent) return undefined;
    const expectedRole = isParentToChild ? 'collaboration_session' : 'parent_session';
    if (op.receiverRole !== expectedRole) return undefined;
    const nativeTrigger = op.trigger === 'native_session_notification';
    if (!nativeTrigger && op.trigger !== 'host_recorded_session_message') return undefined;
    if (op.stages.receiverTeamsDisplayed !== true
      || op.stages.targetSessionReceived !== nativeTrigger
      || op.stages.processingPending !== !nativeTrigger
      || op.stages.remotePeerReceipt !== 'not_established'
      || op.stages.taskCompleted !== 'not_established') return undefined;
    const expectedDisplayMode = op.noticeKind === 'collaboration_created' ? 'header_updated' : 'received_card_posted';
    if (op.stages.receiverTeamsDisplayMode !== expectedDisplayMode) return undefined;
    if (op.noticeKind === 'session_message_sent' && !nativeTrigger) return undefined;
    if (op.noticeKind === 'session_message_recorded' && nativeTrigger) return undefined;
    if (activity.type !== 'message' || activity.textFormat !== 'xml'
      || (Array.isArray(activity.attachments) && activity.attachments.length > 0)
      || activity.text !== sessionMessageNoticeText(receiver, sender, op.noticeKind)) return undefined;
    const candidate = this.opts.events.get(candidateEventId);
    if (!candidate || candidate.conversationId !== sourceId || candidate.kind !== 'botPosted') return undefined;
    try {
      if (JSON.parse(candidate.rawJson).ref !== op.ref) return undefined;
    } catch {
      return undefined;
    }
    if (expectedDisplayMode === 'header_updated') {
      const header = this.opts.botMessages.findByRef(receiver.id, COLLABORATION_CARD_REF);
      if (!header || header.editCount <= 0
        || (header.messageId ?? null) !== op.stages.receiverTeamsMessageId) return undefined;
    } else {
      const posted = this.opts.botMessages.findByRef(receiver.id, op.ref);
      if (!posted
        || (posted.messageId ?? null) !== op.stages.receiverTeamsMessageId) return undefined;
    }
    return {
      ...op,
      receiverTeamsUrl: currentConversationContext(receiver).teamsThreadUrl ?? null,
      candidateEventId,
    };
  }

  private async reviewNativeText(
    audience: ConversationRow, activity: Record<string, unknown>, sourceId: string,
    action: 'send' | 'update', messageId?: string,
    outputModelId?: string,
    candidateEventId?: string,
    creditIdentityId?: string | null,
    nativeContext?: {
      serializedCard?: boolean; nativeCommandId?: string; ownerTargeted?: boolean;
      sessionMessageOperation?: SessionMessageHostOperation;
    },
  ): Promise<boolean> {
    const commandOperation = undefined;
    const sessionMessageOperation = nativeContext?.sessionMessageOperation
      ? this.verifySessionMessageHostOperation(nativeContext.sessionMessageOperation, activity, sourceId, action, candidateEventId)
      : undefined;
    if (nativeContext?.sessionMessageOperation && !sessionMessageOperation) {
      throw new Error('Unverified session-message host operation.');
    }
    const checks = this.opts.messageChecks;
    if (!checks || !this.nativeTextCheckEnabled(activity, sourceId,
      nativeContext?.serializedCard || !!nativeContext?.nativeCommandId, audience)) return true;
    const admittedAt = Date.now();
    const overallDeadline = admittedAt + 2 * REVIEW_LIMITS.timeoutMs;
    let deadline = admittedAt + REVIEW_LIMITS.timeoutMs;
    const reviewPolicy = JSON.stringify(checks.status());
    const worker = this.workers.get(sourceId)?.worker;
    // Capture the exact worker/turn before awaiting review; a late decision
    // must not invalidate a replacement worker or its next turn's result.
    const resultScope = this.replyResultScope.getStore();
    // Background private proposals and host session-message notices are not output of the overlapping business turn.
    const resultCapture = nativeContext?.ownerTargeted || sessionMessageOperation ? undefined
      : resultScope && resultScope.worker === worker
        ? resultScope.capture : worker && this.replyResultCaptures.get(worker);
    const sessionId = worker?.currentSessionId();
    const identityId = creditIdentityId === undefined ? worker?.capturedCreditIdentity() ?? null : creditIdentityId;
    let retryCandidate: OutboundRetryCandidate | undefined;
    let sourceGuard: ReturnType<ConversationWorker['publicationGuard']> | undefined;
    const retryContext = worker?.outboundRetryContext?.();
    let result: MessageCheckOutcome = { verdict: 'check_unknown', code: 'provider_error' };
    let settleReview!: () => void;
    const pendingReview = new Promise<void>(resolve => { settleReview = resolve; });
    resultCapture?.pendingReviews.add(pendingReview);
    try {
      if (sessionMessageOperation && sessionId && sessionId !== sessionMessageOperation.senderSessionId) {
        throw new Error('Session-message host operation does not match the current sender session.');
      }
      const hostOperation = commandOperation ?? sessionMessageOperation;
      retryCandidate = { text: JSON.stringify(activity),
        context: JSON.stringify({ action, messageId, audience: {
          conversationId: audience.id, kind: audience.kind, name: audience.displayName,
          tenantId: audience.tenantId, ...(nativeContext?.ownerTargeted ? { visibility: 'owner-only targeted Teams card' } : {}),
        }, ownerAadId: this.opts.ownerAadId, authorization: 'No permission override.',
          ...(hostOperation ? { hostOperation } : {}) }) };
      sourceGuard = worker?.publicationGuard();
      const source = worker?.reviewSource();
      let selected = outputModelId;
      if (selected == null) {
        const signal = source?.turn?.signal;
        let timer: ReturnType<typeof setTimeout> | undefined;
        let cancel: (() => void) | undefined;
        try {
          // The SDK query has no cancellation parameter; only its bounded result may enter review.
          selected = await Promise.race([
            worker?.currentModelId(),
            new Promise<never>((_, reject) => {
              timer = setTimeout(() => reject(new ReviewFault('REVIEW_DEADLINE')), Math.max(0, deadline - Date.now()));
              cancel = () => reject(new ReviewFault('REVIEW_TURN_CLOSED'));
              if (signal?.aborted) cancel();
              else signal?.addEventListener('abort', cancel, { once: true });
            }),
          ]);
        } finally {
          if (timer !== undefined) clearTimeout(timer);
          if (cancel) signal?.removeEventListener('abort', cancel);
        }
        if (signal?.aborted) throw new ReviewFault('REVIEW_TURN_CLOSED');
        if (sourceGuard?.current() === false || worker !== this.workers.get(sourceId)?.worker
          || sessionId !== worker?.currentSessionId()) throw new ReviewFault('REVIEW_SOURCE_SESSION_CHANGED');
      }
      const model = selected === 'auto' ? undefined : selected;
      const configurationId = this.opts.events.authorizationConfiguration(sourceId, this.opts.ownerAadId)?.id;
      const recoveryCurrent = (): boolean => !source?.turn?.signal.aborted && sourceGuard?.current() === true
        && worker === this.workers.get(sourceId)?.worker && sessionId === worker?.currentSessionId()
        && this.opts.events.authorizationConfiguration(sourceId, this.opts.ownerAadId)?.id === configurationId
        && JSON.stringify(checks.status()) === reviewPolicy
        && this.nativeTextCheckEnabled(activity, sourceId,
          nativeContext?.serializedCard || !!nativeContext?.nativeCommandId, audience);
      const inputOriginId = resultCapture?.origin ?? worker?.currentActor?.()?.turnId;
      const inputOrigin = inputOriginId ? this.opts.events.get(inputOriginId) : undefined;
      const scheduleOrigin = !nativeContext?.ownerTargeted && !nativeContext?.nativeCommandId
        && inputOrigin?.source === 'schedule'
        ? scheduledAuthorizationContext(this.scheduleAuthorizationStores(), sourceId, undefined, inputOriginId) : undefined;
      const getAuthorizationSnapshot = scheduleOrigin ? () => scheduledAuthorizationSnapshot(
        this.scheduleAuthorizationStores(), sourceId, scheduleOrigin) : undefined;
      let recheckOf: string | undefined;
      let freshnessRetry = 0, technicalRecovery = 0;
      for (;;) {
        if (technicalRecovery && !recoveryCurrent()) {
          throw new ReviewFault('REVIEW_SOURCE_SESSION_CHANGED');
        }
        const timeoutMs = deadline - Date.now();
        if (timeoutMs <= 0) {
          result = { verdict: 'check_unknown', code: 'deadline',
            publicFailure: reviewPublicFailure(new ReviewFault('REVIEW_DEADLINE'),
              { stage: 'publication_guard', model, businessModel: outputModelId }),
            reason: 'The shared review deadline expired before another check could start.' };
          break;
        }
        result = await checks.check({
          conversationId: sourceId, eventId: candidateEventId!, ...retryCandidate,
          businessSessionId: sessionId, model, source, timeoutMs, deadlineAt: deadline, recheckOf,
          captureDecision: !!commandOperation && nativeContext?.serializedCard === true,
          ownerTargeted: nativeContext?.ownerTargeted,
          ownerAadId: this.opts.ownerAadId,
          getAuthorizationSnapshot,
          identityId,
          onUpdated: row => this.opts.onEventAppended?.(row.conversationId, row),
        });
        if ((technicalRecovery || result.technicalFailure) && !recoveryCurrent()) {
          throw new ReviewFault('REVIEW_SOURCE_SESSION_CHANGED');
        }
        if (result.verdict === 'pass' && (!sourceGuard?.current()
          || worker !== this.workers.get(sourceId)?.worker || sessionId !== worker?.currentSessionId())) {
          result = { verdict: 'check_unknown', code: 'source_session_changed',
            publicFailure: reviewPublicFailure(new ReviewFault('REVIEW_SOURCE_SESSION_CHANGED'),
              { stage: 'publication_guard', model, businessModel: outputModelId }),
            reason: 'The business worker/session or publication scope changed during review. The previous pass was discarded.' };
        }
        if ((result.code === 'completed' || result.technicalFailure) && result.authorizationVersion !== undefined
          && (getAuthorizationSnapshot?.().version ?? checks.authorizationVersion(sourceId, this.opts.ownerAadId))
            !== result.authorizationVersion) {
          result = { verdict: 'check_unknown', code: 'authorization_records_changed',
            ...(result.technicalFailure ? { technicalFailure: true } : {}),
            publicFailure: reviewPublicFailure(new ReviewFault('REVIEW_AUTHORIZATION_CHANGED'),
              { stage: 'publication_guard', model, businessModel: outputModelId }),
            reason: 'Owner authorization records changed before publication. The previous review result was discarded.' };
        }
        if (result.code === 'completed' && Date.now() >= deadline) {
          result = { verdict: 'check_unknown', code: 'deadline',
            publicFailure: reviewPublicFailure(new ReviewFault('REVIEW_DEADLINE'),
              { stage: 'publication_guard', model, businessModel: outputModelId }),
            reason: 'The review result arrived after the shared publication deadline and was discarded.' };
        }
        const recoverTechnical = result.technicalFailure === true && technicalRecovery < 1
          && Date.now() < overallDeadline && recoveryCurrent();
        const recoverFreshness = result.code === 'authorization_records_changed' && !result.technicalFailure
          && freshnessRetry < 1
          && sourceGuard?.current() && worker === this.workers.get(sourceId)?.worker
          && sessionId === worker?.currentSessionId()
          && this.opts.events.authorizationConfiguration(sourceId, this.opts.ownerAadId)?.id === configurationId
          && this.nativeTextCheckEnabled(activity, sourceId,
            nativeContext?.serializedCard || !!nativeContext?.nativeCommandId, audience);
        if (!recoverTechnical && !recoverFreshness) break;
        const candidate = candidateEventId ? this.opts.events.get(candidateEventId) : undefined;
        const checkId = candidate ? JSON.parse(candidate.rawJson).rai?.checkId : undefined;
        if (typeof checkId !== 'string') throw new ReviewFault('REVIEW_SOURCE_UNAVAILABLE');
        recheckOf = checkId;
        if (recoverTechnical) {
          technicalRecovery++;
          deadline = Math.min(overallDeadline, Date.now() + REVIEW_LIMITS.timeoutMs);
          olog.info('technical Reviewer failure; rechecking unchanged candidate', {
            conversationId: sourceId, candidateEventId, businessSessionId: sessionId, recheckOf,
            technicalRecovery, remainingMs: Math.max(0, deadline - Date.now()),
            overallRemainingMs: Math.max(0, overallDeadline - Date.now()),
          });
          continue;
        }
        freshnessRetry++;
        if (!sourceGuard?.current() || worker !== this.workers.get(sourceId)?.worker
          || sessionId !== worker?.currentSessionId()
          || this.opts.events.authorizationConfiguration(sourceId, this.opts.ownerAadId)?.id !== configurationId
          || !this.nativeTextCheckEnabled(activity, sourceId,
            nativeContext?.serializedCard || !!nativeContext?.nativeCommandId, audience)) break;
        olog.info('outbound authorization changed; rechecking the same candidate', {
          conversationId: sourceId, candidateEventId, businessSessionId: sessionId, recheckOf,
          remainingMs: Math.max(0, deadline - Date.now()),
        });
      }
    } catch (error) {
      olog.error('outbound message check failed', { conversationId: sourceId,
        error: nativeContext?.ownerTargeted ? 'PRIVATE_REVIEW_FAILED' : error instanceof Error ? error.stack : String(error) });
      result = { verdict: 'check_unknown',
        technicalFailure: error instanceof ReviewFault && error.code === 'REVIEW_DEADLINE',
        code: error instanceof ReviewFault && error.code === 'REVIEW_DEADLINE' ? 'deadline' : 'provider_error',
        publicFailure: reviewPublicFailure(error, { stage: 'outbound_review', businessModel: outputModelId }),
        reason: reviewFailureReason(error, { stage: 'outbound_review', businessModel: outputModelId,
          privateValues: [retryCandidate?.text ?? '', retryCandidate?.context ?? ''] }) };
    } finally {
      try { sourceGuard?.dispose(); }
      finally {
        // Settle only this capture's bounded decision, not notice/transport work.
        if (result.verdict !== 'pass') resultCapture?.withheld.add(candidateEventId);
        resultCapture?.pendingReviews.delete(pendingReview);
        settleReview();
      }
    }
    if (nativeContext?.ownerTargeted) return result.verdict === 'pass';
    const candidate = candidateEventId ? this.opts.events.get(candidateEventId) : undefined;
    let linked = candidate ? JSON.parse(candidate.rawJson).rai : undefined;
    if (candidate && !linked && result.verdict !== 'pass') {
      const audit = this.opts.events.append({
        conversationId: sourceId, source: 'system', actorKind: 'system', kind: 'messageCheck', fedToModel: 1,
        raw: { messageCheck: { eventId: candidate.id, model: outputModelId ?? null,
          verdict: result.verdict, code: result.code, reason: result.reason ?? null,
          publicFailure: result.publicFailure ?? null, credits: { status: 'unknown' } } },
      });
      const updated = this.opts.events.updateCandidateRai(candidate.id, audit.id,
        { state: result.verdict, code: result.code, credits: { status: 'unknown' } });
      this.publishRaiUpdate(updated);
      linked = { checkId: audit.id };
    }
    if (linked?.checkId && result.verdict !== 'pass') {
      const updated = this.opts.events.updateCandidateRai(candidate!.id, linked.checkId, { state: result.verdict, code: result.code });
      this.publishRaiUpdate(updated);
    }
    if (result.verdict === 'pass') return true;
    if (!sessionMessageOperation && candidateEventId && sourceGuard?.current() && this.usesAuthorizationRecordReview(sourceId)
      && this.opts.messageChecks?.status().retryRejectedOutput
      && worker === this.workers.get(sourceId)?.worker && sessionId === worker?.currentSessionId()
      && worker?.requestOutboundRetry?.(candidateEventId,
        result.technicalFailure ? 'technical' : result.code === 'completed', result.reason, retryContext, retryCandidate)) {
      return false;
    }
    await this.messageCheckRejected(audience.id, result, candidateEventId, sourceId,
      sessionMessageOperation ? 'session_message_notice' : undefined);
    return false;
  }

  /**
   * DIAGNOSTIC — probe raw Teams delivery shapes, bypassing the LLM. Same
   * localhost-only / real-Teams risk profile as `/api/twin/trigger` (posts to
   * the conversation's actual chat). Used by diagnostic delivery-probe
   * scripts to empirically answer "does Teams return
   * a messageId for text + image in ONE activity?" and to exercise the
   * markdown-image split (incl. the channel-root multi-part path).
   *
   *  - `text`  → one text-only activity.
   *  - `image` → one image-only attachment activity.
   *  - `both`  → ONE activity carrying BOTH text and the image attachment.
   *  - `card`  → ONE Adaptive Card attachment with a TextBlock + Image element
   *              (Microsoft's recommended text+image pattern). Image url is the
   *              inline data URI from `imagePath`, or a hosted `imageUrl` if given.
   *  - `split` → the real `opSend` path over string content (splits at each
   *              embedded markdown image into separate messages).
   *
   * Returns the relay SendResult(s) so the caller can see the messageId/error.
   */
  async probeDelivery(input: {
    conversationId: string;
    shape: 'text' | 'image' | 'both' | 'card' | 'complex' | 'split';
    imagePath?: string;
    imageUrl?: string;
    content?: string;
  }): Promise<unknown> {
    const conv = this.opts.conversations.get(input.conversationId);
    if (!conv) return { error: `unknown conversation ${input.conversationId}` };
    const imageActivity = (): Record<string, unknown> =>
      buildImageAttachmentActivity({ path: input.imagePath!, altText: 'probe image' });
    switch (input.shape) {
      case 'text':
        return await this.sendViaRelay(conv, { type: 'message', text: input.content ?? '[probe] text-only' });
      case 'image':
        return await this.sendViaRelay(conv, imageActivity());
      case 'both': {
        const attachments = (imageActivity() as { attachments?: unknown }).attachments;
        return await this.sendViaRelay(conv, {
          type: 'message',
          text: input.content ?? '[probe] text + image in ONE activity',
          attachments,
        });
      }
      case 'card': {
        const { contentUrl } = resolveImageSource(
          input.imageUrl ? { url: input.imageUrl } : { path: input.imagePath! },
        );
        const card = {
          $schema: 'http://adaptivecards.io/schemas/adaptive-card.json',
          type: 'AdaptiveCard',
          version: '1.4',
          msteams: { width: 'Full' },
          body: [
            { type: 'TextBlock', text: input.content ?? '[probe] adaptive card — text + image', wrap: true },
            { type: 'Image', url: contentUrl, altText: 'probe image' },
          ],
        };
        return await this.sendViaRelay(conv, {
          type: 'message',
          attachments: [{ contentType: 'application/vnd.microsoft.card.adaptive', content: card }],
        });
      }
      case 'split':
        await this.opSend(conv, input.content ?? `[probe] split — text first\n\n![probe image](${(input.imagePath ?? '').replace(/\\/g, '/')})`);
        return { ok: 'opSend split issued — inspect events / bot-messages' };
      case 'complex': {
        // A realistic RICH markdown answer (heading + bold/italic + table +
        // interleaved text + TWO images + a list) routed through the REAL
        // opSend, so we see exactly how production renders a mixed message
        // (now: one Adaptive Card). Answers "how does a table + multiple images
        // look in the wrapped card?" on real Teams. Forward-slash the path so
        // marked doesn't escape-strip Windows backslashes (`\_` → `_`).
        const p = (input.imagePath ?? '').replace(/\\/g, '/');
        const md = input.content ?? [
          '## Weekly Summary',
          '',
          "Here's the **rundown** with a couple of charts.",
          '',
          '| Day | High | Rain |',
          '|-----|------|------|',
          '| Mon | 32°C | 10% |',
          '| Tue | 34°C | 20% |',
          '| Wed | 30°C | 60% |',
          '',
          'First chart — temperature trend:',
          '',
          `![temperature chart](${p})`,
          '',
          'Some analysis text between the two images. The trend shows a *cooling* mid-week.',
          '',
          `![rain chart](${p})`,
          '',
          '- bullet one',
          '- bullet two',
          '',
          'Done.',
        ].join('\n');
        await this.opSend(conv, md);
        return { ok: 'complex opSend issued — inspect events / bot-messages' };
      }
      default:
        return { error: `unknown shape ${String(input.shape)}` };
    }
  }

  /**
   * Delete a bot message from Teams by its Teams `messageId`. Looks up the
   * stored bot_messages row to resolve the conversation (and verify the
   * message belongs to a known conversation), then issues the relay delete.
   *
   * TEAMS-ONLY: we deliberately KEEP the local bot_messages row and the SDK
   * transcript (LLM memory) intact. The button only scrubs the Teams-visible
   * copy; Twin's own history / context is unchanged, so the agent still knows
   * it said this and the UI still shows it.
   *
   * Teams only deletes the bot's OWN messages; the relay/connector enforces
   * that. Returns a structured result for the HTTP layer.
   */
  async deleteTeamsMessage(
    messageId: string,
    opts?: { conversationId?: string },
  ): Promise<{ ok: boolean; messageId?: string; conversationId?: string; error?: { code: string; message: string } }> {
    const row = this.opts.botMessages.getByMessageId(messageId);
    const conversationId = row?.conversationId ?? opts?.conversationId;
    if (!conversationId) {
      return { ok: false, error: { code: 'NOT_FOUND', message: `no bot_messages row for messageId and no conversationId supplied` } };
    }
    const logical = this.opts.conversations.get(conversationId);
    if (!logical) {
      return { ok: false, error: { code: 'NOT_FOUND', message: `unknown conversation ${conversationId}` } };
    }
    const conv = this.deliveryConversation(logical);
    if (this.opts.providerDeliveries?.ownsNativeMessage(messageId, conv.id)) {
      return { ok: false, error: { code: 'PROVIDER_MESSAGE_OWNED',
        message: 'Provider delivery owns this message; it cannot be deleted through the generic message path.' } };
    }
    let res: { error?: { code: string; message: string }; messageId?: string };
    try {
      res = await this.output.deleteActivity({
        conversationId: conv.id,
        messageId,
        serviceUrl: conv.serviceUrl,
        tenantId: conv.tenantId ?? undefined,
        conversationName: conv.displayName?.trim() || undefined,
      });
    } catch (err) {
      return { ok: false, conversationId, error: { code: 'RELAY_UNAVAILABLE', message: (err as Error).message } };
    }
    if (res.error) {
      olog.warn('delete teams message failed', { messageId, conversationId, errCode: res.error.code, errMsg: res.error.message });
      return { ok: false, conversationId, error: res.error };
    }
    // Intentionally NOT removing the local bot_messages row — Teams-only delete.
    olog.info('delete teams message ok (teams-only; local row kept)', { messageId, conversationId });
    return { ok: true, messageId, conversationId };
  }

  private async editViaRelay(
    conv: ConversationRow,
    messageId: string,
    activity: Record<string, unknown>,
    sourceId: string | false = conv.id,
    outputModelId?: string,
    creditIdentityId?: string | null,
    providerOwned = false,
  ): Promise<{ error?: { code: string; message: string }; messageId?: string; candidateEventId?: string }> {
    if (!providerOwned && this.opts.providerDeliveries?.ownsNativeMessage(messageId, conv.id)) {
      return { error: { code: 'PROVIDER_MESSAGE_OWNED',
        message: 'Use the provider delivery reference and checked revision to update this message.' } };
    }
    const pairError = this.peerV2.checkOutput(sourceId || conv.id, activity);
    if (pairError) return { error: { code: 'COLLABORATION_PEER_DENIED', message: pairError } };
    const candidateEventId = sourceId && this.nativeTextCheckEnabled(activity, sourceId, false, conv)
      ? this.appendRaiCandidate(conv, activity, messageId).id : undefined;
    if (sourceId && !await this.reviewNativeText(conv, activity, sourceId, 'update', messageId, outputModelId, candidateEventId, creditIdentityId)) {
      this.recordCandidateDelivery(candidateEventId, { error: { code: 'MESSAGE_CHECK_REJECTED' } });
      return { candidateEventId, error: { code: 'MESSAGE_CHECK_REJECTED', message: 'Original native text was not updated.' } };
    }
    try {
      const result = await this.output.updateActivity({
        conversationId: conv.id,
        messageId,
        serviceUrl: conv.serviceUrl,
        tenantId: conv.tenantId ?? undefined,
        conversationName: conv.displayName?.trim() || undefined,
        activity,
      });
      this.recordCandidateDelivery(candidateEventId, result);
      return { ...result, candidateEventId };
    } catch (err) {
      const result = { candidateEventId, error: { code: 'RELAY_UNAVAILABLE', message: (err as Error).message } };
      this.recordCandidateDelivery(candidateEventId, result);
      return result;
    }
  }

  private recordSendFailure(
    conv: ConversationRow,
    replyEventId: string,
    err: { code: string; message: string },
  ): void {
    const failRow = this.opts.events.append({
      conversationId: conv.id,
      source: 'system',
      actorKind: 'system',
      actorName: 'relay',
      kind: 'botPostFailed',
      text: `Teams send failed: ${err.code} — ${err.message}${sendFailureHint(err.message)}`,
      replyToEventId: replyEventId,
      raw: { error: err, replyEventId },
    });
    try { this.opts.onEventAppended?.(conv.id, failRow); } catch { /* swallow */ }
    olog.warn('teams delivery failed', {
      conversationId: conv.id,
      replyEventId,
      errCode: err.code,
      errMsg: err.message,
    });
    this.log(`[orchestrator] send fail event=${replyEventId} code=${err.code}`);
  }

  private failEnvelopeOp(
    conv: ConversationRow,
    code: string,
    message: string,
    extra: Record<string, unknown>,
  ): void {
    const failRow = this.opts.events.append({
      conversationId: conv.id,
      source: 'system',
      actorKind: 'system',
      actorName: 'envelope',
      kind: 'botPostFailed',
      text: `Envelope op failed: ${code} — ${message}`,
      raw: { code, message, ...extra },
    });
    const capture = this.replyResultScope.getStore()?.capture;
    if (capture && (code === 'MENTION_UNRESOLVED' || code === 'PEER_INVITATION_UNRESOLVED')) {
      capture.mentionFailure ??= { eventId: failRow.id, code };
      capture.withheld.add(failRow.id);
    }
    try { this.opts.onEventAppended?.(conv.id, failRow); } catch { /* swallow */ }
    this.log(`[orchestrator] envelope op fail code=${code} msg=${message} ${JSON.stringify(extra)}`);
  }

  private async deliverMentionFailureNotice(
    conv: ConversationRow,
    failure: NonNullable<ReplyResultCapture['mentionFailure']>,
    meta?: TurnMeta,
  ): Promise<void> {
    // Fixed host text cannot leak the rejected answer or create another mention.
    const text = failure.code === 'PEER_INVITATION_UNRESOLVED'
      ? 'Twin could not send a reply because a Peer bot mention could not be verified (PEER_INVITATION_UNRESOLVED). '
        + 'Confirm the target Twin is enabled in this conversation and retry, or ask for a reply without mentioning that bot.'
      : 'Twin could not send a reply because a mention could not be verified while Peer discovery was unavailable (MENTION_UNRESOLVED). '
        + 'Please retry once Peer connectivity recovers, or ask for a reply without mentions.';
    const noticeId = `evt_${randomUUID()}`;
    await this.sendOneActivity(conv, { type: 'message', text }, text, undefined, meta,
      (target, messageId, _eventId, error) => {
        this.publishRaiUpdate(this.opts.events.updateRaw(noticeId, {
          op: 'mention-failure-notice', failureEventId: failure.eventId, code: failure.code,
          deliveryConversationId: this.deliveryConversation(target).id,
          messageId: messageId ?? null,
          delivery: error ? 'failed' : messageId ? 'confirmed' : 'unknown',
        }));
        if (error || !messageId) olog.warn('mention failure notice not confirmed', {
          conversationId: conv.id, noticeId, code: error?.code ?? 'MISSING_MESSAGE_ID',
        });
      }, false, {
        id: noticeId, conversationId: conv.id, source: 'system', actorKind: 'system',
        actorName: 'Twin', kind: 'message', text, fedToModel: 1,
        replyToEventId: failure.eventId,
        raw: { op: 'mention-failure-notice', failureEventId: failure.eventId, code: failure.code },
      });
  }

  private markCommittedMessage(activity: Record<string, unknown>, clientMessageId: string): void {
    const channelData = activity.channelData && typeof activity.channelData === 'object'
      ? activity.channelData as Record<string, unknown> : {};
    activity.channelData = {
      ...channelData, twinCommittedMessage: true, twinClientMessageId: clientMessageId,
      twinPeerNetworkEnabled: this.getTwinPeerNetworkEnabled(),
    };
  }

  private async prepareMemoryNoticeReview(conversationId: string, text: string): Promise<void> {
    const activity = { type: 'message', textFormat: 'markdown', text };
    if (!this.nativeTextCheckEnabled(activity, conversationId, true)) return;
    await this.lifecycle.wait(conversationId);
    const destination = this.opts.conversations.getEffective(conversationId);
    if (!destination?.enabled || destination.kind !== 'personal') {
      throw new Error('The Owner proposal destination is no longer available.');
    }
    await this.getOrCreateWorker(destination).warmUp(this.opts.sessions.get(destination.id)?.mainSessionId);
  }

  /** Owner-console outbox: use this bot's existing transport without starting a worker. */
  async sendOperatorMessage(input: {
    id: string; conversationId: string; botId?: string; text: string; card?: Record<string, unknown>; nativeCommandId?: string;
  }): Promise<{ messageId?: string; conversationId?: string; eventId?: string; duplicate?: boolean; error?: { code: string; message: string } }> {
    const fail = (code: string, message: string) => ({ error: { code, message } });
    if (isPersonalChatScopeId(input.conversationId) || isPendingChannelThread(input.conversationId))
      return fail('INVALID_DESTINATION', 'Use a real Teams chat, channel or channel-thread address.');
    const exact = this.opts.conversations.getEffective(input.conversationId);
    const scope = channelScopeId(input.conversationId, exact?.kind);
    const source = exact ?? (scope && isChannelThread(input.conversationId)
      ? this.opts.conversations.getEffective(scope) : null);
    if (!source || source.kind === 'unknown' || !source.serviceUrl.trim())
      return fail('UNKNOWN_DESTINATION', 'This bot has no observed delivery context for that destination.');
    if (source.enabled !== 1) return fail('CONVERSATION_DISABLED', 'The destination is disabled.');
    if (input.nativeCommandId) {
      return fail('INVALID_COMMAND_RECEIPT', 'No authenticated command belongs to this destination.');
    }
    const eventId = 'outbox.' + createHash('sha256').update(input.id).digest('hex');
    const previous = this.opts.events.get(eventId);
    if (previous) {
      const raw = JSON.parse(previous.rawJson);
      const saved = raw.operatorMessage;
      if (!saved || saved.id !== input.id || saved.conversationId !== input.conversationId
        || saved.botId !== input.botId || saved.text !== input.text
        || JSON.stringify(saved.card) !== JSON.stringify(input.card) || saved.nativeCommandId !== input.nativeCommandId)
        return fail('REQUEST_ID_CONFLICT', 'The request ID already belongs to different content or a different destination.');
      const sent = this.opts.botMessages.findLatestByRef(eventId);
      if (!sent && raw.delivery?.state === 'failed' && raw.delivery.code === 'MESSAGE_CHECK_REJECTED') {
        return { eventId, ...fail('MESSAGE_CHECK_REJECTED', 'This request was withheld by outbound review and was not sent.') };
      }
      return sent ? { eventId, messageId: sent.messageId, conversationId: sent.conversationId, duplicate: true }
        : fail('DELIVERY_UNCERTAIN', 'This request was already attempted. Inspect the source thread before retrying.');
    }
    const activity: Record<string, unknown> = input.card
      ? { type: 'message', attachments: [{ contentType: 'application/vnd.microsoft.card.adaptive', content: input.card }] }
      : { type: 'message', textFormat: 'markdown', text: input.text };
    if (input.botId) {
      if (!this.getTwinPeerNetworkEnabled()) return fail('PEER_DISABLED', 'Peer Network is disabled.');
      const directoryId = scope ?? this.peerDirectoryId(input.conversationId, exact);
      await this.refreshPeerMentionTargets(directoryId);
      const status = this.mentionTargetStatus.get(directoryId);
      if (status?.bots !== 'available') return fail('PEER_UNAVAILABLE', status?.error ?? 'Peer discovery is unavailable.');
      const peer = this.peerMentionTargets.get(directoryId)?.find(candidate => candidate.botId === input.botId);
      if (!peer || peer.botId === this.opts.botAppId) return fail('UNKNOWN_PEER', 'The target is not an eligible peer at this destination.');
      const name = peer.displayName.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');
      const mention = `<at>${name}</at>`;
      activity.text = `${mention}\n\n${input.text}`;
      activity.entities = [{ type: 'mention', text: mention, mentioned: { id: `28:${peer.botId}`, name: peer.displayName } }];
    }
    const pairError = this.peerV2.checkOutput(input.conversationId, activity);
    if (pairError) return fail('COLLABORATION_PEER_DENIED', pairError);
    if (this.opts.events.get(eventId))
      return fail('DELIVERY_UNCERTAIN', 'This request is already being sent. Inspect the source thread before retrying.');
    if (!this.opts.conversations.getEffective(input.conversationId)) {
      this.opts.conversations.upsertOnActivity({
        id: input.conversationId, kind: 'channel', serviceUrl: source.serviceUrl,
        tenantId: source.tenantId ?? undefined,
      });
    }
    const conv = this.opts.conversations.getEffective(input.conversationId)!;
    this.markCommittedMessage(activity, eventId);
    if (input.card && Buffer.byteLength(JSON.stringify(activity), 'utf8') > 24_000) {
      return fail('PROPOSAL_NOTICE_TOO_LARGE', 'The complete private card activity exceeds 24000 UTF-8 bytes. Use /memory to inspect the pending proposal.');
    }
    this.opts.events.append({
      id: eventId, conversationId: conv.id, source: 'bot', actorKind: 'bot',
      actorId: this.opts.botAppId, actorName: this.opts.mentionCompose?.displayName ?? 'Twin',
      kind: 'botPosted', text: input.text, raw: { operatorMessage: input },
    });
    const newPost = isChannelScopeId(input.conversationId, source.kind);
    if (input.card || input.nativeCommandId) {
      const review = { type: 'message', textFormat: 'markdown', text: input.card ? JSON.stringify(input.card) : input.text };
      if (!await this.reviewNativeText(this.deliveryConversation(conv), review, conv.id, 'send', undefined, undefined, eventId, undefined,
        { serializedCard: !!input.card, nativeCommandId: input.nativeCommandId })) {
        this.recordCandidateDelivery(eventId, { error: { code: 'MESSAGE_CHECK_REJECTED' } });
        return { eventId, ...fail('MESSAGE_CHECK_REJECTED', 'The proposal card was rejected by outbound review.') };
      }
    }
    // Human-authored console text has no business source. Cards/command results were checked above.
    const result = await this.sendViaRelay(conv, activity, eventId);
    if (input.card || input.nativeCommandId) this.recordCandidateDelivery(eventId, result);
    if (result.error) return { eventId, error: result.error };
    if (!result.messageId) return { eventId, ...fail('DELIVERY_UNCERTAIN', 'The transport returned no Teams message ID.') };
    let destination = conv.id;
    if (newPost) {
      destination = `${input.conversationId};messageid=${result.messageId}`;
      this.opts.conversations.upsertOnActivity({
        id: destination, kind: 'channel', serviceUrl: conv.serviceUrl, tenantId: conv.tenantId ?? undefined,
      });
      this.opts.events.reparent(eventId, destination);
    }
    this.opts.botMessages.record({
      messageId: result.messageId, conversationId: destination, replyEventId: eventId,
      text: input.text, ref: eventId,
    });
    olog.info('operator message sent', { eventId, conversationId: destination, targetBotId: input.botId, messageId: result.messageId });
    return { eventId, messageId: result.messageId, conversationId: destination, duplicate: false };
  }

  // Kept for the debug /api/twin/debug/send-raw endpoint.
  async debugSendRawActivity(input: {
    conversationId: string;
    activity: Record<string, unknown>;
    textPreview?: string;
  }): Promise<{ messageId?: string; error?: { code: string; message: string } }> {
    const conv = this.opts.conversations.get(input.conversationId);
    if (!conv) return { error: { code: 'UNKNOWN_CONVERSATION', message: `no conversation ${input.conversationId}` } };
    const eventRow = this.opts.events.append({
      conversationId: conv.id,
      source: 'bot',
      actorKind: 'bot',
      actorName: 'Twin',
      kind: 'botPosted',
      text: input.textPreview ?? `[raw activity type=${input.activity.type ?? '?'}]`,
      raw: { activity: input.activity, postedFrom: 'debugSendRawActivity' },
    });
    try { this.opts.onEventAppended?.(conv.id, eventRow); } catch { /* swallow */ }
    let res: { error?: { code: string; message: string }; messageId?: string };
    try {
      res = await this.output.sendActivity({
        conversationId: conv.id,
        serviceUrl: conv.serviceUrl,
        tenantId: conv.tenantId ?? undefined,
        conversationName: conv.displayName?.trim() || undefined,
        activity: input.activity,
      });
    } catch (err) {
      return { error: { code: 'RELAY_UNAVAILABLE', message: (err as Error).message } };
    }
    if (res.error) return { error: res.error };
    if (res.messageId) {
      try {
        this.opts.botMessages.record({
          messageId: res.messageId,
          conversationId: conv.id,
          replyEventId: eventRow.id,
          text: input.textPreview ?? '[raw activity]',
          ref: null,
        });
      } catch (err) { this.log(`[orchestrator] debugSendRaw record failed: ${(err as Error).message}`); }
    }
    return { messageId: res.messageId };
  }

}

/**
 * Render a thread's un-seen (observed, fed_to_model=0) messages as a compact
 * catch-up block for the model, oldest→newest. Prepended to the @mention turn so
 * the agent reads what was said in the thread while it wasn't addressed. Rows are
 * already capped (50 most-recent) by the caller; `total` lets us note older ones.
 */
/**
 * A brand-new bot can fail its first Teams sends with a Connector 401 while
 * Teams finishes propagating the new bot identity's authorization. Nothing on
 * the Twin side is broken — the identity provider hands out a token fine — so
 * explain it on the error itself instead of letting the user conclude the
 * install is bad and re-create the bot. Returns '' for every other failure.
 */
export function sendFailureHint(errMessage: string): string {
  const message = errMessage.toLowerCase();
  if (!message.includes('401') || !message.includes('authorization has been denied')) return '';
  return ' — This can happen with a newly created bot while Teams finishes propagating its authorization.'
    + ' No reinstall is needed; please retry later. It usually recovers within tens of minutes, occasionally longer.';
}

export function renderThreadBacklog(rows: EventRow[], total: number): string {
  const omitted = Math.max(0, total - rows.length);
  const lines: string[] = [];
  for (const r of rows) {
    if (r.kind !== 'message') continue;
    const text = (r.text ?? '').replace(/\s+/g, ' ').trim();
    if (!text) continue;
    const who = r.actorName || (r.actorKind === 'bot' ? 'Twin' : 'someone');
    const when = new Date(r.ts).toISOString().slice(11, 16); // HH:MM UTC
    lines.push(`[${when}] ${who}: ${text}`);
  }
  if (!lines.length) return '';
  const header =
    omitted > 0
      ? `Messages posted in this thread since you were last addressed (showing the latest ${lines.length}; ${omitted} older omitted), oldest first:`
      : `Messages posted in this thread since you were last addressed, oldest first:`;
  return `<<THREAD-CATCHUP>>\n${header}\n${lines.join('\n')}\n<</THREAD-CATCHUP>>`;
}

function deriveDisplayName(input: {
  kind: ConversationRow['kind'];
  conversationName?: string;
  actorName?: string;
  openingText?: string;
}): string | undefined {
  // Teams-supplied conversation.name wins when present — it's the actual
  // chat / channel name shown in the Teams UI.
  if (input.conversationName && input.conversationName.trim()) {
    return input.conversationName.trim();
  }
  // Teams personal sessions use the opening message as their topic. Retain the
  // person's name too so separate sessions remain identifiable in the console.
  if (input.kind === 'personal') {
    const person = input.actorName ? `${input.actorName} (1:1)` : 'Personal chat';
    const topic = threadTopicSnippet(input.openingText);
    return topic ? `${person} - ${topic}` : person;
  }
  // Group chat without a Teams-set name. Don't pick a random speaker as the
  // "name" — owner will rename it via the conv detail page if they care.
  if (input.kind === 'groupChat') return 'Group chat';
  if (input.kind === 'channel') return 'Channel';
  return input.actorName;
}
