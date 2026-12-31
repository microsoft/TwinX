// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// One ConversationWorker per Teams conversation.
//
// Owns a single long-lived `CopilotSession` from `@microsoft/copilot-sdk`. The
// session uses the shared headless CLI or an owned main-session TUI server.
// Configuration
// (model, system prompt, workspace, in-process tools, allow/deny lists)
// comes from the bound Agent row + sub-agent allowlist, assembled by the
// Orchestrator and passed in via `opts`.
//
// Differences from the previous claude-agent-sdk worker:
//   - No `PromptQueue` — sessions are objects, not iterators. Each user
//     turn is a fire-and-forget `session.send({prompt})`; native events
//     determine completion.
//   - In-process tools come in as a `Tool[]` (forwarded to
//     `CreateSessionOptions.tools`), not as an MCP server map.
//   - Text comes from consolidated `assistant.message` content; native
//     Autopilot also delivers native task_complete summaries at request completion.
//   - Interactive turns end at `assistant.idle`; native Autopilot waits for
//     native request stop (or accepted task completion plus `session.idle`).
//     System feedback has no user objective and ends at `session.idle`.
//   - Error notices preserve the original SDK/runtime error text.

import {
  type CopilotClient,
  type CopilotSession,
  type MessageOptions,
  type InfiniteSessionConfig,
  type MCPServerConfig,
  type CreateSessionOptions,
  type SandboxConfig,
  type SessionInferenceOptions,
  type SessionManagementCreateRequest,
  type SessionEvent,
  type SkillProvider,
  type ElicitationContext,
  type ElicitationHandlerResult,
  type Tool,
} from '@microsoft/copilot-sdk';
import {
  createManagedSafeApproveAllHandler,
  isManagedHumanApprovalRequired,
  isSandboxBypassRequest,
  type NativePermissionManager,
} from './native-permissions.js';
import {
  extractElicitationContextRequest,
  isUrlModeElicitation,
  type NativeElicitationManager,
} from './native-elicitations.js';
import {
  getCopilotClientPid,
  getCopilotModelCatalog,
  getOrCreateCopilotClient,
  getOwnedCopilotCliPids,
  hasLongContextTier,
  isClosedConnectionError,
  isDefinitelyUnsentConnectionError,
  isDisconnectedClientError,
  remapToUserError,
  toCopilotModelCatalog,
  withCopilotFusion,
  withCopilotSessionStore,
  type CopilotModelCatalogEntry,
} from './copilot-client.js';
import {
  isSelectableModel, modelReasoningEfforts, renderModelSummary, type ModelState,
} from './model-command.js';
import { repairSessionTranscript } from './sdk-transcript-repair.js';
import { observeNativeAgentTasks, type NativeAgentTask } from './native-agent-tasks.js';
import { resolveSessionSandbox, type ResolvedSandboxPolicy } from './sandbox.js';
import { ExternalToolGate, externalToolId, isHostBookkeepingTool, type ExternalToolChoice } from './external-tool-gate.js';
import { NATIVE_SCHEDULE_SCENARIO, NativeScheduleOrigins, type NativeScheduleOrigin, type NativeScheduleInputOrigin } from './native-schedule-origins.js';
import { isNativeSessionToolOverride, SESSION_MESSAGE_INPUT_SOURCE } from './native-session-message.js';
import { SDK_SNAPSHOT_EVENT_TYPES } from '../web/sdk-event-log.js';
import { isDefaultConfigDirectory, isSameConfigDirectory } from './session-store-migration.js';
import { getDiscoveredCliMcpServers } from './copilot-builtin-plugins.js';
import { GeminiToolTurnReplayTracker } from './gemini-tool-turn-replay.js';
import { parseAssistantMessages } from './response-envelope.js';
import { listInuseLocks, summarizeLocks, toLogShape } from './sdk-session-locks.js';
import { ReviewFault } from './review-errors.js';
import { mkdirSync } from 'node:fs';
import { getLogger, type Logger } from '../log.js';

interface TaskCompletion {
  eventId: string | null;
  text: string;
  usesMessageFallback?: boolean;
}

function extractTaskCompleteSummary(event: unknown): string | undefined {
  const summary = (event as { data?: { summary?: unknown } } | null | undefined)?.data?.summary;
  return typeof summary === 'string' && summary.trim() ? summary : undefined;
}

function isSuccessfulTopLevelTaskComplete(event: unknown): boolean {
  const value = event as {
    type?: unknown;
    agentId?: unknown;
    data?: { success?: unknown; outcome?: unknown };
  } | null | undefined;
  return value?.type === 'session.task_complete'
    && value.agentId == null
    && value.data?.success !== false
    && value.data?.outcome !== 'continue'
    && value.data?.outcome !== 'blocked';
}

function appendTaskCompletion(
  completions: TaskCompletion[],
  event: unknown,
  lastMessage: string,
): 'accepted' | 'duplicate' | 'ignored' {
  if (!isSuccessfulTopLevelTaskComplete(event)) return 'ignored';
  const id = (event as { id?: unknown }).id;
  const eventId = typeof id === 'string' && id ? id : null;
  if (eventId && completions.some((item) => item.eventId === eventId)) return 'duplicate';
  const summary = extractTaskCompleteSummary(event);
  completions.push({
    eventId,
    text: summary && summary.trim() ? summary : lastMessage,
    ...(!summary ? { usesMessageFallback: true } : {}),
  });
  return 'accepted';
}

function formatTaskCompletions(completions: readonly TaskCompletion[], lastMessage: string): string {
  if (completions.length === 0) return lastMessage;
  if (completions.length === 1) {
    return completions[0].usesMessageFallback ? lastMessage || completions[0].text : completions[0].text;
  }
  return [
    'Completion submissions in order. The last submission is final; earlier submissions provide context and may be superseded.',
    ...completions.map((item, index) => {
      const final = index === completions.length - 1;
      const text = final && item.usesMessageFallback ? lastMessage || item.text : item.text;
      return `## Completion ${index + 1} (${final ? 'final' : 'intermediate'})\n\n${text || '(empty result)'}`;
    }),
  ].join('\n\n');
}
import { createHash, randomUUID } from 'node:crypto';
import { AAD_OBJECT_ID_PATTERN, BOT_USER_ID_PATTERN } from '../repo/global-users.js';
import type { TurnCreditUsage } from '../repo/user-telemetry.js';
import { resolvedReviewSystemMessage, type ReviewSource } from './message-review.js';
import type { AgentMode, ReasoningEffortLevel, ContextTierLevel } from '../agent-files/index.js';
import {
  ConversationMessageDispatcher,
  type DispatchedMessage,
  type MessageAdmission,
} from './message-dispatcher.js';
import { canGuardedSteer } from './guarded-steering.js';
import { stripVTControlCharacters } from 'node:util';
import type { OutboundRetry, OutboundRetryCandidate } from './outbound-retry.js';
import { PEER_CREATION_FAILURE_SCENARIO } from './peer-v2.js';
import { teamsCommandHelp, type CommandReply } from '../teams-commands.js';
import {
  buildContextQuickActions,
  buildModelQuickActions,
  buildSessionQuickActions,
} from './command-cards.js';

/** Per-turn provenance handed back on `onReply` so the orchestrator can decide
 *  turn-source-dependent behavior (e.g. suppressing the visible `[silent…]`
 *  transcript marker for synthetic sub-agent / schedule turns). Optional and
 *  free-form so the worker stays decoupled from the orchestrator's types. */
export interface TurnMeta {
  /** ProvenanceSource of the originating turn: 'teams' | 'web-ui' | 'twin-subagent' | 'schedule' | … */
  source?: string;
  /** Concrete model reported for this assistant message, including Auto resolution. */
  outputModelId?: string;
  creditIdentityId?: string | null;
  scenario?: string;
  personalHandoffId?: string;
  subAgentId?: string;
  scheduleId?: string;
  /** Event id of the user/synthetic message that started this turn. Lets the
   *  orchestrator move the triggering message onto a brand-new channel thread
   *  when a root send is promoted, so the channel-root stays message-free. */
  originEventId?: string;
  /** Internal correlation key for one schedule occurrence that fires as a new
   *  channel post: every send of the occurrence lands in the post its FIRST
   *  send opened. Never leaves Twin — Teams only sees real conversation ids. */
  occurrenceId?: string;
  /** Stable AAD identity for the human who originated this turn. Kept in the
   *  serialized worker queue so in-process tools bind to the active turn, not
   *  a newer message waiting behind it. */
  actorAadId?: string;
  actorBotId?: string;
  actorBotOwnerOid?: string;
  /** Original actor source used only by the risk tool. */
  actorRiskSource?: 'teams' | 'bot';
  actorMri?: string;
  actorName?: string;
  receivedAtMs?: number;
  /** Original host-bound source used only to select the caller's execution policy. */
  executionSource?: string;
  /** Opt-in queue coalescing key (e.g. `schedule:<id>`) for unadmitted queued inputs. */
  coalesceKey?: string;
  /** A host session message targets this SDK lifetime, never a replacement. */
  sessionMessageTargetId?: string;
  /** True when this turn was drained from the durable working-hours queue. */
  workingHoursDrained?: boolean;
  /** Deterministic first-line arrival notice prepended to the first reply of a
   *  working-hours queued turn (#552). */
  workingHoursArrivalNotice?: string;
  /** Local credit payer AAD ID for a verified Owner-invited Peer reply (#613).
   *  Changes local billing attribution only — never actor identity or tools. */
  sponsoredPayerAadId?: string;
  /** Claimed local invitation ID auditing a sponsored Peer reply (#613). */
  sponsoredInvitationId?: string;
  /** Actual Peer sender identity (`bot:<appId>`) audited alongside sponsorship (#613). */
  sponsoredActualSenderId?: string;
}

export interface OutboundRetryContext {
  sessionId: string;
  sessionEpoch: number;
  generation: number;
}

export interface ReplyDelivery {
  captureResult?: boolean;
  provisional?: boolean;
  alreadyPosted?: boolean;
  /** Host-generated turn failure reported while no live business SDK session exists. */
  hostPreSessionFailure?: boolean;
}

export interface ReplyReceipt {
  posted: boolean;
  retract: () => Promise<void>;
}

/** Inline attachment forwarded to the Copilot SDK `session.send`. Matches the
 *  SDK's MessageOptions `file` variant — a local absolute path. Used to give the
 *  model an image (downloaded from Teams to a temp file) so it can actually see
 *  what the user sent. We use `file` (not the @experimental `blob`) because it's
 *  the stable SDK path and the CLI sniffs the file's mime to route images to the
 *  vision model. (#54) */
export interface TurnAttachment {
  type: 'file';
  /** Absolute path to a local file. */
  path: string;
  displayName?: string;
}

export const HIGH_CONTEXT_ERROR_TOKENS = 300_000;

const NON_MAIN_USAGE_INTERACTIONS = new Set([
  'conversation-subagent',
  'conversation-compaction',
  'conversation-background',
  'conversation-sampling',
]);

export interface TurnApiUsageSnapshot {
  finishReason?: string;
  inputTokens?: number;
  model?: string;
}

export interface SessionErrorRecoveryContext {
  model?: string;
  contextTier?: ContextTierLevel | null;
  providerErrorCode?: string;
  sawRequestTooLargeRetry?: boolean;
  streamingErrorRetries?: number;
  usesCustomProvider?: boolean;
  /** False for non-owner and shared conversations; suppresses Owner-only `/login` and Console restart hints. */
  ownerOnlyAudience?: boolean;
}

export interface CopilotAuthFailureInfo {
  kind: 'unauthenticated' | 'auth-error';
  raw: string;
  errorCode?: string;
  statusCode?: number;
  conversationId: string;
  ownerOnlyAudience: boolean;
  source?: string;
}

export const NON_OWNER_UNAVAILABLE_REPLY =
  'Sorry — this assistant is temporarily unavailable. Please try again later.';

const SAFE_MODEL_ID_RE = /^[A-Za-z0-9._:/-]+$/;
const REQUEST_TOO_LARGE_RE = /\b(?:HTTP\s+413|(?:Request\s+Entity|Payload|Content)\s+Too\s+Large)\b/i;
const MODEL_NOT_SUPPORTED_RE = /\b(?:requested\s+model\s+is\s+not\s+supported|model_not_supported)\b/i;
const HTTP_400_MODEL_NOT_SUPPORTED_RE = /\b(?:HTTP\s+)?400\b[^\r\n]{0,80}\b(?:requested\s+model\s+is\s+not\s+supported|model_not_supported)\b/i;
const UNAUTHENTICATED_SESSION_RE = /No GitHub OAuth token or Copilot HMAC key provided|\bThis session is not signed in\b|\bNot authenticated\.\s*Please authenticate first\b|^(?:Execution failed:\s*)?(?:Request\s+\S+\s+failed with message:\s*)?Not authenticated\.?$/i;
const ENTRA_AUTHORITY_ERROR_RE = /\bGitHub credential authority error:\s*Sign in to Microsoft Entra again\b/i;
const TOKEN_AUTH_FAILED_RE = /\bunauthorized:\s*token authentication failed\b/i;
const MODEL_CAPABILITIES_DISCOVERY_FAILED_RE = /\bUnable to discover model capabilities for\b/i;
const STREAM_TIMEOUT_RE = /\bNative model HTTP stream timed out\.?\s*$/i;
const MULTI_ATTEMPT_STREAM_CUTOFF_RE = /\bstopped after (?:[2-9]|[1-9]\d+) attempts\b[\s\S]*\bLast error:\s*Native model HTTP stream timed out\.?\s*$/i;
const RESTART_COPILOT_AUTH_HINT =
  '\n\nRecovery hint: The bot owner should wait until the bot is idle, then select **Restart Copilot** in the Twin Console. This interrupts active work across chats. If the error persists, send `/login` in the Owner 1:1 chat or run `node dist/index.js login --web-flow` from the `twin-main` directory.';

export function isCopilotUnauthenticatedError(
  rawMessage: string,
  errorCode?: string,
  usesCustomProvider = false,
): boolean {
  if (errorCode === 'no_account') return true;
  if (usesCustomProvider) return false;
  return UNAUTHENTICATED_SESSION_RE.test(rawMessage.trim());
}

export function isCopilotAuthFailure(
  rawMessage: string,
  errorCode?: string,
  statusCode?: number,
  usesCustomProvider = false,
): boolean {
  if (isCopilotUnauthenticatedError(rawMessage, errorCode, usesCustomProvider)) return true;
  if (usesCustomProvider) return false;
  if (ENTRA_AUTHORITY_ERROR_RE.test(rawMessage)) return true;
  if ((statusCode == null || statusCode === 401) && TOKEN_AUTH_FAILED_RE.test(rawMessage)) return true;
  return false;
}

function extractSdkErrorMetadata(error: unknown): {
  errorCode?: string;
  statusCode?: number;
  providerErrorCode?: string;
} {
  if (!error || typeof error !== 'object') return {};
  const data = (error as { data?: unknown }).data;
  if (!data || typeof data !== 'object') return {};
  const fields = data as { errorCode?: unknown; statusCode?: unknown; providerErrorCode?: unknown };
  return {
    ...(typeof fields.errorCode === 'string' ? { errorCode: fields.errorCode } : {}),
    ...(typeof fields.statusCode === 'number' && Number.isInteger(fields.statusCode) ? { statusCode: fields.statusCode } : {}),
    ...(typeof fields.providerErrorCode === 'string' ? { providerErrorCode: fields.providerErrorCode } : {}),
  };
}

function normalizeContextTier(value: unknown): ContextTierLevel | null | undefined {
  if (value === 'default' || value === 'long_context') return value;
  if (value === null) return null;
  return undefined;
}

/**
 * Append guidance for recognized session errors and retry patterns.
 * Otherwise keep the original SDK error unchanged.
 */
export function sessionErrorRecoveryHint(
  rawMessage: string,
  lastUsage: TurnApiUsageSnapshot | null | undefined,
  errorCode?: string,
  statusCode?: number,
  sessionContext?: SessionErrorRecoveryContext,
): string {
  const ownerOnlyAudience = sessionContext?.ownerOnlyAudience !== false;
  if (isCopilotUnauthenticatedError(rawMessage, errorCode, sessionContext?.usesCustomProvider)) {
    return ownerOnlyAudience
      ? '\n\nRecovery hint: Copilot CLI is not signed in. Send `/login` in your Owner 1:1 chat or run `twin login` on this machine.'
      : '';
  }
  if (ENTRA_AUTHORITY_ERROR_RE.test(rawMessage)) {
    return ownerOnlyAudience ? RESTART_COPILOT_AUTH_HINT : '';
  }
  if (!sessionContext?.usesCustomProvider
    && (statusCode == null || statusCode === 401)
    && TOKEN_AUTH_FAILED_RE.test(rawMessage)) {
    return ownerOnlyAudience ? RESTART_COPILOT_AUTH_HINT : '';
  }
  if (statusCode === 413 || (statusCode == null && REQUEST_TOO_LARGE_RE.test(rawMessage))) {
    return '\n\nRecovery hint: The model request payload was too large (HTTP 413). Retrying immediately in the current session may keep failing — try `/restart` to reload the session from disk and drop in-memory bloat, `/compact` to shrink context, or send smaller attachments.';
  }
  if (!sessionContext?.usesCustomProvider && MODEL_CAPABILITIES_DISCOVERY_FAILED_RE.test(rawMessage)) {
    return ownerOnlyAudience
      ? '\n\nRecovery hint: Copilot could not fetch model capabilities (this can happen after an expired CLI auth session or if the selected model is unavailable). Try `/model` to check available models, or as the bot owner wait until the bot is idle and select **Restart Copilot** in the Twin Console (this interrupts active work across chats). If the error persists, send `/login` in the Owner 1:1 chat or run `node dist/index.js login --web-flow` from the `twin-main` directory.'
      : '';
  }
  if (sessionContext?.sawRequestTooLargeRetry && (statusCode == null || statusCode >= 500)) {
    return '\n\nRecovery hint: This turn hit a `request_too_large` retry before failing. The bot owner can try `/restart` to reload this conversation from disk, `/compact` to shrink its context, or send smaller attachments.';
  }
  const streamingRetries = sessionContext?.streamingErrorRetries ?? 0;
  if ((statusCode == null || statusCode >= 500)
    && ((streamingRetries >= 2 && STREAM_TIMEOUT_RE.test(rawMessage))
      || (streamingRetries >= 1 && MULTI_ATTEMPT_STREAM_CUTOFF_RE.test(rawMessage)))) {
    return '\n\nRecovery hint: The model stream timed out after repeated retries. The bot owner can try `/restart` to reload this conversation from disk, `/compact` to shrink its context, or `/model` to switch models.';
  }
  if (sessionContext?.contextTier === 'long_context') {
    const is400ModelNotSupported = (statusCode === 400 && (
      MODEL_NOT_SUPPORTED_RE.test(rawMessage)
      || errorCode === 'model_not_supported'
      || sessionContext.providerErrorCode === 'model_not_supported'
    )) || (statusCode == null && HTTP_400_MODEL_NOT_SUPPORTED_RE.test(rawMessage));
    if (is400ModelNotSupported) {
      const safeModel = sessionContext.model && SAFE_MODEL_ID_RE.test(sessionContext.model)
        ? sessionContext.model : '';
      const modelContext = safeModel ? ` on \`${safeModel}\`` : '';
      const switchCmd = safeModel ? `/model ${safeModel} tier=default` : '/model tier=default';
      return `\n\nRecovery hint: This session is running with \`contextTier: long_context\`${modelContext}. If the Copilot API is rejecting the long-context tier, try \`${switchCmd}\` to switch this session to the default context tier, or set Context tier to \`default\` in Console Settings (Model & agent) for new sessions.`;
    }
  }
  if (!lastUsage || lastUsage.finishReason !== 'error') return '';
  if (typeof lastUsage.inputTokens !== 'number'
    || !Number.isFinite(lastUsage.inputTokens)
    || lastUsage.inputTokens < HIGH_CONTEXT_ERROR_TOKENS) return '';
  if (!/no response was returned/i.test(rawMessage)) return '';
  const approxK = Math.round(lastUsage.inputTokens / 1000);
  const model = lastUsage.model && SAFE_MODEL_ID_RE.test(lastUsage.model)
    ? ` on \`${lastUsage.model}\`` : '';
  return `\n\nRecovery hint: The last model call${model} ended with \`finishReason: error\` on a large context (~${approxK}K input tokens). Blindly retrying the same message may keep failing — try \`/compact\` to shrink context or \`/model\` to switch models.`;
}

interface ImmediateSendResult {
  ok: boolean;
  error?: Error;
}

interface CopilotSessionClient {
  createSession(config: CreateSessionOptions): Promise<CopilotSession>;
  resumeSession(sessionId: string, config?: CreateSessionOptions): Promise<CopilotSession>;
  rpc?: Pick<CopilotClient['rpc'], 'sessions'> & {
    sandbox?: Partial<Pick<CopilotClient['rpc']['sandbox'], 'getHostSupport'>>;
  };
  getAuthStatus?: CopilotClient['getAuthStatus'];
  deleteSession?: CopilotClient['deleteSession'];
}

export interface GuardedStopResult {
  active: boolean;
  stopped: boolean;
  abortIssued: boolean;
  abortCount: 0 | 1 | 2;
  canceledBufferedEventIds: string[];
  activeEventIdsScheduledForCancel: string[];
  ordinaryQueueDepth: number;
  error?: string;
}

const DEFAULT_OPENER_STALL_WARN_MS = 5 * 60_000;
const DEFAULT_CONTROL_RPC_TIMEOUT_MS = 10_000;
const DEFAULT_QUEUED_IMMEDIATE_IDLE_GRACE_MS = 5_000;
const PENDING_QUEUE_PROBE_TIMEOUT_MS = 2_000;
export const RPC_CONTROL_TIMEOUT_CODE = 'RPC_CONTROL_TIMEOUT';
export const SESSION_INIT_TIMEOUT_CODE = 'SESSION_INIT_TIMEOUT';
export const SESSION_INIT_TIMEOUT_MS = 60_000;
/**
 * Copilot CLI enforces a 60_000 ms per-MCP lifecycle negotiation timeout during
 * session open. Granting bounded extra margin once `createSession`/`resumeSession`
 * starts with enabled MCP servers lets CLI finish its 60s MCP timeout and
 * degrade by skipping the stalled server instead of Twin aborting the turn at
 * 60s right before CLI recovers.
 */
export const SESSION_INIT_MCP_DEGRADATION_MARGIN_MS = 30_000;

export const TOOL_ORIGIN_PAGE_SIZE = 128;
export const MAX_TOOL_ORIGIN_TAIL_PAGES = 16;
export const MAX_PRIMARY_BOUNDARY_PAGES = 16;

const NATIVE_SCHEDULE_ORIGIN_EVENT_TYPES: [string, ...string[]] = [
  'session.schedule_created',
  'session.schedule_cancelled',
];
const NATIVE_SCHEDULE_ORIGIN_EVENT_SET = new Set<string>(NATIVE_SCHEDULE_ORIGIN_EVENT_TYPES);
const TOOL_ORIGIN_TAIL_EVENT_TYPES: [string, ...string[]] = [
  'user.message',
  'assistant.turn_start',
  'assistant.message',
  'tool.execution_start',
  'tool.execution_complete',
  'subagent.started',
  'subagent.completed',
  'subagent.failed',
  'session.task_complete',
  'session.idle',
  'session.error',
  'session.shutdown',
];
const TOOL_ORIGIN_TAIL_EVENT_SET = new Set<string>(TOOL_ORIGIN_TAIL_EVENT_TYPES);
const TOOL_ORIGIN_ALL_EVENT_TYPES: [string, ...string[]] = [
  ...NATIVE_SCHEDULE_ORIGIN_EVENT_TYPES,
  ...TOOL_ORIGIN_TAIL_EVENT_TYPES,
];
const PRIMARY_RUN_BOUNDARY_EVENT_TYPES: [string, ...string[]] = [
  'user.message',
  'session.idle',
  'session.error',
  'session.shutdown',
];
interface ToolOriginRestoreStats {
  eventsRead: number;
  pagesRead: number;
  schedulePagesRead: number;
  tailPagesRead: number;
  strategy: 'fresh' | 'legacy-getEvents' | 'delegated-forward' | 'bounded-tail';
  truncated: boolean;
}

const INIT_TIMING_LOG_STAGES = new Set<string>([
  'transcript preparation',
  'resumeSession',
  'createSession',
  'caller origin history',
  'session policy',
]);

function isPrimaryIdleBoundary(event: SessionEvent): boolean {
  return !event.agentId && (
    event.type === 'session.idle'
    || event.type === 'session.error'
    || event.type === 'session.shutdown'
  );
}

function isPrimaryRunStart(event: SessionEvent): boolean {
  return event.type === 'user.message'
    && !event.agentId
    && !event.data.isAutopilotContinuation
    && !!event.data.messageId
    && (event.data.delivery === 'idle' || event.data.delivery === 'queued')
    && !event.data.source?.startsWith('skill-');
}

export function isRpcControlTimeoutError(error: unknown): boolean {
  return !!error && typeof error === 'object' && (error as { code?: unknown }).code === RPC_CONTROL_TIMEOUT_CODE;
}

export function isSessionInitTimeoutError(error: unknown): boolean {
  return !!error && typeof error === 'object' && (error as { code?: unknown }).code === SESSION_INIT_TIMEOUT_CODE;
}

class WorkerClosedBeforeSessionInitError extends Error {
  constructor() {
    super('worker closed before session initialization');
    this.name = 'WorkerClosedBeforeSessionInitError';
  }
}

export interface SessionInitTimeoutInfo {
  conversationId: string;
  stage: string;
  elapsedMs: number;
  timedOutAtMs: number;
  resumeSessionId: string | null;
}

type OpenerSendState = 'creating' | 'sending' | 'acknowledged' | 'rejected' | 'canceled';

interface OpenerSendLifecycle {
  state: OpenerSendState;
  promise: Promise<'acknowledged' | 'rejected' | 'canceled'>;
  resolve: (state: 'acknowledged' | 'rejected' | 'canceled') => void;
  messageId?: string;
  sessionId?: string;
  sessionEpoch?: number;
  acknowledgedAtMs?: number;
  consumedAtMs?: number;
  stallWarnedAtMs?: number;
}

export interface StalledTurnSnapshot {
  conversationId: string;
  generation: number;
  eventId: string | null;
  messageId: string;
  sessionId: string | null;
  sessionEpoch: number;
  acknowledgedAtMs: number;
  stalledForMs: number;
  queueDepth: number;
  lastSdkEventType: string | null;
  lastSdkEventAtMs: number | null;
}

type GuardedStopPhase =
  | 'creating'
  | 'first-abort'
  | 'awaiting-opener'
  | 'single-abort'
  | 'second-abort'
  | 'final-idle';

type GuardedAbortOutcome =
  | { kind: 'acknowledged' }
  | { kind: 'rejected'; error: unknown }
  | { kind: 'terminal'; error: Error };

interface DeferredSdkIdle {
  generation: number | undefined;
  aborted: boolean;
  successes: number;
  failures: number;
}

export interface ActiveTurnInterruptionSnapshot {
  active: boolean;
  native: boolean;
  generation: number | null;
  consumedEventIds: string[];
  visibleReplyCount: number;
  sessionId: string | null;
}

export interface BuiltinMcpFallbackInfo {
  serverId: string;
  reason: string;
  phase: 'session-open' | 'status-failed' | 'runtime-disconnected';
  retried?: boolean;
  sandbox?: {
    mcpSandboxed: boolean;
    allowOutbound?: boolean;
  };
}

export interface PreservedSessionModeOverride {
  agentMode: AgentMode;
  initialAgentMode?: AgentMode;
  modeBeforePlan?: 'interactive' | 'autopilot';
}

export interface WorkerOptions {
  outboundRetry?: OutboundRetry;
  managedCreation?: import('@microsoft/copilot-sdk').SessionManagementCreateHostRequest;
  onSessionReady?: (session: CopilotSession, workingDirectory: string, markReady?: () => void) => Promise<void>;
  /** True when the host manages native Peer 2.0 session messaging on this worker. */
  nativeSessionPeer?: boolean;
  captureRaiCreditIdentity?: () => boolean;
  conversationId: string;
  isOwnerPersonal?: boolean;
  isTestChat?: boolean;
  /** True only when replies in this conversation are private to the bot owner (Owner 1:1 / test chat). */
  isOwnerOnlyAudience?: boolean;
  /** Invoked when Copilot CLI surfaces an unauthenticated or credential-authority failure. */
  onCopilotAuthFailure?: (info: CopilotAuthFailureInfo) => void;
  nativePermissions?: NativePermissionManager;
  nativeElicitations?: NativeElicitationManager;
  ownerAadId?: string;
  canExecuteTools?: (caller: TurnMeta, tool?: string) => boolean;
  allCallersUnrestricted?: () => boolean;
  sameToolPermissions?: (original: TurnMeta | undefined, incoming: TurnMeta | undefined) => boolean;
  delegatedToolCaller?: () => TurnMeta | undefined;
  loadToolCaller?: (sessionId: string, messageId: string) => TurnMeta | undefined;
  saveToolCaller?: (sessionId: string, messageId: string, meta: TurnMeta) => void;
  saveNativeScheduleOrigin?: (sessionId: string, origin: NativeScheduleOrigin<TurnMeta>) => void;
  loadNativeScheduleCaller?: (sessionId: string, scheduleId: number, creationEventId: string) => TurnMeta | undefined;
  recordNativeScheduleInput?: (sessionId: string, event: Extract<SessionEvent, { type: 'user.message' }>,
    origin: NativeScheduleInputOrigin<TurnMeta>) => TurnMeta;
  /** Already-assembled prompt (persona + TWIN-CTX section + sub-agent registry). */
  systemPrompt: string;
  getSystemPrompt?: () => string;
  /** Optional hard-context fingerprint for mid-turn steering admission. When
   *  provided, only changes to this value defer steering during an active turn;
   *  soft changes in `getSystemPrompt` still refresh at the next turn boundary. */
  getHardSystemPrompt?: () => string;
  /** One snapshot on a newly created SDK session's first input; resuming history does not reload it. */
  getSessionContext?: () => string | Promise<string>;
  /** Current input snapshot; changed snapshots accompany ordinary and steering messages. */
  getInputContext?: () => string;
  prepareInput?: () => Promise<void> | undefined;
  disableNativeMemory?: boolean;
  /** Copilot model alias (e.g. 'claude-opus-4.8'). Optional — when undefined
   *  the CLI picks the default from ~/.copilot/settings.json. */
  model?: string;
  /** Working directory passed to the SDK as `workingDirectory`. */
  workspaceDir: string;
  /** Copilot custom agent discovered from the session's working directory. */
  agentName?: string;
  /** Channel-thread session selection: null inherits, '' explicitly deselects. */
  sessionAgentName?: string | null;
  /** In-process tools (sub-agent dispatch). Each item is a Copilot Tool. */
  tools?: Tool<any>[];
  getTools?: () => Tool<any>[];
  /** Awaited before the SDK session config is built, so tools that resolve
   *  asynchronously (owner tool providers) are present in getTools(). */
  prepareTools?: () => Promise<void>;
  /** Remove owner tool-provider tools from getTools(). Returns true when any
   *  were removed, so session creation is retried once without them. */
  dropProviderTools?: () => boolean;
  /** Restrict the model to this allowlist of tool names (built-in + custom). */
  availableTools?: string[];
  /** Remove these tools from the model's context entirely. */
  excludedTools?: string[];
  /** Native autopilot may emit assistant.idle before its continuation ends. */
  waitForSessionIdle?: boolean;
  /** Pick up project-scope .mcp.json / .vscode/mcp.json / skill dirs. */
  enableConfigDiscovery?: boolean;
  /** Explicit built-in, workspace and inherited MCP servers. */
  mcpServers?: Record<string, MCPServerConfig>;
  /** Built-in MCP server IDs injected by Twin (used for startup-failure fallback). */
  builtinMcpIds?: string[];
  prepareWorkiq?: () => Promise<void>;
  /** Backoff delay (ms) before bounded retry on transient WorkIQ `timeout_initialize` (default 2000). */
  workiqTimeoutRetryDelayMs?: number;
  /** Maximum wait (ms) for lazy Connector reconciliation before sending (default 60000). */
  workiqPreparationTimeoutMs?: number;
  /** Grace delay (ms) before treating a post-connect WorkIQ `os_connection_closed` drop as a runtime disconnect (default 10000). */
  workiqDisconnectGraceMs?: number;
  /** Invoked once per server when a built-in MCP server fails to start and falls back to disabled. */
  onBuiltinMcpFallback?: (info: BuiltinMcpFallbackInfo) => void;
  /** Invoked when a built-in MCP server connects in the active session (resets fallback notice dedupe). */
  onBuiltinMcpConnected?: (serverId: string) => void;
  /** Inherited profile disables, enforced by the SDK before servers start. */
  disabledMcpServers?: string[];
  /** Per-conversation GitHub Copilot Connectors override: null/omitted = default off across all conversations (including Owner 1:1); true = opt in; false = off. */
  copilotConnectorsEnabled?: boolean | null;
  /** Forwarded to CreateSessionOptions.skillDirectories (in addition to ambient). */
  skillDirectories?: string[];
  skillProvider?: SkillProvider;
  pluginDirectories?: string[];
  /** Forwarded to CreateSessionOptions.instructionDirectories (in addition to ambient). */
  instructionDirectories?: string[];
  /** Forwarded to CreateSessionOptions.disabledSkills. */
  disabledSkills?: string[];
  /** Forwarded to CreateSessionOptions.reasoningEffort. Model-dependent. */
  reasoningEffort?: ReasoningEffortLevel;
  /** Forwarded to CreateSessionOptions.contextTier. 'long_context' pins the 1M tier
   *  on tiered models (claude-opus-4.8); 'default' = 200k. Omit to keep SDK default. */
  contextTier?: ContextTierLevel;
  /** Model capability source for `/model`. Defaults to the shared Copilot
   *  catalog; injectable so tests do not need a live runtime. */
  listCopilotModels?: () => Promise<CopilotModelCatalogEntry[]>;
  /** Forwarded to CreateSessionOptions.infiniteSessions (auto-compaction). */
  infiniteSessions?: InfiniteSessionConfig;
  /** Forwarded to CreateSessionOptions.includeSubAgentStreamingEvents. */
  includeSubAgentStreamingEvents?: boolean;
  /** Forwarded to CreateSessionOptions.enableSessionTelemetry. */
  enableSessionTelemetry?: boolean;
  /** Forwarded to CreateSessionOptions.configDir (Copilot config/state dir). */
  configDir?: string;
  /** Built-in session-management tools hard-blocked via excludedTools + onPreToolUse. */
  blockedSessionTools?: readonly string[];
  /** On-demand legacy store migration invoked right before resuming a persisted session. */
  migrateLegacyConfigDir?: (sessionId: string) => Promise<string | undefined>;
  /** Forwarded to CreateSessionOptions.manageScheduleEnabled — exposes the CLI's
   *  native `manage_schedule` tool (self-scheduled reminders). On by default
   *  via the main-agent frontmatter (MainFmSchema default true). */
  manageScheduleEnabled?: boolean;
  /** Native interaction mode, applied on both headless and attended create/resume. */
  agentMode?: AgentMode;
  /** Runtime session mode override carried across an idle worker refresh (e.g. after 1:1 setup Apply). */
  preservedAgentModeOverride?: PreservedSessionModeOverride;
  /** Copilot SDK native OS-level command & MCP sandbox policy applied on create/resume. */
  sandbox?: ResolvedSandboxPolicy;
  /** Collaboration children retain the permission policy inherited from their parent. */
  preserveNativePermissions?: boolean;
  /** Resume an existing Copilot session id when set. */
  resumeSessionId?: string;
  preserveSdkModel?: boolean;
  onNativeModelSelected?: () => void;
  clock?: () => number;
  setTimer?: (
    callback: () => void,
    delayMs: number,
  ) => ReturnType<typeof setTimeout>;
  clearTimer?: (timer: ReturnType<typeof setTimeout>) => void;
  /** Threshold (ms) after opener ACK without opener consumption before emitting
   *  a read-only stall warning. Defaults to 5 minutes. */
  openerStallWarnMs?: number;
  /** Bound (ms) on holding an early non-aborted idle while ACKed immediate
   *  messages await CLI `user.message` delivery. Defaults to 5 seconds. */
  queuedImmediateIdleGraceMs?: number;
  /** Bound (ms) on control RPCs (`session.abort`, `session.disconnect`, and
   *  runtime-restart teardown waits). Defaults to 10 seconds. */
  controlRpcTimeoutMs?: number;
  /** Read-only notification emitted once per stalled generation when an
   *  acknowledged opener remains unconsumed past `openerStallWarnMs`. */
  onTurnStallWarning?: (snapshot: StalledTurnSnapshot) => void;
  /** Best-effort hook run right before opening a new/resumed headless SDK
   *  session (e.g., proactive safe idle-worker eviction). Never fatal. */
  beforeSessionInit?: () => Promise<void>;
  /** Read-only notification emitted when session initialization exceeds its
   *  60-second deadline (e.g., for cross-worker createSession timeout wedge detection). */
  onSessionInitTimeout?: (info: SessionInitTimeoutInfo) => void;
  /** Read-only notification emitted when session initialization opens a usable
   *  SDK session, allowing orchestrators to clear consecutive timeout state. */
  onSessionInitSuccess?: (info: {
    conversationId: string;
    stage: 'createSession' | 'resumeSession';
    sessionId: string;
  }) => void;
  /** Test seam for supplying a controlled SDK session. */
  sessionFactory?: () => Promise<CopilotSession>;
  /** Test seam for exercising the production create/resume decision. */
  clientFactory?: () => Promise<CopilotSessionClient>;
  /** Use the same XML contract for completion deduplication and delivery. */
  getMessageEditingEnabled?: () => boolean;
  /** Wired by orchestrator: post agent's reply text to Teams via relay. The
   *  optional `meta` carries the in-flight turn's provenance so the handler
   *  can vary behavior by turn source. */
  onReply: (
    text: string,
    meta?: TurnMeta,
    delivery?: ReplyDelivery,
  ) => Promise<void | ReplyReceipt>;
  /** Wired by orchestrator: persists the Copilot session id once known. */
  onSessionId: (sessionId: string) => void;
  /** Wired by orchestrator: usage accounting per turn (summed across all
   *  `assistant.usage` events emitted between main-agent idle events). */
  onTurnUsage?: (delta: { input: number; output: number; messages: number; costUsd?: number }) => void;
  onTurnCredits?: (usage: TurnCreditUsage) => void;
  checkCreditAdmission?: (identityId: string | null) => void;
  /** Wired by orchestrator: resolve every event id consumed by the Copilot turn. */
  onTurnComplete?: (consumedEventIds: string[], boundary?: { sessionId: string; eventId: string; event?: SessionEvent }) => void;
  onMessagesCanceled?: (eventIds: string[]) => void;
  onTurnCanceled?: (eventIds: string[]) => void;
  /** Fired when an opener or immediate message is admitted to the SDK turn. */
  onDelivered?: (eventId: string, meta?: TurnMeta) => void;
  /** Durable admission fence invoked synchronously right before every SDK
   *  `session.send()`. Throwing aborts submission before the SDK sees the input. */
  beforeSdkSubmit?: (eventIds: string[], sessionId: string, requiredIds?: string[]) => void;
  /** Re-check working hours right before SDK submission (`openTurn` and
   *  steering). Returns true when the turn was durably deferred to the
   *  working-hours queue and must NOT be submitted to the SDK. */
  shouldDeferForWorkingHours?: (turn: { eventId?: string; text: string; meta?: TurnMeta; attachments?: TurnAttachment[] }) => boolean;
  /** Fired when a queued coalescable input is superseded by a newer queued successor. */
  onMessageSuperseded?: (supersededEventId: string, replacementEventId: string, meta?: TurnMeta) => void;
  onSdkInputAcknowledged?: (eventId: string, sessionId: string, messageId: string) => void;
  onSdkInputBatchAcknowledged?: (eventIds: string[], sessionId: string, messageId: string) => void;
  /** Fired when an opener/immediate send fails. Failed immediate messages are
   *  never silently requeued into a later turn. */
  onMessageFailed?: (eventId: string, error: Error, meta?: TurnMeta) => void;
  /** Wired by orchestrator: fires when a twin-initiated turn STARTS draining
   *  (the user message is about to be sent to the model). Carries the turn's
   *  provenance so the orchestrator can, e.g., start a Teams typing pulse only
   *  for real Teams turns. */
  onTurnStart?: (meta?: TurnMeta) => void;
  /** Wired by orchestrator: fires when a twin-initiated turn boundary lands
   *  (assistant.idle / error / send failure). Paired with onTurnStart so the
   *  orchestrator can stop a typing pulse. NOT fired for spontaneous
   *  (non-twin) turn boundaries. `aborted` is true only when the boundary was
   *  a user/system abort (`assistant.idle {aborted:true}`) — error and
   *  send-failure boundaries report `aborted=false`. */
  onTurnEnd?: (meta?: TurnMeta, aborted?: boolean) => void | Promise<void>;
  /** Wired by orchestrator: every raw SDK event (for SSE debug stream). */
  onSdkMessage?: (event: SessionEvent, sessionId: string) => void;
  onNativeAgentTasks?: (tasks: NativeAgentTask[]) => void;
  shouldTrackNativeAgentTasks?: () => boolean;
  /** Root SDK events ordered within their active turn, after start and before finalization. */
  onTurnEvent?: (event: SessionEvent, meta?: TurnMeta) => void;
  onSessionNotification?: (event: SessionEvent) => Promise<void>;
  onDiagnosticTask?: (callId: string) => () => void;
  onDiagnosticAccepted?: (callId: string, sessionId: string) => void;
  onDiagnosticCompleted?: (callId: string) => void;
  onDiagnosticResult?: (result: {
    callId: string; sessionId: string; status: 'completed' | 'failed' | 'cancelled';
    report?: string; error?: string;
  }) => Promise<void>;
  /** Wired by orchestrator: applied to the in-memory snapshot ONLY (no
   *  JSONL write, no SSE publish). Used to backfill `session.getMessages()`
   *  history after we attach the live `on()` handler — the SDK has events
   *  that fired during `createSession` before our subscriber was wired
   *  up. Without this, the SDK debug panel renders an empty context bar
   *  on warm sessions. */
  onSdkBackfill?: (events: SessionEvent[]) => void;
  log?: (line: string) => void;
}

export class ConversationWorker {
  private completedTurnBoundary?: { sessionId: string; eventId: string; event?: SessionEvent };
  private readonly diagnosticTasks = new Map<string, { accepted: boolean; finished: boolean; delivering?: boolean }>();
  private lastActivityAt = 0;
  private currentTurnStartedAtMs: number | null = null;
  private hasPersistedSession = false;
  private initialAgentMode?: AgentMode;
  private readonly toolGate?: ExternalToolGate<TurnMeta>;
  private readonly callOrigins?: ExternalToolGate<TurnMeta>;
  private readonly nativeSchedules?: NativeScheduleOrigins<TurnMeta>;
  private toolOriginSession?: Readonly<{ sessionId: string }>;
  /** Narrow origin lookup for an active Copilot CLI native schedule tick
   *  (`NATIVE_SCHEDULE_SCENARIO`), populated from `toolGate.inputCaller` on
   *  `user.message` (`source: schedule-<id>`) and cleared on turn/session end.
   *  Not a dispatcher opener or general terminal identity. */
  private activeNativeScheduleCaller?: TurnMeta;
  private sessionEpoch = 0;
  private elicitationEpoch = 0;

  private advanceSessionEpoch(): void {
    this.sessionEpoch++;
    this.elicitationEpoch = this.opts.nativeElicitations?.allocateEpoch() ?? this.sessionEpoch;
  }
  private sourceClient?: CopilotSessionClient;
  private sourceSystemEvent?: {
    session: CopilotSession; event: Extract<SessionEvent, { type: 'system.message' }>;
  };
  private sourceConfig?: CreateSessionOptions;
  private activeModel?: string;
  private activeContextTier?: ContextTierLevel | null;
  private liveSessionEffort?: string | null;
  private liveSessionTier?: ContextTierLevel | null;
  private session: CopilotSession | null = null;
  private sessionReady = false;
  private sessionWorkingDirectory?: string;
  private superSourceAttached = false;
  private pendingSuperTurn = false;
  private sideQuestion: Promise<CommandReply> | null = null;
  private modeBeforePlan?: 'interactive' | 'autopilot';
  private contextSessionId: string | undefined;
  private newContextSessionId: string | undefined;
  private inputContextSnapshot: string | undefined;
  private inputContextSequence = 0;
  private inputContextAcknowledged = 0;
  private inputContextPending = 0;
  private inputContextEpoch = 0;
  private submittedToolNames: string[] = [];

  /** Read live metadata without resuming, initializing or replacing the session. */
  async toolInventory() {
    const session = this.session;
    if (!session) throw new Error('No live SDK session for tool inspection.');
    const metadata = await session.rpc.tools.getCurrentMetadata();
    if (this.session !== session) throw new Error('SDK session changed during tool inspection.');
    const runtime = metadata.tools?.map(tool => tool.name).sort() ?? null;
    const expected = [...this.submittedToolNames];
    return {
      sessionId: session.sessionId, submitted: expected, runtime,
      missing: runtime === null ? null : expected.filter(name => !runtime.includes(name)),
    };
  }

  /** Fixed read-only probe; never exposes arbitrary tool execution. */
  async probePeerDirectory(): Promise<unknown> {
    const session = this.session;
    if (!session) throw new Error('No live SDK session for Peer inspection.');
    const result = await session.rpc.tools.execute({ name: 'peer_network', arguments: { action: 'list' } });
    if (this.session !== session) throw new Error('SDK session changed during Peer inspection.');
    return result;
  }

  hasActiveDiagnosticTask(callId: string): boolean {
    return !this.done && this.diagnosticTasks.has(callId);
  }

  async runNativeDiagnosis(prompt: string, authorize?: () => void, parentToolCallId?: string): Promise<string> {
    const session = this.session;
    if (!session) throw new Error('No live SDK session for diagnosis.');
    const metadata = await session.rpc.tools.getCurrentMetadata();
    if (this.done || this.session !== session) throw new Error('SDK session changed before diagnosis.');
    if (!metadata.tools?.some(tool => tool.name === 'task')) {
      throw new Error('The native Copilot task tool is unavailable in this session.');
    }
    authorize?.();
    const callId = `diagnose-${randomUUID()}`;
    let releaseTracking: (() => void) | undefined;
    let finishDerivedCall: ((succeeded: boolean) => void) | undefined;
    let agentId: string | undefined;
    let unsubscribe: (() => void) | undefined;
    try {
      unsubscribe = session.on('subagent.started', event => {
        if (event.data.toolCallId === callId) agentId = event.agentId;
      });
      releaseTracking = this.opts.onDiagnosticTask?.(callId);
      this.diagnosticTasks.set(callId, { accepted: false, finished: false });
      finishDerivedCall = this.toolGate?.registerDerivedCall(callId, 'task', {
        toolCallId: parentToolCallId ?? '',
        expectedTool: 'custom:twin_diagnose',
      });
      const result = await session.rpc.tools.execute({
        name: 'task', toolCallId: callId,
        arguments: { description: 'Diagnose the Twin issue', name: 'twin-diagnose',
          agent_type: 'general-purpose', mode: 'background', prompt },
      });
      if (this.done || this.session !== session) throw new Error('SDK session changed during diagnosis startup.');
      authorize?.();
      if (typeof result !== 'string' && result.resultType !== 'success') {
        throw new Error(`Native diagnosis failed: ${result.error ?? result.textResultForLlm}`);
      }
      const receipt = typeof result === 'string' ? result : result.textResultForLlm;
      if (!receipt.trim()) throw new Error('Native diagnosis returned no background-task receipt.');
      const task = this.diagnosticTasks.get(callId);
      if (task) {
        task.accepted = true;
        this.opts.onDiagnosticAccepted?.(callId, session.sessionId);
      }
      finishDerivedCall?.(true);
      finishDerivedCall = undefined;
      return receipt;
    } catch (error) {
      finishDerivedCall?.(false);
      finishDerivedCall = undefined;
      this.diagnosticTasks.delete(callId);
      if (agentId) {
        try {
          const result = await session.rpc.tasks.cancel({ id: agentId });
          if (!result.cancelled) throw new Error('Native diagnosis cancellation was not confirmed.');
        } catch (cancellationError) {
          throw new AggregateError([error, cancellationError], 'Diagnosis startup failed and cancellation could not be confirmed.');
        }

      }
      throw error;
    } finally {
      unsubscribe?.();
      releaseTracking?.();
    }
  }
  private async forwardDiagnosticResults(): Promise<void> {
    const session = this.session;
    if (this.done || !session || !this.usesNativeAutopilot() || !this.opts.onDiagnosticResult
      || ![...this.diagnosticTasks.values()].some(task => task.accepted && task.finished)) return;
    const { tasks } = await session.rpc.tasks.list();
    if (this.done || this.session !== session) return;
    for (const task of tasks) {
      if (task.type !== 'agent' || task.status === 'running') continue;
      const pending = this.diagnosticTasks.get(task.toolCallId);
      if (!pending?.accepted || !pending.finished || pending.delivering) continue;
      pending.delivering = true;
      try {
        const report = task.result ?? task.latestResponse;
        const status = task.status === 'cancelled' ? 'cancelled'
          : task.status === 'failed' || !report?.trim() ? 'failed' : 'completed';
        this.flog.info('diagnosis native result ready', { callId: task.toolCallId,
          sessionId: session.sessionId, status, reportCharacters: report?.length ?? 0 });
        await this.opts.onDiagnosticResult({
          callId: task.toolCallId, sessionId: session.sessionId, status,
          ...(status === 'completed' ? { report } : { error: task.error ?? 'The native diagnosis returned no completed report.' }),
        });
      } finally {
        this.diagnosticTasks.delete(task.toolCallId);
      }
    }
  }

  /** Promise that resolves to the (just-created or resumed) session. We
   *  await this on every pushUserTurn so concurrent pushes serialize on
   *  session creation. */
  private sessionPromise: Promise<CopilotSession> | null = null;
  private sessionInitialization: Promise<CopilotSession> | null = null;
  private pendingLateSessionCleanup: Promise<void> | null = null;
  private shutdownHasNonTolerableError = false;
  private shutdownTolerableForRestart = false;
  private initializationError: Error | null = null;
  private interruptedSessionId?: string;
  private initializingSession = false;
  private runtimeStateVersion = 0;
  private taskCompletions: TaskCompletion[] = [];
  private readonly handledCompletions = new WeakSet<TaskCompletion>();
  private readonly completionEchoes = new Set<string>();
  private readonly geminiToolTurnReplay = new GeminiToolTurnReplayTracker();
  private lastAssistantReplyKey?: string;
  private taskCompletionMeta: TurnMeta | undefined;
  private lastAssistantMessage = '';
  private turnEmittedAssistantEnvelope = false;
  private sameStepTaskCompleteEnvelope = false;
  private retryCompletionHandled?: string;
  private reviewTurn?: {
    id: string; controller: AbortController; events?: SessionEvent[]; sourcePrefix?: string;
  };
  private completionModelId: string | undefined;
  private readonly activeRequestIds = new Set<string>();
  private unsubscribe: (() => void) | null = null;
  private done = false;
  /** Per-turn counter — incremented on every assistant text flush. */
  private textBlocksThisTurn = 0;
  /** Per-turn usage accumulators. `assistant.usage` is emitted once per
   *  API call (the agent loop may make multiple calls per turn) — we sum
   *  and flush when the main agent goes idle. */
  private turnInputTokens = 0;
  private turnOutputTokens = 0;
  private turnCostUsd = 0;
  private turnUsageSeen = false;
  private turnRecovery: {
    turnId?: string;
    lastUsage?: TurnApiUsageSnapshot;
    sawRequestTooLargeRetry?: boolean;
    streamingErrorRetries?: number;
  } = {};
  private turnTelemetry: {
    turnId: string; startedAt: number; identityId: string;
    actualSenderId?: string; invitationId?: string;
    creditNano: number; complete: boolean; seen: boolean; idle: boolean;
  } | null = null;
  private readonly dispatcher: ConversationMessageDispatcher<TurnMeta, TurnAttachment>;
  /** SDK immediate-send acknowledgements for the active generation. Kept in
   * the worker because they arbitrate the main-agent idle boundary. */
  private readonly immediateSendPromises = new Set<Promise<ImmediateSendResult>>();
  private readonly immediateSendMeta = new Map<
    Promise<ImmediateSendResult>,
    {
      turn: DispatchedMessage<TurnMeta, TurnAttachment>;
      generation: number | undefined;
      profile: 'open' | 'guarded';
    }
  >();
  private deferredIdle: DeferredSdkIdle | null = null;
  /** Read-only observation of Copilot CLI native activity (background shell/
   *  subagent continuations, native schedules, cross-session messages, attended
   *  terminal input). Native turns are Copilot CLI internal behavior — Twin
   *  does NOT manage or synthesize them inside `ConversationMessageDispatcher`;
   *  it only observes busy state for eviction/restart/FIFO gating, forwards
   *  events/replies, and tracks any Twin messages steered into that busy CLI. */
  private sdkTurnInFlight = false;
  private nativeSdkTurnInFlight = false;
  private syncTurnStartSeq = 0;
  private ignoreTrailingSystemSessionIdleForSession: CopilotSession | null = null;
  private nativeTurnStarted = false;
  private nativeSteeredEventIds: string[] = [];
  private nativeGuardedStop = false;
  private managedEventTail: Promise<void> = Promise.resolve();
  private managedEventsPending = 0;
  private terminalEventsPending = 0;
  /** Once the SDK emits assistant.idle, a later session.idle may belong to an
   *  earlier turn whose background work outlived the main agent. */
  private assistantIdleObserved = false;
  /** Assistant/error reply callbacks can outlive the SDK's assistant.idle event
   *  because the SDK bridge dispatches events independently. Keep maintenance
   *  blocked until all orchestrator/relay delivery work has actually settled. */
  private replyCallbacksInFlight = new Set<Promise<void>>();
  private readonly fusionReplies = new Map<string, {
    fusionId: string; phaseId?: string; messageId: string; text: string;
    receipt: Promise<void | ReplyReceipt>;
  }>();
  /** Session boundaries are not complete until reply delivery and the
   * orchestrator's turn-end work (held monologue promotion/sweep) settle. */
  private finishingTurn: Promise<void> | null = null;
  /** One-shot teardown promise for lifecycle operations that must await the
   * listener, reply drain, abort, and disconnect. */
  private shutdownPromise: Promise<void> | null = null;
  private readonly openerSendLifecycle = new Map<number, OpenerSendLifecycle>();
  private readonly observedUserMessageIds = new Set<string>();
  private readonly pendingImmediateDeliveries = new Map<string, { generation: number | undefined; eventId?: string }>();
  private observedSessionDeliverySignals = false;
  private deferredImmediateDeliveryIdle: {
    generation: number | undefined;
    aborted: boolean;
    session: CopilotSession;
    timer: ReturnType<typeof setTimeout>;
  } | null = null;
  private readonly pendingQueueProbeCancels = new Set<() => void>();
  private readonly fallbackDisabledBuiltinMcp = new Set<string>();
  private readonly reportedMcpFallbacks = new Set<string>();
  private connectorsEligible = false;
  private connectorsPreparationCancelled = false;
  private workiqSuppressionUnconfirmed = false;
  private connectorsPreparation?: Promise<void>;
  private workiqTimeoutRetryAttempted = false;
  private workiqTimeoutRetryInFlight = false;
  private workiqTimeoutRetryTimer: ReturnType<typeof setTimeout> | null = null;
  private workiqConnectedInSession = false;
  private workiqSessionShuttingDown = false;
  private workiqDisconnectTimer: ReturnType<typeof setTimeout> | null = null;
  private eventBridgeAttached = false;
  private earlyBuiltinMcpEvents: Array<{ epoch: number; event: SessionEvent }> = [];
  private resolvedSandbox: SandboxConfig | undefined;
  private lastSdkEventType: string | null = null;
  private lastSdkEventAtMs: number | null = null;
  private guardedStopGeneration: number | null = null;
  private guardedStopPhase: GuardedStopPhase | null = null;
  private deferredGuardedStopIdle: { generation: number; aborted: boolean } | null = null;
  private guardedStopInFlight: {
    generation: number;
    promise: Promise<GuardedStopResult>;
  } | null = null;
  private guardedStopTerminal: {
    generation: number;
    error: Error | null;
    completion: Promise<void> | null;
    promise: Promise<Error>;
    resolve: (error: Error) => void;
  } | null = null;
  private guardedStopCutoff: {
    generation: number;
    receivedAtMs: number;
    opener: {
      aadId?: string;
      mri?: string;
      source?: string;
      sponsored?: boolean;
    };
  } | null = null;

  /** Whether this worker currently has a turn open (send in flight, no idle
   *  seen yet). The strongest "a turn is actively running" signal for the
   *  workload/idle-restart gate — set for EVERY turn kind (teams, web-ui,
   *  test-chat, synthetic), unlike the Teams-only typing pulse. */
  isTurnInFlight(): boolean {
    return this.dispatcher.isActive()
      || this.nativeSdkTurnInFlight || this.sdkTurnInFlight
      || this.managedEventsPending > 0 || this.finishingTurn !== null;
  }

  /** Pure read-only stall snapshot for an acknowledged opener that has not been
   *  consumed (`user.message`) past `openerStallWarnMs`. Never interrupts turns
   *  or mutates session state. */
  stalledTurnSnapshot(now = this.now()): StalledTurnSnapshot | null {
    if (this.done || !this.dispatcher.isActive() || this.dispatcher.isFinishing()) {
      return null;
    }
    const generation = this.dispatcher.currentGeneration();
    if (generation === undefined) return null;
    const opener = this.openerSendLifecycle.get(generation);
    if (!opener || opener.state !== 'acknowledged' || !opener.messageId || opener.acknowledgedAtMs === undefined) {
      return null;
    }
    if (opener.consumedAtMs !== undefined) return null;
    const threshold = this.opts.openerStallWarnMs ?? DEFAULT_OPENER_STALL_WARN_MS;
    if (!Number.isFinite(threshold) || threshold <= 0) return null;
    const stalledForMs = Math.max(0, now - opener.acknowledgedAtMs);
    if (stalledForMs < threshold) return null;
    return {
      conversationId: this.opts.conversationId,
      generation,
      eventId: this.dispatcher.currentItem()?.eventId ?? null,
      messageId: opener.messageId,
      sessionId: opener.sessionId ?? this.session?.sessionId ?? null,
      sessionEpoch: opener.sessionEpoch ?? this.sessionEpoch,
      acknowledgedAtMs: opener.acknowledgedAtMs,
      stalledForMs,
      queueDepth: this.dispatcher.queueDepth(),
      lastSdkEventType: this.lastSdkEventType,
      lastSdkEventAtMs: this.lastSdkEventAtMs,
    };
  }

  /** Read-only snapshot of an unfinished active turn before teardown clears
   *  in-memory dispatcher and SDK flags. Turns already in finalization are not
   *  reported as interrupted because shutdownAndWait drains them first. */
  activeTurnSnapshot(): ActiveTurnInterruptionSnapshot {
    const dispatcherActive = this.dispatcher.isActive() && !this.dispatcher.isFinishing();
    const sdkActive = (this.nativeSdkTurnInFlight || this.sdkTurnInFlight) && !this.finishingTurn;
    const active = dispatcherActive || sdkActive;
    const native = active && !dispatcherActive;
    return {
      active,
      native,
      generation: dispatcherActive ? (this.dispatcher.currentGeneration() ?? null) : null,
      consumedEventIds: dispatcherActive
        ? this.dispatcher.currentConsumedEventIds()
        : [...this.nativeSteeredEventIds],
      visibleReplyCount: this.textBlocksThisTurn,
      sessionId: this.currentSessionId() ?? null,
    };
  }

  /** Read-only preview of the currently active turn's message and caller metadata (for daemon/Console status). */
  currentTurnPreview(): {
    message: string | null;
    actorName: string | null;
    source: string | null;
    startedAt: number | null;
  } {
    const item = this.dispatcher.currentItem();
    if (!item) {
      return { message: null, actorName: null, source: null, startedAt: null };
    }
    const raw = typeof item.text === 'string' ? item.text : '';
    const cleaned = raw
      .replace(/<memory>[\s\S]*?<\/memory>/gi, '')
      .replace(/<wiki>[\s\S]*?<\/wiki>/gi, '')
      .replace(/<<TWIN-CTX[\s\S]*?TWIN-CTX>>/g, '')
      .replace(/<at>([^:<]+)(?::[^<]*)?<\/at>/g, '@$1')
      .replace(/\s+/g, ' ')
      .trim();
    const message = cleaned ? (cleaned.length > 240 ? `${cleaned.slice(0, 239)}…` : cleaned) : null;
    const meta = item.meta as { actorName?: unknown; source?: unknown } | undefined;
    const actorName = typeof meta?.actorName === 'string' && meta.actorName.trim() ? meta.actorName.trim() : null;
    const source = typeof meta?.source === 'string' && meta.source.trim() ? meta.source.trim() : null;
    const startedAt = this.currentTurnStartedAtMs;
    return { message, actorName, source, startedAt };
  }

  /** Authoritative maintenance gate: no queued/Twin turn, no spontaneous SDK
   *  activity, and no teardown in progress. */
  isBusy(): boolean {
    return this.done
      || this.isTurnInFlight()
      || this.sdkTurnInFlight
      || this.replyCallbacksInFlight.size > 0
      || this.finishingTurn !== null
      || this.dispatcher.queueDepth() > 0
      || this.sessionInitialization !== null
      || this.pendingLateSessionCleanup !== null
      || this.shutdownPromise !== null;
  }

  /** Whether an SDK session initialization (or late cleanup after a timed-out
   *  shutdown wait) has not yet settled on the live CLI. */
  hasPendingSessionInitialization(): boolean {
    return this.sessionInitialization !== null || this.pendingLateSessionCleanup !== null;
  }

  /** Whether session initialization failed or timed out while its underlying
   *  SDK operation is still unsettled and isolated. */
  hasIsolatedSessionInitialization(): boolean {
    return this.hasPendingSessionInitialization() && this.initializationError !== null;
  }

  /** Wait until any currently-tracked session initialization and late-session
   *  cleanup promises have settled (each promise awaited at most once so a
   *  permanently retained failed initialization never loops). Never throws. */
  async waitForPendingSessionInitialization(): Promise<void> {
    const seen = new Set<Promise<unknown>>();
    while (true) {
      const pending =
        (this.sessionInitialization && !seen.has(this.sessionInitialization) ? this.sessionInitialization : null)
        ?? (this.pendingLateSessionCleanup && !seen.has(this.pendingLateSessionCleanup) ? this.pendingLateSessionCleanup : null);
      if (!pending) return;
      seen.add(pending);
      await pending.catch(() => undefined);
    }
  }

  lastActivityTimestamp(): number {
    return this.lastActivityAt;
  }

  private expectedNativeAgentMode(): 'interactive' | 'autopilot' | 'plan' | undefined {
    if (!this.initialAgentMode) return undefined;
    const configuredMode = this.initialAgentMode ?? 'autopilot';
    return configuredMode === 'shell' ? 'interactive' : configuredMode;
  }

  private hasAgentModeOverride(): boolean {
    return this.opts.agentMode !== this.initialAgentMode
      || (this.opts.agentMode === 'plan' && this.modeBeforePlan !== undefined && this.modeBeforePlan !== 'interactive');
  }

  /** Snapshot the runtime session mode override so an idle worker refresh can
   *  recreate the worker with new MCP settings without losing `/autopilot` or `/plan`. */
  currentAgentModeOverride(): PreservedSessionModeOverride | undefined {
    if (!this.hasAgentModeOverride() || !this.opts.agentMode) return undefined;
    return {
      agentMode: this.opts.agentMode,
      ...(this.initialAgentMode !== undefined ? { initialAgentMode: this.initialAgentMode } : {}),
      ...(this.modeBeforePlan !== undefined ? { modeBeforePlan: this.modeBeforePlan } : {}),
    };
  }

  syncEvictionBlockReason(): string | null {
    if (this.isBusy()) return 'busy';
    if (this.immediateSendPromises.size > 0 || this.deferredIdle !== null
      || this.deferredImmediateDeliveryIdle !== null || this.terminalEventsPending > 0) {
      return 'turn-finalization-pending';
    }
    if (this.diagnosticTasks.size > 0) return 'diagnostic-task-active';
    if (this.pendingSuperTurn) return 'super-session-turn-pending';
    if (this.nativeSchedules?.hasPendingCreation()) return 'native-schedule-creating';
    if (this.hasAgentModeOverride()) return 'agent-mode-overridden';
    if (this.session && !this.hasPersistedSession) return 'session-unpersisted';
    return null;
  }

  private withRpcTimeout<T>(
    promise: Promise<T>,
    rpcTimeoutMs: number,
    timeoutMessage: string,
    unrefTimer = false,
  ): Promise<T> {
    return new Promise<T>((resolve, reject) => {
      let settled = false;
      const timer = this.setTimer(() => {
        if (settled) return;
        settled = true;
        reject(new Error(timeoutMessage));
      }, rpcTimeoutMs);
      if (unrefTimer) (timer as { unref?: () => void } | undefined)?.unref?.();
      promise.then(
        value => {
          if (settled) return;
          settled = true;
          this.clearTimer(timer);
          resolve(value);
        },
        err => {
          if (settled) return;
          settled = true;
          this.clearTimer(timer);
          reject(err);
        },
      );
    });
  }

  /** Fail-closed eligibility check before automatic idle eviction. Verifies both
   *  local worker state and live SDK session state (native schedules, background
   *  agents/shells, pending permissions). Returns null only when safe to detach. */
  async checkEvictionBlockReason(rpcTimeoutMs = 5_000): Promise<string | null> {
    const syncReason = this.syncEvictionBlockReason();
    if (syncReason) return syncReason;
    const session = this.session;
    if (!session) return null;

    const withTimeout = <T>(promise: Promise<T>): Promise<T> =>
      this.withRpcTimeout(promise, rpcTimeoutMs, 'eviction-rpc-timeout');

    if (typeof session.rpc?.schedule?.list === 'function') {
      try {
        const schedules = await withTimeout(session.rpc.schedule.list());
        if (!schedules || !Array.isArray(schedules.entries)) return 'native-schedule-check-failed';
        if (schedules.entries.length > 0) return 'native-schedule-active';
      } catch {
        return 'native-schedule-check-failed';
      }
    } else if (this.nativeSchedules?.hasTrackedSchedules()) {
      return 'native-schedule-tracked';
    }

    if (typeof session.rpc?.tasks?.list === 'function') {
      try {
        const tasks = await withTimeout(session.rpc.tasks.list());
        if (!tasks || !Array.isArray(tasks.tasks)) return 'background-task-check-failed';
        if (tasks.tasks.some(task => task.status === 'running' || task.status === 'idle')) {
          return 'background-task-active';
        }
      } catch {
        return 'background-task-check-failed';
      }
    }

    if (typeof session.rpc?.permissions?.pendingRequests === 'function') {
      try {
        const pending = await withTimeout(session.rpc.permissions.pendingRequests());
        if (!pending || !Array.isArray(pending.items)) return 'permission-check-failed';
        if (pending.items.length > 0) return 'sdk-permission-pending';
      } catch {
        return 'permission-check-failed';
      }
    }

    const expectedMode = this.expectedNativeAgentMode();
    if (expectedMode && typeof session.rpc?.mode?.get === 'function') {
      try {
        const liveMode = await withTimeout(session.rpc.mode.get());
        if (liveMode !== 'interactive' && liveMode !== 'autopilot' && liveMode !== 'plan') {
          return 'agent-mode-check-failed';
        }
        if (liveMode !== expectedMode) return 'agent-mode-overridden';
      } catch {
        return 'agent-mode-check-failed';
      }
    }

    if (this.session !== session) return 'session-changed';
    return this.syncEvictionBlockReason();
  }

  hasLiveSession(): boolean {
    return this.session !== null;
  }

  currentSessionId(): string | undefined {
    return this.session?.sessionId;
  }

  async completedSessionEvents(boundary: { sessionId: string; eventId: string; event?: SessionEvent }): Promise<SessionEvent[]> {
    const session = this.session;
    if (!session || session.sessionId !== boundary.sessionId) throw new Error('DREAM_SESSION_CHANGED');
    const events: SessionEvent[] = [];
    let cursor: string | undefined, bytes = 0;
    for (;;) {
      const page = await session.rpc.eventLog.read({ cursor, max: 200, view: 'history',
        agentScope: 'all', direction: 'forward', includeEphemeral: false, waitMs: 0 });
      if (page.cursorStatus !== 'ok' || page.hasMore && page.cursor === cursor)
        throw new Error('DREAM_SESSION_HISTORY_UNAVAILABLE: The original-history cursor expired or did not advance.');
      bytes += Buffer.byteLength(JSON.stringify(page.events));
      if (bytes > 4 * 1024 * 1024) throw new Error('DREAM_SESSION_HISTORY_LIMIT: Complete history exceeds4MiB.');
      events.push(...page.events);
      if (events.some(event => event.id === boundary.eventId
        || boundary.event?.ephemeral === true && event.id === boundary.event.parentId) || !page.hasMore) break;
      cursor = page.cursor;
    }
    if (events[0]?.type !== 'session.start' || events[0].parentId !== null)
      throw new Error('DREAM_SESSION_HISTORY_UNAVAILABLE: The session start is not present.');
    if (this.session !== session) throw new Error('DREAM_SESSION_CHANGED');
    const end = events.findIndex(event => event.id === boundary.eventId);
    if (end >= 0) return events.slice(0, end + 1);
    const terminal = boundary.event;
    const parent = terminal?.parentId ? events.findIndex(event => event.id === terminal.parentId) : -1;
    if (!terminal?.ephemeral || terminal.id !== boundary.eventId || terminal.agentId || parent < 0
      || !['assistant.idle', 'session.idle', 'session.autopilot_stopped'].includes(terminal.type))
      throw new Error('DREAM_SESSION_HISTORY_UNAVAILABLE: The observed completion has no durable parent.');
    return [...events.slice(0, parent + 1), terminal];
  }

  configuredModel(): string | undefined {
    return this.opts.model;
  }

  activeModelId(): string | undefined {
    return this.activeModel ?? this.sourceConfig?.model ?? this.opts.model;
  }

  private recordActiveModel(model?: string | null, autoTier?: string | null): void {
    const trimmed = typeof model === 'string' ? model.trim() : '';
    if (!trimmed) return;
    const display = trimmed === 'auto' && autoTier === 'hydrafusion' ? 'fusion' : trimmed;
    if (this.activeModel === display) return;
    this.activeModel = display;
  }

  private recordActiveContextTier(tier: ContextTierLevel | null): void {
    this.activeContextTier = tier;
  }

  private effectiveContextTier(): ContextTierLevel | null {
    if (this.activeContextTier !== undefined) return this.activeContextTier;
    if (this.sourceConfig?.inference?.contextTier) return this.sourceConfig.inference.contextTier;
    if (this.opts.preserveSdkModel) return this.liveSessionTier ?? null;
    return this.opts.model === 'fusion' ? null : (this.opts.contextTier ?? null);
  }

  async createOwnerlessSession(request: Pick<SessionManagementCreateRequest, 'name' | 'prompt'>): Promise<{ sessionId: string }> {
    if (!this.session || this.dispatcher.isActive() || this.currentActor())
      throw new Error('Native creation probe requires an existing session without an admitted actor turn');
    return this.session.rpc.management.create(request);
  }

  currentSessionWorkspacePath(): string | undefined {
    return this.done ? undefined : this.session?.workspacePath;
  }

  async activeAgent(): Promise<Awaited<ReturnType<CopilotSession['rpc']['agent']['getCurrent']>>['agent'] | undefined> {
    if (!this.session) return undefined;
    return (await this.session.rpc.agent.getCurrent()).agent;
  }

  async selectAgent(name: string | null, override: string | null): Promise<boolean> {
    if (this.isBusy()) throw new Error('Cannot switch the agent during an active turn.');
    if (this.session) {
      try { await this.selectSessionAgent(this.session, name); }
      catch (error) {
        this.flog.error('agent selection failed; closing worker to prevent use of a changed model', {
          agent: name, err: error instanceof Error ? error.stack : String(error),
        });
        await this.shutdownAndWait();
        throw error;
      }
    }
    this.opts.agentName = name ?? undefined;
    this.opts.sessionAgentName = override;
    return !!this.session;
  }

  private async applySelectedAgentToSession(session: CopilotSession, resumed: boolean): Promise<void> {
    if (!this.opts.agentName
      && (this.opts.sessionAgentName === undefined || (!resumed && this.opts.sessionAgentName === null))) return;
    await this.selectSessionAgent(session, this.opts.agentName ?? null);
  }

  private async selectSessionAgent(session: CopilotSession, name: string | null): Promise<void> {
    if (!name) {
      await session.rpc.agent.deselect();
      return;
    }
    // CLI agent selection applies its authored model, even over an explicit SDK model.
    const preserveModel = this.opts.model || this.opts.preserveSdkModel || this.opts.managedCreation?.model;
    const current = preserveModel ? await session.rpc.model.getCurrent() : undefined;
    if (current && !current.modelId) throw new Error('Copilot did not report the model before agent selection.');
    await session.rpc.agent.select({ name });
    if (!current?.modelId) return;
    const autoTier = current.pendingAutoTier !== undefined ? current.pendingAutoTier : current.autoTier ?? null;
    await session.rpc.model.switchTo({
      modelId: current.modelId,
      providerId: current.providerId,
      reasoningEffort: current.reasoningEffort ?? null,
      contextTier: current.contextTier,
      ...(current.modelId === 'auto' ? { autoTier } : {}),
    });
    const actual = await session.rpc.model.getCurrent();
    if (actual.modelId !== current.modelId
      || current.providerId && actual.providerId !== current.providerId
      || current.modelId === 'auto'
        && (actual.pendingAutoTier !== undefined ? actual.pendingAutoTier : actual.autoTier ?? null) !== autoTier) {
      throw new Error(`Copilot did not preserve model ${current.modelId} after agent selection; current model: ${actual.modelId ?? 'unknown'}.`);
    }
    this.flog.info('session model preserved after agent selection', {
      agent: name, model: actual.modelId, reasoningEffort: actual.reasoningEffort, contextTier: actual.contextTier,
    });
  }

  sessionIdForDedupe(): string | undefined {
    return this.session?.sessionId ?? this.opts.resumeSessionId;
  }

  /** Occurrence of the turn currently being processed, if any. A sub-agent
   *  dispatched during that turn inherits it, so its later push posts there. */
  currentOccurrence(): string | undefined {
    const caller = this.toolGate?.caller();
    return (caller === null ? undefined : caller ?? this.dispatcher.currentItem()?.meta)?.occurrenceId;
  }

  currentPersonalHandoffId(): string | undefined {
    const caller = this.toolGate?.caller();
    return (caller === null ? undefined : caller ?? this.dispatcher.currentItem()?.meta)?.personalHandoffId;
  }

  currentToolCaller(): TurnMeta | undefined {
    const caller = this.toolGate?.caller();
    if (caller === null || !caller && this.dispatcher.isFinishing()) return undefined;
    return caller ?? this.dispatcher.currentItem()?.meta
      ?? (this.sdkTurnInFlight ? this.activeNativeScheduleCaller : undefined);
  }

  boundToolCaller(): TurnMeta | undefined {
    const caller = this.toolGate?.caller();
    return caller ? structuredClone(caller) : undefined;
  }

  currentSessionForMessage(): CopilotSession | undefined { return this.done ? undefined : this.session ?? undefined; }

  readySessionForSuper(): { session: CopilotSession; cwd: string } | undefined {
    if (this.done || !this.session || !this.sessionReady) return undefined;
    return { session: this.session, cwd: this.sessionWorkingDirectory ?? this.opts.workspaceDir };
  }

  hasTerminalRuntime(): boolean {
    return false;
  }

  currentClient(): CopilotSessionClient | undefined {
    return this.sourceClient;
  }

  isSuperSourceAttached(): boolean {
    return !this.done && this.superSourceAttached;
  }

  setSuperSourceAttached(attached: boolean): void {
    this.superSourceAttached = !this.done && attached;
  }

  private hasNativeSessionPeer(): boolean {
    return this.superSourceAttached || (this.opts.nativeSessionPeer ?? !!this.opts.onSessionReady);
  }

  sharesNativeMessageScope(other: ConversationWorker): boolean {
    return isSameConfigDirectory(this.currentConfigDirectory(), other.currentConfigDirectory())
      && !!this.sourceClient && this.sourceClient === other.sourceClient;
  }

  currentActor(): {
    aadId?: string;
    botId?: string;
    botOwnerOid?: string;
    mri?: string;
    name?: string;
    source?: string;
    turnId?: string;
  } | undefined {
    const meta = this.currentToolCaller();
    if (!meta) return undefined;
    return {
      aadId: meta.actorAadId,
      ...(meta.actorBotId ? { botId: meta.actorBotId, botOwnerOid: meta.actorBotOwnerOid } : {}),
      mri: meta.actorMri,
      name: meta.actorName,
      source: meta.source,
      turnId: meta.originEventId,
    };
  }

  async externalToolChoices(): Promise<ExternalToolChoice[]> {
    const tools = this.opts.getTools?.() ?? this.opts.tools ?? [];
    const customNames = new Set(tools.filter(tool => !isNativeSessionToolOverride(tool)).map(tool => tool.name));
    const choices = new Map(tools.map(tool => [externalToolId(tool.name, customNames),
      { id: externalToolId(tool.name, customNames), name: tool.name, description: tool.description ?? '',
        ...(isHostBookkeepingTool(tool) ? { hostBookkeeping: true } : {}) }]));
    const metadata = this.session ? (await this.session.rpc.tools.getCurrentMetadata()).tools : null;
    for (const tool of metadata ?? []) {
      const suffix = tool.mcpToolName ? `/${tool.mcpToolName}` : undefined;
      const server = suffix && tool.namespacedName?.endsWith(suffix)
        ? tool.namespacedName.slice(0, -suffix.length) : tool.mcpServerName;
      const id = externalToolId(tool.name, customNames, server, tool.mcpToolName);
      choices.set(id, { ...choices.get(id), id, name: server && tool.mcpToolName ? `${server} / ${tool.mcpToolName}` : tool.name,
        description: tool.description });
    }
    return [...choices.values()];
  }

  currentRiskActor(): ReturnType<ConversationWorker['currentActor']> {
    const actor = this.currentActor();
    if (!actor) return undefined;
    if (['schedule', 'twin-subagent', 'system', 'peer-collaboration'].includes(actor.source ?? '')) return undefined;
    const riskSource = this.currentToolCaller()?.actorRiskSource;
    return riskSource ? { ...actor, source: riskSource } : actor;
  }

  /** True when a message from a different actor or provenance source was
   *  steered (open or guarded) into the active turn after its opener. */
  isCurrentTurnMixedOrigin(): boolean {
    const opener = this.dispatcher.currentItem()?.meta;
    if (!opener) return false;
    const same = (a?: string, b?: string) => (a ?? '').toLowerCase() === (b ?? '').toLowerCase();
    return this.dispatcher.currentSteeredItems().some(({ meta }) => {
      if (!meta) return true;
      if (!same(meta.source, opener.source) || !same(meta.actorBotId, opener.actorBotId)) return true;
      if (meta.actorAadId || opener.actorAadId) return !same(meta.actorAadId, opener.actorAadId);
      return !same(meta.actorMri, opener.actorMri);
    });
  }

  /** currentActor(), but undefined when the active turn is mixed-origin. Use
   *  for authorization: a steered message must not inherit the opener's identity. */
  currentSingleOriginActor(): ReturnType<ConversationWorker['currentActor']> {
    if (this.isCurrentTurnMixedOrigin()) return undefined;
    return this.currentActor();
  }

  private readonly log: (line: string) => void;
  private readonly flog: Logger;
  private hardSystemPrompt: string;

  constructor(private readonly opts: WorkerOptions) {
    if (opts.preservedAgentModeOverride) {
      this.initialAgentMode = opts.preservedAgentModeOverride.initialAgentMode ?? opts.agentMode;
      this.opts.agentMode = opts.preservedAgentModeOverride.agentMode;
      this.modeBeforePlan = opts.preservedAgentModeOverride.modeBeforePlan;
    } else {
      this.initialAgentMode = opts.agentMode;
    }
    this.hardSystemPrompt = opts.getHardSystemPrompt ? opts.getHardSystemPrompt() : opts.systemPrompt;
    const canExecuteTools = opts.canExecuteTools;
    const loadCaller = (input: string) => this.toolOriginSession
      ? opts.loadToolCaller?.(this.toolOriginSession.sessionId, input) : undefined;
    const saveCaller = (input: string, caller: TurnMeta) => {
      const origin = this.toolOriginSession;
      if (!origin) throw new Error('Cannot record a tool caller without an admitted session.');
      opts.saveToolCaller?.(origin.sessionId, input, caller);
    };
    this.nativeSchedules = canExecuteTools && opts.saveNativeScheduleOrigin
      && opts.loadNativeScheduleCaller && opts.recordNativeScheduleInput
      ? new NativeScheduleOrigins<TurnMeta>({
        current: sessionId => !this.done && !!this.toolOriginSession
          && (!sessionId || this.toolOriginSession.sessionId === sessionId),
        save: origin => {
          if (!this.toolOriginSession) throw new Error('Native timer creation has no admitted session.');
          opts.saveNativeScheduleOrigin!(this.toolOriginSession.sessionId, origin);
        },
        load: (scheduleId, creationEventId) => this.toolOriginSession
          ? opts.loadNativeScheduleCaller!(this.toolOriginSession.sessionId, scheduleId, creationEventId) : undefined,
        recordInput: (event, origin) => {
          if (!this.toolOriginSession) throw new Error('Native timer input has no admitted session.');
          return opts.recordNativeScheduleInput!(this.toolOriginSession.sessionId, event, origin);
        },
      }) : undefined;
    if (canExecuteTools) this.toolGate = new ExternalToolGate(
      (caller, tool) => !this.done && (!!caller.source && this.toolGate?.isHostBookkeepingCall(tool)
        || canExecuteTools(caller, tool)),
      loadCaller, saveCaller,
      () => !this.done && opts.allCallersUnrestricted?.() === true,
      () => !this.done ? opts.delegatedToolCaller?.() : undefined,
      caller => {
        if (this.done || this.dispatcher.isFinishing()) return undefined;
        const current = this.dispatcher.currentItem();
        if (current?.meta) return current.meta;
        if (current && (!caller?.originEventId || this.dispatcher.currentSteeredItems()
          .some(item => item.eventId === caller.originEventId))) return null;
        if (this.sdkTurnInFlight) {
          if (this.activeNativeScheduleCaller) return this.activeNativeScheduleCaller;
          if (!caller?.originEventId || this.nativeSteeredEventIds.includes(caller.originEventId)) return null;
        }
        return undefined;
      }, this.nativeSchedules);
    // Source attribution stays available without installing execution-policy hooks.
    this.callOrigins = this.toolGate;
    this.log = opts.log ?? ((line) => console.log(line));
    this.flog = getLogger('worker', { conversationId: opts.conversationId });
    this.lastActivityAt = this.now();
    this.dispatcher = new ConversationMessageDispatcher(
      opts.conversationId,
      {
        openTurn: (item, generation) => {
          this.currentTurnStartedAtMs = this.now();
          void this.openTurn(item, generation);
        },
        sendImmediate: (item, generation) => this.startImmediateSend(item, generation),
        onMessageAdmitted: (item) => {
          if (!item.eventId) return;
          try {
            this.opts.onDelivered?.(item.eventId, item.meta);
          } catch (err) {
            this.flog.error('onDelivered threw', {
              eventId: item.eventId,
              err: (err as Error).message,
            });
          }
        },
        onMessageSuperseded: (superseded, replacement) => {
          if (!superseded.eventId || !replacement.eventId) return;
          try {
            this.opts.onMessageSuperseded?.(superseded.eventId, replacement.eventId, superseded.meta);
          } catch (err) {
            this.flog.error('onMessageSuperseded threw', {
              supersededEventId: superseded.eventId,
              replacementEventId: replacement.eventId,
              err: (err as Error).message,
            });
          }
        },
        onTurnComplete: (consumedEventIds) => {
          this.currentTurnStartedAtMs = null;
          const boundary = this.completedTurnBoundary;
          this.completedTurnBoundary = undefined;
          try {
            this.opts.onTurnComplete?.(consumedEventIds, boundary);
          } catch (err) {
            this.flog.error('onTurnComplete threw', {
              consumedEventIds,
              err: (err as Error).message,
            });
          }
        },
      },
      {
        steeringBlockReason: (opener, incoming) => {
          if (this.done) return 'worker-closed';
          if (this.terminalEventsPending !== 0) return 'terminal-event-pending';
          if (!opener) {
            if (this.finishingTurn !== null) return 'boundary-finalizing';
            if (!this.session) return 'session-starting';
            if (!this.sdkTurnInFlight) return 'native-starting';
          }
          // New hard metadata/policy must enter through the next opener, not steer
          // a session whose system prompt still contains the old identifiers.
          const refresh = this.pendingHardContextRefresh();
          if (refresh) {
            this.flog.info('[msg-flow] input deferred for context refresh', {
              eventId: incoming.eventId ?? null,
              generation: this.dispatcher.currentGeneration() ?? null,
              source: incoming.meta?.source ?? null,
              previousPromptLength: refresh.previousLength,
              currentPromptLength: refresh.currentLength,
            });
            return 'context-refresh';
          }
          const currentOrigin = opener ? opener.meta : this.activeNativeScheduleCaller;
          return this.canShareTurn(currentOrigin, incoming.meta) ? undefined : 'turn-sharing-policy';
        },
        canGuardedSteer: (opener, incoming) => canGuardedSteer({
          ownerAadId: opts.ownerAadId,
          opener: {
            aadId: opener?.meta?.actorAadId,
            mri: opener?.meta?.actorMri,
            source: opener?.meta?.source,
            sponsored: Boolean(opener?.meta?.sponsoredInvitationId),
          },
          incoming: {
            aadId: incoming.meta?.actorAadId,
            mri: incoming.meta?.actorMri,
            source: incoming.meta?.source,
            sponsored: Boolean(incoming.meta?.sponsoredInvitationId),
          },
        }),
      },
    );
  }

  pushUserTurn(
    text: string,
    meta?: TurnMeta,
    attachments?: TurnAttachment[],
    admission: MessageAdmission = {
      mode: 'sequential',
      classification: 'normal',
      steeringProfile: 'open',
    },
  ): 'opened' | 'queued' | 'immediate' | 'canceled' {
    if (this.done) {
      if (this.hasPendingSessionInitialization()) {
        throw new Error('Copilot session initialization is still pending cleanup from a previous shutdown. Wait for cleanup or run `/restart-copilot confirm`.');
      }
      throw new Error(`worker for ${this.opts.conversationId} has been closed`);
    }
    if (this.initializationError) {
      const error = this.initializationError;
      const eventId = meta?.originEventId;
      this.flog.warn('input rejected during session initialization isolation', { eventId, err: error.message });
      if (eventId) {
        try { this.opts.onMessageFailed?.(eventId, error, meta); }
        catch (callbackError) {
          this.flog.error('onMessageFailed threw for isolated initialization', { eventId, err: String(callbackError) });
        }
      }
      void this.reportTurnFailure(remapToUserError(error.message), meta, eventId);
      throw error;
    }
    const generation = this.dispatcher.currentGeneration();
    const opener = this.dispatcher.currentItem();
    const enqueuedAtMs = this.now();
    this.lastActivityAt = enqueuedAtMs;
    const receivedAtMs = meta?.receivedAtMs ?? enqueuedAtMs;
    const activeStopOpener = generation !== undefined
      && this.guardedStopGeneration === generation
      && opener
      ? {
          generation,
          identity: {
            aadId: opener.meta?.actorAadId,
            mri: opener.meta?.actorMri,
            source: opener.meta?.source,
            sponsored: Boolean(opener.meta?.sponsoredInvitationId),
          },
        }
      : null;
    const cutoffStopOpener = this.guardedStopCutoff
      && receivedAtMs <= this.guardedStopCutoff.receivedAtMs
      ? {
          generation: this.guardedStopCutoff.generation,
          identity: this.guardedStopCutoff.opener,
        }
      : null;
    const stopOpener = activeStopOpener ?? cutoffStopOpener;
    if (
      stopOpener
      && admission.mode === 'steering'
      && admission.classification === 'normal'
      && admission.steeringProfile === 'guarded'
      && canGuardedSteer({
        ownerAadId: this.opts.ownerAadId,
        opener: stopOpener.identity,
        incoming: {
          aadId: meta?.actorAadId,
          mri: meta?.actorMri,
          source: meta?.source,
          sponsored: Boolean(meta?.sponsoredInvitationId),
        },
      })
    ) {
      const eventIds = meta?.originEventId ? [meta.originEventId] : [];
      this.notifyMessagesCanceled(eventIds);
      this.flog.info('[msg-flow] guarded stop arrival canceled', {
        profile: 'guarded',
        generation: stopOpener.generation,
        canceledCount: eventIds.length,
        ordinaryQueueDepth: this.dispatcher.queueDepth(),
      });
      return 'canceled';
    }
    return this.dispatcher.admit({
      text,
      meta,
      attachments,
      admission,
      eventId: meta?.originEventId,
      coalesceKey: meta?.coalesceKey,
      receivedAtMs,
      enqueuedAtMs,
    });
  }

  private pendingHardContextRefresh(): { previousLength: number; currentLength: number } | undefined {
    if (!this.sessionPromise) return undefined;
    const current = this.opts.getHardSystemPrompt
      ? this.opts.getHardSystemPrompt()
      : this.opts.getSystemPrompt?.();
    if (current === undefined) return undefined;
    const previous = this.opts.getHardSystemPrompt ? this.hardSystemPrompt : this.opts.systemPrompt;
    if (current === previous) return undefined;
    return { previousLength: previous.length, currentLength: current.length };
  }

  /** Start or resume the configured SDK session without injecting a turn. */
  async warmUp(expectedSessionId?: string, options?: { waitForInitialization: true }): Promise<void> {
    this.lastActivityAt = this.now();
    let session: CopilotSession;
    try { session = await this.ensureSession(false, expectedSessionId); }
    catch (error) {
      // Runtime restoration retains its fence briefly for real SDK cleanup
      // after the admission deadline, but bounds the wait so a permanently
      // wedged SDK RPC cannot lock SessionLifecycleCoordinator forever.
      if (options?.waitForInitialization && this.sessionInitialization) {
        const pending = this.sessionInitialization;
        try {
          await this.withControlRpcTimeout(
            pending.then(() => undefined, () => undefined),
            'warmUp session initialization cleanup',
          );
        } catch (waitErr) {
          if (isRpcControlTimeoutError(waitErr)) {
            this.flog.warn('warmUp post-timeout initialization wait timed out; releasing restoration fence while worker retains isolated ownership', {
              expectedSessionId,
              timeoutMs: this.opts.controlRpcTimeoutMs ?? DEFAULT_CONTROL_RPC_TIMEOUT_MS,
              err: error instanceof Error ? error.message : String(error),
            });
          }
        }
      }
      throw error;
    }
    if (expectedSessionId && session.sessionId !== expectedSessionId) {
      throw new Error('The required session is no longer current.');
    }
  }

  /** Best-effort, read-only probe after startup warmup: when a resumed SDK
   *  session has active native `manage_schedule` entries, emit a structured
   *  warning noting that Copilot CLI native timers may remain dormant until
   *  the next turn. Never throws, injects a turn, or alters dispatcher state. */
  async observeWarmedNativeSchedules(rpcTimeoutMs = 5_000): Promise<void> {
    const session = this.session;
    const epoch = this.sessionEpoch;
    if (
      this.done
      || !session
      || !this.hasPersistedSession
      || this.dispatcher.isActive()
      || this.sdkTurnInFlight
      || typeof session.rpc?.schedule?.list !== 'function'
    ) {
      return;
    }
    try {
      const schedules = await this.withRpcTimeout(
        Promise.resolve().then(() => session.rpc.schedule.list()),
        rpcTimeoutMs,
        'warmup-schedule-list-timeout',
        true,
      );
      if (
        this.done
        || this.session !== session
        || this.sessionEpoch !== epoch
        || this.dispatcher.isActive()
        || this.sdkTurnInFlight
      ) {
        return;
      }
      const entries = Array.isArray(schedules?.entries)
        ? schedules.entries.filter((entry): entry is NonNullable<typeof entry> => !!entry && typeof entry === 'object')
        : [];
      if (entries.length === 0) return;
      this.flog.warn(
        'startup warmup resumed session with active native schedules; Copilot CLI native timers may remain dormant until the next turn',
        {
          sessionId: session.sessionId,
          scheduleCount: entries.length,
          schedules: entries.map(entry => ({
            id: entry.id,
            recurring: entry.recurring,
            ...(entry.selfPaced !== undefined ? { selfPaced: entry.selfPaced } : {}),
            ...(entry.intervalMs !== undefined ? { intervalMs: entry.intervalMs } : {}),
            ...(entry.cron !== undefined ? { cron: entry.cron } : {}),
            ...(entry.tz !== undefined ? { tz: entry.tz } : {}),
            ...(entry.at !== undefined ? { at: entry.at } : {}),
            nextRunAt: entry.nextRunAt,
          })),
        },
      );
    } catch (err) {
      if (this.done || this.session !== session || this.sessionEpoch !== epoch) return;
      this.flog.debug('startup warmup native schedule probe skipped', {
        sessionId: session.sessionId,
        err: err instanceof Error ? err.message : String(err),
      });
    }
  }

  /** Empty messages that have not yet been admitted to the active turn. */
  clearPendingQueue(): string[] {
    return this.dispatcher.clearQueued();
  }

  shutdown(preserveRuntime = false): void | Promise<void> {
    const cleanup = this.shutdownAndWait(preserveRuntime);
    void cleanup.catch((err) => {
      this.flog.error('shutdown cleanup failed', { err: (err as Error).message });
    });
  }

  /** Fully detach this worker from its Copilot session.
   *
   * Unlike shutdown(), callers may await this to ensure the event listener is
   * removed, already-admitted events/replies have drained, and abort/disconnect
   * completed before clearing a durable session id. */
  shutdownAndWait(
    preserveRuntime = false,
    options?: { allowRpcTimeout?: boolean; controlRpcTimeoutMs?: number },
  ): Promise<void> {
    const allowRpcTimeout = options?.allowRpcTimeout === true;
    const rpcTimeoutMs = options?.controlRpcTimeoutMs;
    if (this.shutdownPromise) {
      if (!allowRpcTimeout) return this.shutdownPromise;
      const existing = this.shutdownPromise;
      return (async () => {
        try {
          await this.withControlRpcTimeout(existing, 'worker shutdown', rpcTimeoutMs);
        } catch (err) {
          if (
            !this.shutdownHasNonTolerableError
            && (isRpcControlTimeoutError(err) || this.shutdownTolerableForRestart)
          ) {
            this.flog.warn('existing worker shutdown timed out or disconnected during runtime restart; proceeding to shared CLI disposal', {
              err: err instanceof Error ? err.message : String(err),
            });
            return;
          }
          throw err;
        }
      })();
    }
    this.flog.warn('shutdown requested');
    this.done = true;
    this.sessionReady = false;
    this.superSourceAttached = false;
    this.pendingSuperTurn = false;
    void this.opts.nativePermissions?.clearSession(
      this.opts.conversationId,
      this.session?.sessionId,
      'Worker shut down before a decision was made.',
    );
    void this.opts.nativeElicitations?.clearSession(
      this.opts.conversationId,
      this.session?.sessionId,
      'Worker shut down before a response was submitted.',
      this.elicitationEpoch,
    );
    this.nativeSchedules?.reset();
    this.toolGate?.retireDerivedCalls();
    this.resetWorkiqTimeoutRetryState(true);
    this.deferredIdle = null;
    this.clearDeferredImmediateDeliveryIdle();
    // Drain already-admitted replies/idle through their finalization before
    // invalidating state. `done` immediately fences new input/tool authority.
    const finishingAtShutdown = this.finishingTurn;
    const admittedEventsAtShutdown = this.managedEventTail;
    const closeAfterDrain = !!finishingAtShutdown || this.managedEventsPending > 0;
    if (!closeAfterDrain) this.dispatcher.close();
    const session = this.session;
    // Admission may have timed out while the SDK operation still owns the session.
    const initialization = this.sessionInitialization;
    const pendingSession = initialization ?? this.sessionPromise;
    const unsub = this.unsubscribe;
    this.unsubscribe = null;
    const rpcDeadlineAt = rpcTimeoutMs !== undefined && Number.isFinite(rpcTimeoutMs) && rpcTimeoutMs > 0
      ? Date.now() + rpcTimeoutMs
      : undefined;
    const remainingRpcTimeoutMs = (): number | undefined => {
      if (rpcDeadlineAt === undefined) return rpcTimeoutMs;
      return Math.max(0, rpcDeadlineAt - Date.now());
    };
    const runBoundedControlRpc = <T>(operation: string, start: () => Promise<T>): Promise<T> => {
      const budget = remainingRpcTimeoutMs();
      if (rpcDeadlineAt !== undefined && budget !== undefined && budget <= 0) {
        const err = new Error(`${operation} timed out after ${rpcTimeoutMs}ms`) as Error & { code?: string };
        err.code = RPC_CONTROL_TIMEOUT_CODE;
        return Promise.reject(err);
      }
      return this.withControlRpcTimeout(start(), operation, budget);
    };
    const trackLateSessionCleanup = (latePending: Promise<CopilotSession>): void => {
      let cleanupSucceeded = true;
      const cleanup = latePending.then(
        async lateSession => {
          if (!lateSession) return;
          try {
            await this.withControlRpcTimeout(lateSession.disconnect(), 'late session.disconnect');
          } catch (cleanupErr) {
            if (!isDefinitelyUnsentConnectionError(cleanupErr)) {
              // A settled wait does not prove the live CLI released this session.
              cleanupSucceeded = false;
              this.initializationError ??= new Error('Late session cleanup failed. Restart Copilot before resubmitting.', { cause: cleanupErr });
            }
            this.flog.warn('late session initialization disconnect failed', {
              sessionId: lateSession.sessionId,
              err: cleanupErr instanceof Error ? cleanupErr.message : String(cleanupErr),
            });
          }
        },
        () => undefined,
      );
      this.pendingLateSessionCleanup = cleanup;
      void cleanup.finally(() => {
        if (cleanupSucceeded && this.pendingLateSessionCleanup === cleanup) this.pendingLateSessionCleanup = null;
      });
    };

    this.shutdownPromise = (async () => {
      const errors: string[] = [];
      let rpcTimedOut = false;
      try { unsub?.(); }
      catch (err) {
        this.shutdownHasNonTolerableError = true;
        errors.push(`unsubscribe: ${(err as Error).message}`);
      }
      try {
        await admittedEventsAtShutdown;
        if (finishingAtShutdown) {
          await finishingAtShutdown;
        }
        if (closeAfterDrain) this.dispatcher.close();
        await this.waitForReplyCallbacks();
        try { await this.retractFusionReplies(() => true); }
        catch (err) {
          this.shutdownHasNonTolerableError = true;
          errors.push(`Fusion retraction: ${(err as Error).message}`);
        }
      } finally {
        this.endReviewTurn();
        this.geminiToolTurnReplay?.resetSession();
        this.turnRecovery = {};
        this.session = null;
        this.sessionReady = false;
        this.superSourceAttached = false;
        this.pendingSuperTurn = false;
        this.sessionPromise = null;
        this.nativeSdkTurnInFlight = false;
        this.sdkTurnInFlight = false;
        this.nativeTurnStarted = false;
        this.nativeSteeredEventIds = [];
        this.nativeGuardedStop = false;
        this.activeNativeScheduleCaller = undefined;
        this.toolOriginSession = undefined;
        this.toolGate?.retireDerivedCalls();
        this.diagnosticTasks.clear();
        this.observedUserMessageIds.clear();
        this.pendingImmediateDeliveries.clear();
        this.observedSessionDeliverySignals = false;
        this.clearDeferredImmediateDeliveryIdle();
      }

      let target = session;
      if (pendingSession && (!target || initialization)) {
        try {
          target = await runBoundedControlRpc('session initialization', () => pendingSession);
        } catch (err) {
          target = null;
          if (isRpcControlTimeoutError(err)) {
            trackLateSessionCleanup(pendingSession);
          }
          if (err instanceof WorkerClosedBeforeSessionInitError) {
            // Worker shut down before opening an SDK session; nothing to disconnect.
          } else if (allowRpcTimeout && (
            isRpcControlTimeoutError(err)
            || isSessionInitTimeoutError(err)
            || isDisconnectedClientError(err)
          )) {
            this.flog.warn('shutdown pending initialization failed during runtime restart; proceeding to shared CLI disposal', {
              err: (err as Error).message,
            });
          } else {
            if (isRpcControlTimeoutError(err)) rpcTimedOut = true;
            else if (!isSessionInitTimeoutError(err) && !isDisconnectedClientError(err)) {
              this.shutdownHasNonTolerableError = true;
            }
            errors.push(`session creation: ${(err as Error).message}`);
          }
        }
      }
      if (target) {
        {
          try {
            await runBoundedControlRpc('session.abort', () => target.abort());
          } catch (err) {
            if (isDefinitelyUnsentConnectionError(err)) {
              this.flog.warn('shutdown abort not sent: SDK connection already closed; prior effects remain unknown', {
                sessionId: target.sessionId, err: (err as Error).message,
              });
            } else if (allowRpcTimeout && (isRpcControlTimeoutError(err) || isDisconnectedClientError(err))) {
              this.flog.warn('shutdown abort timed out or disconnected during runtime restart; proceeding to shared CLI disposal', {
                sessionId: target.sessionId, err: (err as Error).message,
              });
            } else {
              if (isRpcControlTimeoutError(err)) {
                rpcTimedOut = true;
                this.flog.warn('shutdown abort timed out', {
                  sessionId: target.sessionId,
                  timeoutMs: rpcTimeoutMs ?? this.opts.controlRpcTimeoutMs ?? DEFAULT_CONTROL_RPC_TIMEOUT_MS,
                  err: (err as Error).message,
                });
              } else if (!isDisconnectedClientError(err)) {
                this.shutdownHasNonTolerableError = true;
              }
              errors.push(`abort: ${(err as Error).message}`);
            }
          }
        }
        try {
          await runBoundedControlRpc('session.disconnect', () => target.disconnect());
        } catch (err) {
          if (isDefinitelyUnsentConnectionError(err)) {
            this.flog.warn('shutdown detached locally: SDK connection already closed', {
              sessionId: target.sessionId, err: (err as Error).message,
            });
          } else if (allowRpcTimeout && (isRpcControlTimeoutError(err) || isDisconnectedClientError(err))) {
            this.flog.warn('shutdown disconnect timed out or disconnected during runtime restart; proceeding to shared CLI disposal', {
              sessionId: target.sessionId, err: (err as Error).message,
            });
          } else {
            if (isRpcControlTimeoutError(err)) {
              rpcTimedOut = true;
              this.flog.warn('shutdown disconnect timed out', {
                sessionId: target.sessionId,
                timeoutMs: rpcTimeoutMs ?? this.opts.controlRpcTimeoutMs ?? DEFAULT_CONTROL_RPC_TIMEOUT_MS,
                err: (err as Error).message,
              });
            } else if (!isDisconnectedClientError(err)) {
              this.shutdownHasNonTolerableError = true;
            }
            errors.push(`disconnect: ${(err as Error).message}`);
          }
        }
      }
      if (errors.length > 0) {
        this.shutdownTolerableForRestart = !this.shutdownHasNonTolerableError;
        const failure = new Error(`worker session cleanup failed (${errors.join('; ')})`) as Error & { code?: string };
        if (rpcTimedOut) failure.code = RPC_CONTROL_TIMEOUT_CODE;
        throw failure;
      }
      this.flog.info('shutdown cleanup complete', { hadSession: !!target });
    })();
    return this.shutdownPromise;
  }

  /** Manually compact the live SDK session's history (summarize older turns
   *  and trim tokens). This is the on-demand version of the SDK's automatic
   *  infinite-session compaction. Throws if there is no live session yet
   *  (nothing to compact). Returns the SDK's compaction result (tokens /
   *  messages removed, new context-window breakdown). */
  async compact(customInstructions?: string): ReturnType<CopilotSession['rpc']['history']['compact']> {
    const session = this.session;
    if (!session) {
      throw new Error(`worker for ${this.opts.conversationId} has no live session to compact`);
    }
    this.flog.info('manual compact requested', { hasInstructions: !!customInstructions });
    const result = await session.rpc.history.compact(
      customInstructions ? { customInstructions } : undefined,
    );
    this.flog.info('manual compact done', {
      success: result.success,
      tokensRemoved: result.tokensRemoved,
      messagesRemoved: result.messagesRemoved,
    });
    return result;
  }

  async currentModelId(): Promise<string | undefined> {
    return (await this.session?.rpc.model.getCurrent())?.modelId;
  }

  capturedCreditIdentity(): string | null {
    return this.turnTelemetry?.identityId
      ?? this.resolveCreditIdentity(
        this.dispatcher.currentItem()?.meta
        ?? (this.sdkTurnInFlight ? this.activeNativeScheduleCaller : undefined),
      );
  }

  currentConfigDirectory(): string | undefined {
    return this.opts.managedCreation?.configDir ?? this.opts.configDir;
  }

  reviewSource(): ReviewSource | undefined {
    const client = this.sourceClient;
    const session = this.session;
    const sessionId = session?.sessionId;
    const auth = client?.getAuthStatus?.bind(client);
    if (!sessionId || !auth || !client?.rpc || !client.deleteSession) return undefined;
    const configDirectory = this.sourceConfig?.configDirectory ?? this.currentConfigDirectory();
    const generation = this.dispatcher.currentGeneration();
    const current = (): boolean => !this.done && this.session === session
      && (generation === undefined || this.guardedStopGeneration !== generation);
    const owned = new Set<string>();
    const deleteFork = async (id: string): Promise<void> => {
      if (!owned.has(id) || id === sessionId) throw new ReviewFault('REVIEW_FORK_NOT_OWNED');
      if (configDirectory && !isDefaultConfigDirectory(configDirectory))
        await withCopilotSessionStore(configDirectory, store => store.deleteSession(id));
      else await client.deleteSession!(id);
      owned.delete(id);
    };
    const reviewTurn = this.reviewTurn;
    const prefixFingerprint = (prefix: Pick<Extract<SessionEvent, { type: 'system.message' }>['data'], 'content' | 'contentBlocks'>) =>
      createHash('sha256').update(JSON.stringify([prefix.content, prefix.contentBlocks ?? []])).digest('hex');
    const cachedPrefix = this.sourceSystemEvent;
    if (!this.done && reviewTurn?.sourcePrefix && !reviewTurn.controller.signal.aborted && cachedPrefix?.session === session) {
      const latest = prefixFingerprint(resolvedReviewSystemMessage([cachedPrefix.event], true));
      if (latest !== reviewTurn.sourcePrefix) {
        const previous = reviewTurn.sourcePrefix;
        reviewTurn.controller.abort();
        reviewTurn.controller = new AbortController();
        reviewTurn.sourcePrefix = latest;
        this.flog.info('outbound Reviewer scope renewed for changed source prefix', {
          sessionId, reviewTurnId: reviewTurn.id, previousPrefix: previous, sourcePrefix: latest,
        });
      }
    }
    if (reviewTurn) reviewTurn.events ??= [];
    return {
      sessionId,
      ...(reviewTurn ? { turn: { id: reviewTurn.id, signal: reviewTurn.controller.signal,
        drainContext: () => reviewTurn.events?.splice(0) ?? [] } } : {}),
      config: this.sourceConfig,
      systemMessage: async (legacyTextOnly = false) => {
        if (!current()) throw new ReviewFault('REVIEW_SOURCE_SESSION_CHANGED');
        const cached = this.sourceSystemEvent;
        const { events } = cached?.session === session ? { events: [cached.event] }
          : await session.rpc.eventLog.read({ view: 'replay', direction: 'backward',
            types: ['system.message'], agentScope: 'primary', max: 1, includeEphemeral: false });
        if (!current()) throw new ReviewFault('REVIEW_SOURCE_SESSION_CHANGED');
        const prefix = resolvedReviewSystemMessage(events, legacyTextOnly);
        if (reviewTurn && this.reviewTurn === reviewTurn) reviewTurn.sourcePrefix ??= prefixFingerprint(prefix);
        return prefix;
      },
      configDirectory,
      auth,
      fork: async (isCurrent = () => true) => {
        if (!current() || !isCurrent()) throw new ReviewFault('REVIEW_SOURCE_SESSION_CHANGED');
        const request = { sessionId, name: 'outbound-review' };
        const fork = configDirectory && !isDefaultConfigDirectory(configDirectory)
          ? await withCopilotSessionStore(configDirectory, store => store.rpc.sessions.fork(request))
          : await client.rpc!.sessions.fork(request);
        if (!fork.sessionId?.trim() || fork.sessionId === sessionId) throw new ReviewFault('REVIEW_FORK_NOT_ISOLATED');
        owned.add(fork.sessionId);
        return fork.sessionId;
      },
      deleteFork,
    };
  }

  /** Preserve existing session/Stop boundaries across an awaited outbound review. */
  publicationGuard(options?: { boundToCurrentTurn?: boolean }): { current: () => boolean; dispose: () => void } {
    if (options?.boundToCurrentTurn) this.reviewSource();
    const session = this.session;
    const generation = this.dispatcher.currentGeneration();
    const nativeTurn = generation === undefined && this.sdkTurnInFlight;
    const turn = this.reviewTurn;
    const signal = turn?.controller.signal;
    let aborted = false;
    const dispose = session?.on(event => {
      if (event.type === 'session.idle' && event.data.aborted) aborted = true;
    }) ?? (() => {});
    return {
      current: () => !this.done && this.session === session
        && !aborted
        && (generation === undefined || this.guardedStopGeneration !== generation)
        && (!options?.boundToCurrentTurn || !!turn
          && (generation !== undefined
            ? this.dispatcher.currentGeneration() === generation
            : nativeTurn && this.dispatcher.currentGeneration() === undefined
              && this.sdkTurnInFlight && !this.finishingTurn)
          && this.reviewTurn === turn && !signal?.aborted),
      dispose,
    };
  }

  /** Current Copilot model + the capabilities the `/model` command reports.
   *  `effort` / `tier` are Twin CreateSessionOptions values, not Copilot state.
   *  Returns null when the conversation has no live session yet. */
  async modelState(): Promise<ModelState | null> {
    const session = this.session;
    if (!session) return null;
    const catalog = await session.rpc.model.list();
    const entries = catalog.list ?? [];
    const current = await session.rpc.model.getCurrent();
    const autoTier = current.pendingAutoTier !== undefined ? current.pendingAutoTier : current.autoTier;
    const currentModelId = current.modelId === 'auto' && autoTier === 'hydrafusion'
      ? 'fusion' : current?.modelId ?? null;
    const active = entries.find(model => isSelectableModel(model) && model.id === currentModelId);
    // The session model list is typed `JsonValue[]` and does not carry
    // reasoning-effort metadata, so capabilities come from the same
    // client-level catalog the settings page reads. The session list stays the
    // authority for WHICH models are selectable.
    const described = currentModelId ? await this.describeModel(currentModelId) : null;
    return {
      currentModelId,
      routingPending: current.modelId === 'auto' && current.pendingAutoTier !== undefined,
      sessionStatus: 'running',
      models: [...new Set(entries.filter(isSelectableModel).flatMap(model =>
        model.id === 'auto' ? ['auto', 'fusion'] : [model.id]))],
      supportedEfforts: described?.reasoningEfforts.length
        ? [...described.reasoningEfforts]
        : modelReasoningEfforts(active),
      supportedTiers: described
        ? described.contextTiers.map(tier => tier.id)
        : (hasLongContextTier(active) ? ['default', 'long_context'] : ['default']),
      capabilitiesKnown: !!described,
      effort: current.reasoningEffort !== undefined
        ? (current.reasoningEffort ?? null)
        : (this.opts.preserveSdkModel ? (this.liveSessionEffort ?? null) : (this.opts.reasoningEffort ?? null)),
      tier: current.contextTier !== undefined
        ? (current.contextTier ?? null)
        : (this.opts.preserveSdkModel ? (this.liveSessionTier ?? null) : (this.opts.contextTier ?? null)),
    };
  }

  /** Capability metadata for one model id, or null when the catalog is
   *  unavailable. A catalog failure must not break `/model`, so the caller
   *  falls back to whatever the session list carries. */
  private async describeModel(modelId: string): Promise<CopilotModelCatalogEntry | null> {
    try {
      const catalog = await (this.opts.listCopilotModels ?? getCopilotModelCatalog)();
      return catalog.find(entry => entry.id === modelId) ?? null;
    } catch (error) {
      this.flog.warn('copilot model catalog unavailable for /model', {
        modelId, error: error instanceof Error ? error.message : String(error),
      });
      return null;
    }
  }

  /** Capture live effort/tier before flipping `preserveSdkModel = true` so
   *  `modelState()` reflects in-session changes without overwriting the
   *  configured fallback in `this.opts`. */
  private recordLiveModelSelection(
    effort?: string | null,
    tier?: ContextTierLevel | null,
  ): void {
    if (!this.opts.preserveSdkModel) {
      if (this.liveSessionEffort === undefined) this.liveSessionEffort = this.opts.reasoningEffort ?? null;
      if (this.liveSessionTier === undefined) this.liveSessionTier = this.opts.contextTier ?? null;
    }
    this.opts.preserveSdkModel = true;
    if (effort !== undefined) this.liveSessionEffort = effort;
    if (tier !== undefined) this.liveSessionTier = tier;
  }

  /** Replace `this.sourceConfig` immutably after a live model or inference
   *  update so any already-captured Reviewer snapshot keeps its own reference
   *  while subsequent reviews see the live session's active settings. */
  private syncSourceConfig(patch: {
    model?: string;
    reasoningEffort?: SessionInferenceOptions['reasoningEffort'] | null;
    contextTier?: ContextTierLevel | null;
    autoTier?: NonNullable<NonNullable<CreateSessionOptions['github']>['capi']>['autoTier'] | null;
  }): void {
    const prev = this.sourceConfig;
    if (!prev) return;
    const next: CreateSessionOptions = { ...prev };
    if (patch.model !== undefined) next.model = patch.model;
    if (patch.reasoningEffort !== undefined || patch.contextTier !== undefined) {
      const inference: SessionInferenceOptions = { ...prev.inference };
      if (patch.reasoningEffort === null) delete inference.reasoningEffort;
      else if (patch.reasoningEffort !== undefined) inference.reasoningEffort = patch.reasoningEffort;
      if (patch.contextTier === null) delete inference.contextTier;
      else if (patch.contextTier !== undefined) inference.contextTier = patch.contextTier;
      if (Object.keys(inference).length > 0) next.inference = inference;
      else delete next.inference;
    }
    if (patch.autoTier !== undefined) {
      if (patch.autoTier) {
        next.github = { ...prev.github, capi: { ...prev.github?.capi, autoTier: patch.autoTier } };
      } else if (prev.github?.capi && 'autoTier' in prev.github.capi) {
        const { autoTier: _autoTier, ...capi } = prev.github.capi;
        if (Object.keys(capi).length > 0) {
          next.github = { ...prev.github, capi };
        } else {
          const { capi: _capi, ...github } = prev.github;
          if (Object.keys(github).length > 0) next.github = github;
          else delete next.github;
        }
      }
    }
    this.sourceConfig = next;
  }

  /** Switch this conversation's Copilot session to `modelId`, verifying the
   *  runtime actually honoured it. Selectability is checked against the same
   *  predicate the `/model` listing uses. */
  private async selectModel(
    session: CopilotSession, modelId: string, contextTier?: ContextTierLevel,
  ): Promise<CommandReply> {
    const catalog = await session.rpc.model.list();
    const sdkModel = modelId === 'fusion' ? 'auto' : modelId;
    if (!(catalog.list ?? []).some(model => isSelectableModel(model) && model.id === sdkModel))
      return { ok: false, text: `Unsupported or unavailable model: ${modelId}. No model change was made.` };
    let runtimeMessage: string | undefined;
    let described: CopilotModelCatalogEntry | null = null;
    let clearEffort = false;
    let appliedTier: ContextTierLevel | undefined;
    let clearTier = false;
    try {
      const current = await session.rpc.model.getCurrent();
      const tier = sdkModel === 'auto' ? undefined : contextTier ?? current.contextTier;
      const activeEffort = sdkModel === 'auto'
        ? undefined
        : current.reasoningEffort ?? this.sourceConfig?.inference?.reasoningEffort;
      const configuredTier = sdkModel === 'auto' ? undefined : this.sourceConfig?.inference?.contextTier;
      described = sdkModel !== 'auto' && (tier || activeEffort || configuredTier)
        ? await this.describeModel(modelId)
        : null;
      // Omitting the tier resets the target to its default window before any
      // later settings update, which can block an otherwise valid 1M switch.
      const supportedTier = tier && (!described || described.contextTiers.some(entry => entry.id === tier));
      clearEffort = !!activeEffort && !!described && !described.reasoningEfforts.includes(activeEffort);
      appliedTier = supportedTier ? tier : undefined;
      clearTier = !supportedTier && (
        Boolean(tier)
        || (!!configuredTier && !!described && !described.contextTiers.some(entry => entry.id === configuredTier))
      );
      if (clearEffort) {
        this.flog.info('clearing unsupported reasoningEffort during model switch', {
          sessionId: session.sessionId, requested: modelId, previousEffort: activeEffort,
          supportedEfforts: described?.reasoningEfforts ?? [],
        });
      }
      const outcome = await session.rpc.model.switchTo({
        modelId: sdkModel,
        ...(sdkModel === 'auto' ? { autoTier: modelId === 'fusion' ? 'hydrafusion' : null } : {}),
        ...(clearEffort ? { reasoningEffort: null } : {}),
        ...(supportedTier ? { contextTier: tier } : {}),
      });
      this.flog.info('model switch runtime outcome', {
        sessionId: session.sessionId, requested: modelId, outcome,
      });
      if (outcome.confirmation) return { ok: false, text:
        `Copilot requires compaction: ${outcome.confirmation.currentTokens} context tokens exceed the target limit of `
        + `${outcome.confirmation.targetLimit}. Use /compact first, or select a supported larger context tier.`,
      };
      runtimeMessage = outcome.message;
    } catch (error) {
      // Surface what the runtime said: the generic command-failure text hides
      // real causes such as the provider-registration conflict the CLI raises
      // after repeated switches in one session.
      const message = error instanceof Error ? error.message : String(error);
      this.flog.error('model switch rejected by runtime', { requested: modelId, error: message });
      return { ok: false, text: `Copilot refused to switch to ${modelId}: ${message}` };
    }
    const current = await session.rpc.model.getCurrent();
    const autoTier = current.pendingAutoTier !== undefined ? current.pendingAutoTier : current.autoTier;
    if (current.modelId !== sdkModel
      || sdkModel === 'auto' && (autoTier ?? null) !== (modelId === 'fusion' ? 'hydrafusion' : null)) {
      this.flog.warn('model switch did not take effect', { requested: modelId, current });
      return { ok: false, text: [
        `Copilot did not apply ${modelId}; it is still on ${current.modelId ?? 'an unknown model'}.`,
        runtimeMessage,
      ].filter(Boolean).join('\n\n') };
    }
    const syncedEffort = sdkModel === 'auto' || clearEffort
      ? null
      : (current.reasoningEffort as SessionInferenceOptions['reasoningEffort'] | undefined);
    const syncedTier = sdkModel === 'auto'
      ? null
      : appliedTier ?? (clearTier
        ? (current.contextTier && (!described || described.contextTiers.some(entry => entry.id === current.contextTier))
          ? current.contextTier
          : null)
        : current.contextTier);
    this.recordLiveModelSelection(syncedEffort, syncedTier);
    if (syncedTier !== undefined) this.recordActiveContextTier(syncedTier);
    this.syncSourceConfig({
      model: sdkModel,
      autoTier: sdkModel === 'auto' ? (modelId === 'fusion' ? 'hydrafusion' : null) : null,
      ...(syncedEffort !== undefined ? { reasoningEffort: syncedEffort } : {}),
      ...(syncedTier !== undefined ? { contextTier: syncedTier } : {}),
    });
    this.geminiToolTurnReplay?.setModel(current.modelId);
    this.recordActiveModel(current.modelId, autoTier);
    this.opts.onNativeModelSelected?.();
    this.flog.info('model switched by command', { model: modelId, current });
    return { ok: true, text: `Model set to ${modelId}.`
      + (sdkModel === 'auto' && current.pendingAutoTier !== undefined
        ? ' Routing preference is pending until the next Auto turn routes successfully.' : '') };
  }

  /** Apply reasoning effort / context tier to the LIVE session so the current
   *  chat takes them without a restart, and keep this worker's own view in
   *  sync. `null` clears an override back to the model default. Returns false
   *  when there is no session or the runtime refused. */
  async applySessionSettings(
    overrides: { reasoningEffort?: string | null; contextTier?: ContextTierLevel | null },
  ): Promise<boolean> {
    const session = this.session;
    if (!session) return false;
    const effort = overrides.reasoningEffort;
    const tier = overrides.contextTier;
    if (effort === undefined && tier === undefined) return true;
    try {
      const current = await session.rpc.model.getCurrent();
      if (!current.modelId) return false;
      await session.setModel(current.modelId, {
        ...(effort !== undefined
          ? { reasoningEffort: effort as unknown as SessionInferenceOptions['reasoningEffort'] }
          : {}),
        ...(tier !== undefined ? { contextTier: (tier ?? undefined) as SessionInferenceOptions['contextTier'] } : {}),
      });
      this.recordLiveModelSelection(effort, tier);
      if (tier !== undefined) this.recordActiveContextTier(tier);
      this.syncSourceConfig({
        model: current.modelId,
        ...(effort !== undefined
          ? { reasoningEffort: effort === null ? null : effort as SessionInferenceOptions['reasoningEffort'] }
          : {}),
        ...(tier !== undefined ? { contextTier: tier } : {}),
      });
      this.opts.onNativeModelSelected?.();
      this.flog.info('session settings applied live', {
        model: current.modelId, reasoningEffort: effort ?? null, contextTier: tier ?? null,
      });
      return true;
    } catch (error) {
      this.flog.warn('live session settings not applied', {
        error: error instanceof Error ? error.message : String(error),
      });
      return false;
    }
  }

  /** Teams-sized `/model` summary (current settings + what is selectable). */
  async modelSummary(scopeLabel?: string): Promise<CommandReply> {
    const state = await this.modelState();
    if (!state) return { ok: false, text: 'No active Copilot session. Send a normal message first.' };
    return {
      ok: true,
      markdown: true,
      text: renderModelSummary({ ...state, scopeLabel }),
      quickActions: buildModelQuickActions(state),
    };
  }

  async forkSession(name: string): Promise<string> {
    if (!this.session || this.isBusy()) throw new Error('Wait for the source session to become idle before forking.');
    const client = this.sourceClient ?? await (this.opts.clientFactory?.() ?? getOrCreateCopilotClient());
    if (!client.rpc?.sessions?.fork) throw new Error('Session fork is not supported by this Copilot runtime.');
    const sourceSessionId = this.session.sessionId;
    const configDirectory = this.currentConfigDirectory();
    const request = { sessionId: sourceSessionId, name };
    const result = configDirectory && !isDefaultConfigDirectory(configDirectory)
      ? await withCopilotSessionStore(configDirectory, store => store.rpc.sessions.fork(request))
      : await client.rpc.sessions.fork(request);
    if (!result.sessionId || result.sessionId === sourceSessionId)
      throw new Error('Copilot did not return an independent forked session.');
    this.flog.info('session forked', { sourceSessionId, forkSessionId: result.sessionId, configDirectory: configDirectory ?? null });
    return result.sessionId;
  }

  async runCommand(name: string, input: string, modelContextTier?: ContextTierLevel): Promise<CommandReply> {
    const session = this.session;
    if (!session) return { ok: false, text: 'No active Copilot session. Send a normal message first.' };
    if (name === 'btw' || name === 'ask') return this.askSideQuestion(input);
    if (name === 'todos') {
      if (input) return { ok: false, text: '/todos does not accept arguments.' };
      if (typeof session.rpc.plan?.readSqlTodosWithDependencies !== 'function') {
        this.flog.warn('session todo RPC unavailable', { sessionId: session.sessionId });
        return { ok: false, text: 'Session todos are not supported by this Copilot runtime.' };
      }
      try {
        const result = await session.rpc.plan.readSqlTodosWithDependencies();
        if (!result || !Array.isArray(result.rows) || result.rows.some(row => !row || typeof row !== 'object' || Array.isArray(row)
          || (row.title !== undefined && typeof row.title !== 'string')
          || (row.status !== undefined && typeof row.status !== 'string'))) {
          throw new Error('Unexpected session todo response shape.');
        }
        this.flog.info('session todos read', { sessionId: session.sessionId, count: result.rows.length });
        return {
          ok: true, preformatted: true,
          text: result.rows.length
            ? result.rows.map(row => `${row.status ?? '(status not set)'}: ${row.title ?? '(title not set)'}`).join('\n')
            : 'No todos reported for this session.',
        };
      } catch (error) {
        this.flog.error('session todo read failed', { sessionId: session.sessionId, error: error instanceof Error ? error.stack : String(error) });
        const unsupported = error && typeof error === 'object' && 'code' in error && error.code === -32601;
        return { ok: false, text: unsupported
          ? 'Session todos are not supported by this Copilot runtime.'
          : 'Could not read session todos. Check Twin client diagnostics.' };
      }
    }
    const catalog = await session.rpc.commands.list({
      includeBuiltins: true, includeSkills: false, includeClientCommands: false,
    });
    if (name === 'help') {
      return teamsCommandHelp(catalog.commands.filter(command => command.kind === 'builtin').map(command => command.name));
    }
    const command = catalog.commands.find(command => command.name === name && command.kind === 'builtin');
    if (!command) return { ok: false, text: `/${name} is not supported by this Copilot runtime.` };
    if (name === 'autopilot' || name === 'plan') {
      if (this.isBusy()) return { ok: false, text: 'Wait for the current turn to finish before switching modes.' };
      const current = await session.rpc.mode.get();
      if (name === 'plan') {
        if (this.opts.agentMode === 'shell' || (current !== 'interactive' && current !== 'autopilot' && current !== 'plan'))
          return { ok: false, text: '/plan only switches between plan, interactive, and autopilot modes.' };
        const mode = current === 'plan' ? this.modeBeforePlan ?? 'interactive' : 'plan';
        await this.applyNativeMode(session, mode, current);
        this.initialAgentMode ??= current;
        this.opts.agentMode = mode;
        this.modeBeforePlan = current === 'plan' ? undefined : current;
        this.lastActivityAt = this.now();
        return { ok: true, text: `Current mode: ${mode}.` };
      }
      if ((current !== 'interactive' && current !== 'autopilot') || this.opts.agentMode === 'shell')
        return { ok: false, text: '/autopilot only switches between interactive and autopilot modes.' };
      const mode = current === 'autopilot' ? 'interactive' : 'autopilot';
      await this.applyNativeMode(session, mode);
      this.initialAgentMode ??= current;
      this.opts.agentMode = mode;
      this.lastActivityAt = this.now();
      return { ok: true, text: `Current mode: ${mode}.` };
    }
    if (this.isBusy() && !command.allowDuringAgentExecution)
      return { ok: false, text: 'Conversation is busy. Wait for the current work to finish.' };
    // `/model <id>` goes straight to the typed model API. The slash command is
    // a terminal-picker front end: with an id it returns `completed` without
    // switching anything, so routing through it silently did nothing.
    if (name === 'model') return input ? this.selectModel(session, input, modelContextTier) : this.modelSummary();
    let result;
    try {
      result = await session.rpc.commands.invoke({ name, input });
    } catch (error) {
      this.flog.error('native command failed', { name, error: error instanceof Error ? error.stack : String(error) });
      const message = error instanceof Error ? error.message : '';
      if (message.includes('Nothing to compact.')) return { ok: false, text: 'Nothing to compact.' };
      if (message.includes('Unknown slash command:')) return { ok: false, text: `/${name} is not supported by this Copilot runtime.` };
      throw error;
    }
    const attachNativeQuickActions = (reply: CommandReply): CommandReply => {
      if (!reply.ok) return reply;
      if (name === 'session') return { ...reply, quickActions: buildSessionQuickActions(input) };
      if (name === 'context') return { ...reply, quickActions: buildContextQuickActions() };
      return reply;
    };
    if (result.kind === 'text') {
      const text = stripVTControlCharacters(result.text);
      if (result.markdown) return attachNativeQuickActions({ ok: true, text, markdown: true });
      return attachNativeQuickActions({ ok: true, text, preformatted: true });
    }
    if (result.kind === 'completed') return attachNativeQuickActions({ ok: true, text: result.message ?? 'Command completed.' });
    if (result.kind === 'select-subcommand') return attachNativeQuickActions({
      ok: true, text: [result.title, ...result.options.map(option => `${option.name} - ${option.description}`)].join('\n'),
    });
    // SDK 1.0.21 added model-specific result kinds. Without these, `/model <id>`
    // (now `set-model`) and bare `/model` (now a `show-dialog` model picker)
    // fell through to the generic "unsupported interaction" reply.
    if (result.kind === 'set-model') {
      // `set-model` is an instruction TO the host: the runtime decided which
      // model to use but does not switch the session itself, so invoking the
      // command alone leaves `getCurrent()` on the old model.
      const before = await session.rpc.model.getCurrent();
      const activeEffort = result.model === 'auto' || result.reasoningEffort
        ? undefined
        : before.reasoningEffort ?? this.sourceConfig?.inference?.reasoningEffort;
      const configuredTier = result.model === 'auto' ? undefined : this.sourceConfig?.inference?.contextTier;
      const described = result.model !== 'auto' && (activeEffort || configuredTier)
        ? await this.describeModel(result.model)
        : null;
      const clearEffort = !!activeEffort && !!described && !described.reasoningEfforts.includes(activeEffort);
      await session.setModel(result.model, {
        ...(result.reasoningEffort
          ? { reasoningEffort: result.reasoningEffort as SessionInferenceOptions['reasoningEffort'] }
          : clearEffort ? { reasoningEffort: null as unknown as SessionInferenceOptions['reasoningEffort'] } : {}),
        ...(result.autoTier ? { autoTier: result.autoTier } : {}),
      });
      const current = await session.rpc.model.getCurrent();
      if (current.modelId !== result.model) {
        this.flog.warn('model switch did not take effect', { requested: result.model, current: current.modelId });
        return { ok: false, text: `Copilot did not apply ${result.model}; it is still on ${current.modelId ?? 'an unknown model'}.` };
      }
      const syncedEffort = result.model === 'auto' || clearEffort
        ? null
        : (result.reasoningEffort ?? current.reasoningEffort) as SessionInferenceOptions['reasoningEffort'] | undefined;
      const clearTier = result.model === 'auto'
        || (!!configuredTier && !!described && !described.contextTiers.some(entry => entry.id === configuredTier));
      const syncedTier = result.model === 'auto'
        ? null
        : current.contextTier ?? (clearTier ? null : undefined);
      this.recordLiveModelSelection(syncedEffort, syncedTier);
      if (syncedTier !== undefined) this.recordActiveContextTier(syncedTier);
      this.syncSourceConfig({
        model: result.model,
        autoTier: result.model === 'auto' ? (result.autoTier ?? null) : null,
        ...(syncedEffort !== undefined ? { reasoningEffort: syncedEffort } : {}),
        ...(syncedTier !== undefined ? { contextTier: syncedTier } : {}),
      });
      this.geminiToolTurnReplay?.setModel(current.modelId);
      this.recordActiveModel(
        current.modelId,
        current.pendingAutoTier !== undefined ? current.pendingAutoTier : (current.autoTier ?? result.autoTier),
      );
      this.opts.onNativeModelSelected?.();
      this.flog.info('model switched by command', { model: result.model, effort: result.reasoningEffort ?? null });
      const details = [
        ...(result.reasoningEffort ? [`effort ${result.reasoningEffort}`] : []),
        ...(result.scope ? [`scope ${result.scope}`] : []),
      ];
      return { ok: true, markdown: true, text: [
        `Model set to ${result.model}${details.length ? ` (${details.join(', ')})` : ''}.`,
        ...(result.warning ? ['', result.warning] : []),
      ].join('\n') };
    }
    if (result.kind === 'show-dialog') {
      if (result.dialog?.kind === 'model-picker') return this.modelSummary();
      this.flog.warn('unsupported native command result', { name, kind: result.kind });
      return { ok: false, text: 'This command opens a Copilot dialog that Teams cannot display. No prompt was sent to the model.' };
    }
    if (result.kind === 'add-timeline-entry')
      return { ok: false, text: 'This command only writes a Copilot CLI timeline entry, which Teams does not show. No prompt was sent to the model.' };
    if (result.kind === 'set-plan-model')
      return { ok: false, text: 'Plan-mode model selection is not supported in Teams. No prompt was sent to the model.' };
    this.flog.warn('unsupported native command result', { name, kind: result.kind });
    return { ok: false, text: 'This command requires a Copilot interaction that Teams does not support. No prompt was sent to the model.' };
  }

  private async askSideQuestion(question: string): Promise<CommandReply> {
    const session = this.session;
    if (!question.trim()) return { ok: false, markdown: true, text:
      'In this thread, choose this bot\'s `btw` entry from the Teams slash-command menu and enter your question. '
      + 'For example: `/btw What does the last answer mean?`\n\n'
      + 'The answer returns here without interrupting the main task. Side questions cannot use tools or remember earlier side questions. '
      + 'The native command question and answer are private to you. Do not send an ordinary @mention message to start a side question. '
      + 'Command records and diagnostics are still retained.' };
    if (!session || this.done) return { ok: false, text: 'No active Copilot session. Send a normal message first.' };
    if (typeof session.rpc.ui?.ephemeralQuery !== 'function')
      return { ok: false, text: 'Side questions are not supported by this Copilot runtime.' };
    if (this.sideQuestion) return { ok: false, text: 'A side question is still running. Wait for it to finish before asking another.' };
    const query = Promise.resolve().then(async (): Promise<CommandReply> => {
      try {
        const result = await session.rpc.ui.ephemeralQuery({ question });
        if (this.done || this.session !== session)
          return { ok: false, text: 'The conversation session changed. The old side-question answer was discarded.' };
        const answer = typeof result?.answer === 'string' ? stripVTControlCharacters(result.answer) : '';
        if (!answer.trim())
          throw new Error('Copilot returned an empty or invalid side-question answer.');
        return { ok: true, text: answer, markdown: true };
      } catch (error) {
        this.flog.error('side question failed', { sessionId: session.sessionId,
          error: error instanceof Error ? error.stack : String(error) });
        const unsupported = error && typeof error === 'object' && 'code' in error && error.code === -32601;
        return { ok: false, text: unsupported
          ? 'Side questions are not supported by this Copilot runtime.'
          : 'The side question failed. Retry using this bot\'s btw entry in the Teams command menu. No ordinary prompt was sent to the main task.' };
      }
    }).finally(() => {
      if (this.sideQuestion === query) this.sideQuestion = null;
    });
    this.sideQuestion = query;
    const timeoutMs = 110_000;
    let timer: ReturnType<typeof setTimeout> | undefined;
    try {
      return await Promise.race([query, new Promise<CommandReply>(resolve => {
        timer = this.setTimer(() => {
          this.flog.warn('side question timed out', { sessionId: session.sessionId, timeoutMs });
          resolve({
            ok: false,
            text: `The side question timed out after ${Math.round(timeoutMs / 1000)}s. It may still be running; its late answer will not be delivered. `
              + 'Side questions on large contexts or high reasoning effort can exceed this synchronous command limit — '
              + 'try /compact to shrink context, lower reasoning effort via /model, or ask a shorter question once it finishes.',
          });
        }, timeoutMs);
      })]);
    } finally {
      if (timer !== undefined) this.clearTimer(timer);
    }
  }

  /** Abort the turn currently being generated, if any. Unlike shutdown() this
   *  keeps the session alive so the next queued (or a fresh user) turn can
   *  still proceed — the SDK emits an idle event with `aborted:true`, which our
   *  event handler treats as a normal turn boundary (clears turnInFlight and
   *  drains the queue). Returns true if a turn was in flight and we issued the
   *  abort, false if the session was idle / not yet created. */
  async abortCurrentTurn(): Promise<boolean> {
    this.endReviewTurn();
    this.opts.outboundRetry?.cancel();
    if (!this.isTurnInFlight()) return false;
    const generation = this.dispatcher.currentGeneration();
    const session = this.session;
    if (!session) {
      if (generation !== undefined) await this.finishTurn(true, generation);
      return true;
    }

    this.flog.warn('abortCurrentTurn requested');
    void this.opts.nativeElicitations?.clearSession(
      this.opts.conversationId,
      session.sessionId,
      'Turn stopped by user.',
      this.elicitationEpoch,
    );
    try {
      await this.withControlRpcTimeout(session.abort(), 'session.abort');
    } catch (err) {
      this.flog.warn('session.abort threw', { err: (err as Error).message });
      return false;
    }
    return true;
  }

  cancelQueuedTurn(eventId: string): boolean {
    const removed = this.dispatcher.removeQueued(eventId);
    if (removed) this.notifyMessagesCanceled([eventId]);
    return removed;
  }

  stopGuardedTurn(receivedAtMs?: number): Promise<GuardedStopResult> {
    const generation = this.dispatcher.currentGeneration();
    if (generation !== undefined && this.guardedStopInFlight?.generation === generation) {
      return this.guardedStopInFlight.promise;
    }
    const promise = this.executeGuardedStop(generation, receivedAtMs);
    if (generation !== undefined) {
      this.guardedStopInFlight = { generation, promise };
      void promise.then(
        () => {
          if (this.guardedStopInFlight?.promise === promise) {
            this.guardedStopInFlight = null;
            if (this.guardedStopTerminal?.generation === generation) {
              this.guardedStopTerminal = null;
            }
          }
        },
        () => {
          if (this.guardedStopInFlight?.promise === promise) {
            this.guardedStopInFlight = null;
            if (this.guardedStopTerminal?.generation === generation) {
              this.guardedStopTerminal = null;
            }
          }
        },
      );
    }
    return promise;
  }

  private async executeGuardedStop(
    generation: number | undefined,
    receivedAtMs?: number,
  ): Promise<GuardedStopResult> {
    if ((generation === undefined || this.dispatcher.isFinishing())
      && (this.nativeSdkTurnInFlight || !this.dispatcher.isFinishing() && this.sdkTurnInFlight)) {
      const ordinaryQueueDepth = this.dispatcher.queueDepth();
      const activeEventIdsScheduledForCancel = [...this.nativeSteeredEventIds];
      const stopped = await this.abortCurrentTurn();
      if (stopped && activeEventIdsScheduledForCancel.length > 0) this.nativeGuardedStop = true;
      return {
        active: true, stopped, abortIssued: stopped, abortCount: stopped ? 1 : 0,
        canceledBufferedEventIds: [],
        activeEventIdsScheduledForCancel: stopped ? activeEventIdsScheduledForCancel : [],
        ordinaryQueueDepth,
      };
    }
    if (
      generation === undefined
      || !this.dispatcher.isActive()
      || this.dispatcher.isFinishing()
    ) {
      return {
        active: false,
        stopped: false,
        abortIssued: false,
        abortCount: 0,
        canceledBufferedEventIds: [],
        activeEventIdsScheduledForCancel: [],
        ordinaryQueueDepth: this.dispatcher.queueDepth(),
      };
    }

    const cutoffOpener = this.dispatcher.currentItem();
    if (cutoffOpener) {
      this.guardedStopCutoff = {
        generation,
        receivedAtMs: receivedAtMs ?? this.now(),
        opener: {
          aadId: cutoffOpener.meta?.actorAadId,
          mri: cutoffOpener.meta?.actorMri,
          source: cutoffOpener.meta?.source,
          sponsored: Boolean(cutoffOpener.meta?.sponsoredInvitationId),
        },
      };
    }
    let resolveTerminal!: (error: Error) => void;
    const terminalPromise = new Promise<Error>((resolve) => {
      resolveTerminal = resolve;
    });
    this.guardedStopTerminal = {
      generation,
      error: null,
      completion: null,
      promise: terminalPromise,
      resolve: resolveTerminal,
    };
    const opener = this.openerSendLifecycle.get(generation);
    const openerState = opener?.state ?? (this.session ? 'acknowledged' : 'creating');
    this.endReviewTurn();
    this.guardedStopGeneration = generation;
    this.guardedStopPhase = openerState === 'creating'
      ? 'creating'
      : openerState === 'sending'
        ? 'first-abort'
        : 'single-abort';
    this.deferredGuardedStopIdle = null;

    const startupCandidates = this.dispatcher.takeQueuedGuardedCandidates();
    const startupIds = startupCandidates
      .map((item) => item.eventId)
      .filter((id): id is string => !!id);
    this.notifyMessagesCanceled(startupIds);
    const canceledBufferedEventIds = Array.from(new Set(startupIds));
    const activeEventIds = this.dispatcher.currentConsumedEventIds();
    const ordinaryQueueDepth = this.dispatcher.queueDepth();

    if (openerState === 'creating' || !this.session) {
      if (opener) {
        opener.state = 'canceled';
        opener.resolve('canceled');
      }
      await this.finishTurn(true, generation);
      return {
        active: true,
        stopped: true,
        abortIssued: false,
        abortCount: 0,
        canceledBufferedEventIds,
        activeEventIdsScheduledForCancel: activeEventIds,
        ordinaryQueueDepth,
      };
    }

    if (openerState === 'sending' && opener) {
      let abortCount: 0 | 1 | 2 = 0;
      const firstAbort = await this.awaitGuardedAbort(generation);
      if (firstAbort.kind === 'terminal') {
        return this.terminalGuardedStopResult(
          generation,
          canceledBufferedEventIds,
          ordinaryQueueDepth,
          abortCount,
          firstAbort.error,
        );
      }
      if (firstAbort.kind === 'rejected') {
        if (opener.state === 'rejected') {
          await this.finishTurn(true, generation);
          return {
            active: true,
            stopped: true,
            abortIssued: false,
            abortCount,
            canceledBufferedEventIds,
            activeEventIdsScheduledForCancel: activeEventIds,
            ordinaryQueueDepth,
          };
        }
        return this.failGuardedStop(
          generation,
          canceledBufferedEventIds,
          ordinaryQueueDepth,
          abortCount,
          firstAbort.error,
          opener.state === 'acknowledged',
        );
      }
      abortCount = 1;
      this.guardedStopPhase = 'awaiting-opener';
      const settlement = await Promise.race([
        opener.promise,
        this.guardedStopTerminal!.promise.then(() => 'terminal' as const),
      ]);
      if (settlement === 'terminal') {
        return this.terminalGuardedStopResult(
          generation,
          canceledBufferedEventIds,
          ordinaryQueueDepth,
          abortCount,
          this.guardedStopTerminal?.error ?? new Error('Copilot session ended'),
        );
      }
      if (settlement === 'rejected' || settlement === 'canceled') {
        await this.finishTurn(true, generation);
        return {
          active: true,
          stopped: true,
          abortIssued: true,
          abortCount,
          canceledBufferedEventIds,
          activeEventIdsScheduledForCancel: activeEventIds,
          ordinaryQueueDepth,
        };
      }

      this.deferredGuardedStopIdle = null;
      this.guardedStopPhase = 'second-abort';
      const secondAbort = await this.awaitGuardedAbort(generation);
      if (secondAbort.kind === 'terminal') {
        return this.terminalGuardedStopResult(
          generation,
          canceledBufferedEventIds,
          ordinaryQueueDepth,
          abortCount,
          secondAbort.error,
        );
      }
      if (secondAbort.kind === 'rejected') {
        return this.failGuardedStop(
          generation,
          canceledBufferedEventIds,
          ordinaryQueueDepth,
          abortCount,
          secondAbort.error,
          true,
        );
      }
      abortCount = 2;
      await this.releaseGuardedStopIdle(generation);
      return {
        active: true,
        stopped: true,
        abortIssued: true,
        abortCount,
        canceledBufferedEventIds,
        activeEventIdsScheduledForCancel: activeEventIds,
        ordinaryQueueDepth,
      };
    }

    let abortCount: 0 | 1 | 2 = 0;
    this.guardedStopPhase = 'single-abort';
    const abort = await this.awaitGuardedAbort(generation);
    if (abort.kind === 'terminal') {
      return this.terminalGuardedStopResult(
        generation,
        canceledBufferedEventIds,
        ordinaryQueueDepth,
        abortCount,
        abort.error,
      );
    }
    if (abort.kind === 'rejected') {
      return this.failGuardedStop(
        generation,
        canceledBufferedEventIds,
        ordinaryQueueDepth,
        abortCount,
        abort.error,
        false,
      );
    }
    abortCount = 1;
    await this.releaseGuardedStopIdle(generation);
    return {
      active: true,
      stopped: true,
      abortIssued: true,
      abortCount,
      canceledBufferedEventIds,
      activeEventIdsScheduledForCancel: activeEventIds,
      ordinaryQueueDepth,
    };
  }

  // ── internals ──────────────────────────────────────────────────────────

  private resolveCreditIdentity(meta?: TurnMeta): string | null {
    if (meta?.source === 'system' && (meta.sessionMessageTargetId
      || meta.scenario === PEER_CREATION_FAILURE_SCENARIO || meta.scenario === NATIVE_SCHEDULE_SCENARIO)) {
      const identityId = meta.creditIdentityId;
      return identityId && (AAD_OBJECT_ID_PATTERN.test(identityId) || BOT_USER_ID_PATTERN.test(identityId)) ? identityId : null;
    }
    if (meta?.source === 'bot' && meta.actorBotId) {
      if (meta.sponsoredInvitationId && meta.sponsoredPayerAadId && AAD_OBJECT_ID_PATTERN.test(meta.sponsoredPayerAadId)) {
        return meta.sponsoredPayerAadId.toLowerCase();
      }
      const identityId = `bot:${meta.actorBotId.toLowerCase()}`;
      return BOT_USER_ID_PATTERN.test(identityId) ? identityId : null;
    }
    if (meta?.source === 'web-ui') {
      if (meta.actorBotId) {
        const identityId = `bot:${meta.actorBotId.toLowerCase()}`;
        return BOT_USER_ID_PATTERN.test(identityId) ? identityId : null;
      }
      const identityId = meta.actorAadId?.toLowerCase();
      return identityId && (AAD_OBJECT_ID_PATTERN.test(identityId) || BOT_USER_ID_PATTERN.test(identityId))
        ? identityId : null;
    }
    if (meta?.source === 'teams' && meta?.actorAadId
      && AAD_OBJECT_ID_PATTERN.test(meta.actorAadId)) {
      return meta.actorAadId.toLowerCase();
    }
    if (meta?.source === 'schedule' && this.opts.ownerAadId && AAD_OBJECT_ID_PATTERN.test(this.opts.ownerAadId)) {
      return this.opts.ownerAadId.toLowerCase();
    }
    return null;
  }

  private enforceCreditAdmission(identityId: string | null, meta?: TurnMeta): void {
    // Caller-initiated turns must fail closed if identity is missing once limits exist;
    // host-internal deliveries (twin-subagent, diagnosis-result, unattributed system/tui)
    // only gate when they carry a resolved billing identity.
    if (identityId !== null || ['teams', 'bot', 'web-ui'].includes(meta?.source ?? '')) {
      this.opts.checkCreditAdmission?.(identityId);
    }
  }

  private canShareTurn(original?: TurnMeta, incoming?: TurnMeta): boolean {
    // Sponsored Peer reply runs are isolated in both directions (#613).
    if (original?.sponsoredInvitationId || incoming?.sponsoredInvitationId) return false;
    // System feedback has a different native completion contract from user input.
    if (original?.source === 'system' && original.scenario !== NATIVE_SCHEDULE_SCENARIO
      || incoming?.source === 'system') return false;
    if (!this.toolGate || this.opts.allCallersUnrestricted?.() === true) return true;
    if (this.opts.sameToolPermissions?.(original, incoming) === true) return true;
    return incoming?.source === original?.source && (incoming?.actorBotId
      ? incoming.actorBotId === original?.actorBotId
      : !!incoming?.actorAadId && incoming.actorAadId === original?.actorAadId);
  }

  private async openTurn(
    turn: DispatchedMessage<TurnMeta, TurnAttachment>,
    generation: number,
  ): Promise<void> {
    if (this.done) return;
    this.opts.outboundRetry?.reset();
    this.beginReviewTurn();
    this.retryCompletionHandled = undefined;
    const identityId = this.resolveCreditIdentity(turn.meta);
    this.turnTelemetry = this.opts.onTurnCredits && identityId
      ? {
          identityId,
          ...(turn.meta?.sponsoredInvitationId ? { invitationId: turn.meta.sponsoredInvitationId } : {}),
          ...(turn.meta?.sponsoredActualSenderId ? { actualSenderId: turn.meta.sponsoredActualSenderId } : {}),
          turnId: randomUUID(),
          startedAt: Date.now(), creditNano: 0, complete: true, seen: false, idle: false,
        }
      : null;
    if (this.opts.onTurnCredits && !this.turnTelemetry) {
      this.flog.warn('turn credit omitted: no stable caller identity', { eventId: turn.eventId });
    }
    let resolveOpener!: (state: 'acknowledged' | 'rejected' | 'canceled') => void;
    const opener: OpenerSendLifecycle = {
      state: 'creating',
      promise: new Promise((resolve) => {
        resolveOpener = resolve;
      }),
      resolve: (state) => {
        resolveOpener(state);
      },
    };
    this.openerSendLifecycle.set(generation, opener);
    this.observedUserMessageIds.clear();
    this.pendingImmediateDeliveries.clear();
    this.clearDeferredImmediateDeliveryIdle();
    let prompt = turn.text;
    this.completedTurnBoundary = undefined;
    if (this.opts.shouldDeferForWorkingHours?.(turn)) {
      opener.state = 'canceled';
      opener.resolve('canceled');
      this.flog.info('[msg-flow] opener deferred for working hours before turn start', {
        eventId: turn.eventId ?? null,
        generation,
      });
      await this.finishTurn(true, generation);
      return;
    }
    try { this.opts.onTurnStart?.(turn.meta); } catch (err) {
      this.flog.error('onTurnStart threw', { err: (err as Error).message });
    }
    try {
      this.enforceCreditAdmission(identityId, turn.meta);
      let session = await this.ensureSession(true, turn.meta?.sessionMessageTargetId);
      if (turn.meta?.sessionMessageTargetId && session.sessionId !== turn.meta.sessionMessageTargetId)
        throw new Error('Destination session changed before message delivery.');
      const needsContext = !!this.opts.getSessionContext && this.newContextSessionId === session.sessionId
        && this.contextSessionId !== session.sessionId;
      if (needsContext) {
        const context = await this.opts.getSessionContext!();
        if (context) prompt = `${context}\n\n${prompt}`;
      }
      if (
        opener.state === 'canceled'
        || this.done
        || !this.dispatcher.canSendOpener(generation)
      ) {
        return;
      }
      if (this.opts.shouldDeferForWorkingHours?.(turn)) {
        opener.state = 'canceled';
        opener.resolve('canceled');
        this.flog.info('[msg-flow] opener deferred for working hours before SDK submit', {
          eventId: turn.eventId ?? null,
          generation,
        });
        await this.finishTurn(true, generation);
        return;
      }
      const attachments = turn.attachments;
      this.enforceCreditAdmission(identityId, turn.meta);
      if (turn.eventId) {
        this.opts.beforeSdkSubmit?.([turn.eventId], session.sessionId, turn.coalesceKey ? [turn.eventId] : []);
      }
      this.flog.info('[msg-flow] opener send start', {
        eventId: turn.eventId ?? null,
        generation,
        promptLen: prompt.length,
        attachments: attachments?.length ?? 0,
      });
      // Fire-and-forget. The promise resolves when the message is queued
      // upstream; the actual turn completes asynchronously and we observe
      // it via the `assistant.idle` event in handleSessionEvent.
      opener.state = 'sending';
      const sent = this.sendWithInputContext(session,
        {
          prompt,
          ...(turn.meta?.sessionMessageTargetId ? { source: SESSION_MESSAGE_INPUT_SOURCE }
            : turn.meta?.source === 'system' ? { source: 'system' as const } : {}),
          ...(attachments && attachments.length > 0 ? { attachments } : {}),
          ...(this.opts.agentMode ? { agentMode: this.opts.agentMode } : {}),
        },
      );
      const binding = this.callOrigins?.bind(turn.meta, sent);
      const messageId = await sent;
      if (binding) await binding;
      this.recordSdkInputAcknowledgement(turn.eventId ? [turn.eventId] : [], session.sessionId, messageId);
      if (needsContext) this.contextSessionId = session.sessionId;
      if (this.dispatcher.currentGeneration() === generation) this.activeRequestIds.add(messageId);
      const ackNow = this.now();
      opener.messageId = messageId;
      opener.sessionId = session.sessionId;
      opener.sessionEpoch = this.sessionEpoch;
      opener.acknowledgedAtMs = ackNow;
      if (this.observedUserMessageIds.has(messageId)) opener.consumedAtMs = ackNow;
      opener.state = 'acknowledged';
      opener.resolve('acknowledged');
      if (this.guardedStopGeneration === generation) return;
      if (this.done || !this.dispatcher.canSendOpener(generation)) {
        this.flog.warn('[msg-flow] ignored stale opener ack', {
          eventId: turn.eventId ?? null,
          generation,
          activeGeneration: this.dispatcher.currentGeneration() ?? null,
          messageId,
          sessionId: session.sessionId,
          sessionEpoch: this.sessionEpoch,
        });
        return;
      }
      this.flog.info('[msg-flow] opener send ack', {
        eventId: turn.eventId ?? null,
        generation,
        messageId,
        sessionId: session.sessionId,
        sessionEpoch: this.sessionEpoch,
      });
      this.dispatcher.markOpenerReady(generation);
    } catch (err) {
      const raw = (err as Error).message;
      opener.state = 'rejected';
      opener.resolve('rejected');
      if (this.guardedStopGeneration === generation) return;
      if (this.done || !this.dispatcher.canSendOpener(generation)) {
        this.flog.warn('[msg-flow] ignored stale opener failure', {
          eventId: turn.eventId ?? null,
          generation,
          activeGeneration: this.dispatcher.currentGeneration() ?? null,
          err: raw,
        });
        return;
      }
      const { errorCode, statusCode, providerErrorCode } = extractSdkErrorMetadata(err);
      const { replyText, hint, suppressedForNonOwner } = this.formatTurnFailureReply(
        `Sorry — Copilot couldn't take this turn. `,
        raw,
        turn.meta,
        null,
        errorCode,
        statusCode,
        { providerErrorCode },
      );
      this.flog.error('session.send / createSession failed', {
        err: raw,
        remapped: remapToUserError(raw),
        ...(hint ? { recoveryHintAppended: true } : {}),
        ...(suppressedForNonOwner ? { nonOwnerAuthReplyIsolated: true } : {}),
      });
      if (turn.eventId) {
        try {
          this.opts.onMessageFailed?.(turn.eventId, err as Error, turn.meta);
        } catch (callbackErr) {
          this.flog.error('onMessageFailed threw for opener', {
            eventId: turn.eventId,
            err: (callbackErr as Error).message,
          });
        }
      }
      // Start the visible error before finalization; finishTurn immediately
      // marks the dispatcher as finishing, then its reply-drain barrier awaits
      // this callback before clearing the turn.
      void this.reportTurnFailure(
        replyText,
        turn.meta,
        turn.eventId,
      );
      // Mirror the idle event's "turn finished" semantics so the orchestrator
      // dequeues the pending event and we can move on to the next turn.
      await this.finishTurn(false, generation);
    }
    // The active turn stays open until a valid SDK idle/error boundary.
  }

  private startImmediateSend(
    turn: DispatchedMessage<TurnMeta, TurnAttachment>,
    generation: number | undefined,
  ): void {
    const profile: 'open' | 'guarded' = turn.admission.steeringProfile === 'guarded' ? 'guarded' : 'open';
    if (generation === undefined && turn.eventId && !this.nativeSteeredEventIds.includes(turn.eventId)) {
      this.nativeSteeredEventIds.push(turn.eventId);
    }
    const tracker = this.registerImmediateSend(turn, generation, profile);
    void this.sendImmediateToSdk(turn, generation, profile).then(
      () => tracker.settle({ ok: true }),
      (error: unknown) => tracker.settle({
        ok: false,
        error: error instanceof Error ? error : new Error(String(error)),
      }),
    );
  }

  private registerImmediateSend(
    turn: DispatchedMessage<TurnMeta, TurnAttachment>,
    generation: number | undefined,
    profile: 'open' | 'guarded',
  ): {
    tracked: Promise<ImmediateSendResult>;
    settle: (result: ImmediateSendResult) => void;
  } {
    let settle!: (result: ImmediateSendResult) => void;
    const tracked = new Promise<ImmediateSendResult>((resolve) => {
      settle = resolve;
    });
    this.immediateSendPromises.add(tracked);
    this.immediateSendMeta.set(tracked, { turn, generation, profile });
    void tracked.then((result) => this.settleImmediateSend(tracked, result));
    this.flog.info('[msg-flow] immediate send start', {
      profile,
      generation: generation ?? null,
      eventId: turn.eventId ?? null,
      inFlightImmediateCount: this.immediateCount(generation),
      attachmentCount: turn.attachments?.length ?? 0,
    });
    return { tracked, settle };
  }

  private async sendImmediateToSdk(
    turn: DispatchedMessage<TurnMeta, TurnAttachment>,
    generation: number | undefined,
    profile: 'open' | 'guarded',
  ): Promise<string> {
    const session = this.session;
    if (!session) {
      throw new Error('Copilot session is not ready for immediate input');
    }
    if (turn.meta?.sessionMessageTargetId
      && turn.meta.sessionMessageTargetId !== session.sessionId)
      throw new Error('Destination session changed before immediate message delivery.');
    if (this.opts.shouldDeferForWorkingHours?.(turn)) {
      this.flog.info('[msg-flow] immediate steering deferred for working hours before SDK submit', {
        profile,
        generation: generation ?? null,
        eventId: turn.eventId ?? null,
        deferredCount: 1,
      });
      return '';
    }
    const attachments = turn.attachments ?? [];
    const immediateIds = turn.eventId ? [turn.eventId] : [];
    const requiredImmediateIds = turn.eventId && turn.coalesceKey ? [turn.eventId] : [];
    try {
      if (immediateIds.length > 0) this.opts.beforeSdkSubmit?.(immediateIds, session.sessionId, requiredImmediateIds);
      const sent = this.sendWithInputContext(session, {
        prompt: turn.text,
        ...(attachments.length > 0 ? { attachments } : {}),
        mode: 'immediate',
        ...(turn.meta?.sessionMessageTargetId ? { source: SESSION_MESSAGE_INPUT_SOURCE } : {}),
        ...(this.opts.agentMode ? { agentMode: this.opts.agentMode } : {}),
      });
      const binding = this.callOrigins?.bind(turn.meta, sent);
      const messageId = await sent;
      if (generation !== undefined ? this.dispatcher.currentGeneration() === generation : this.sdkTurnInFlight) {
        this.activeRequestIds.add(messageId);
        if (messageId && !this.observedUserMessageIds.has(messageId)) {
          this.pendingImmediateDeliveries.set(messageId, { generation, eventId: turn.eventId });
        }
      }
      if (binding) await binding;
      this.recordSdkInputAcknowledgement(immediateIds, session.sessionId, messageId);
      this.flog.info('[msg-flow] immediate send ack', {
        profile,
        generation: generation ?? null,
        eventId: turn.eventId ?? null,
        messageId,
        attachmentCount: attachments.length,
      });
      return messageId;
    } catch (err) {
      const raw = (err as Error).message;
      const remapped = remapToUserError(raw);
      this.flog.error('[msg-flow] immediate send failed', {
        profile,
        generation: generation ?? null,
        eventId: turn.eventId ?? null,
        attachmentCount: attachments.length,
        result: 'failure',
        err: raw,
        remapped,
      });
      throw err;
    }
  }

  private retireContaminatedSession(session: CopilotSession): void {
    if (this.session !== session) return;
    this.unsubscribe?.();
    this.unsubscribe = null;
    this.turnRecovery = {};
    this.session = null;
    this.sessionReady = false;
    this.superSourceAttached = false;
    this.pendingSuperTurn = false;
    this.sessionPromise = null;
    this.toolOriginSession = undefined;
    this.resetWorkiqTimeoutRetryState(true);
    void session.disconnect().catch(() => undefined);
  }

  private invalidateClosedSession(session: CopilotSession, error: unknown): void {
    if (this.session !== session || !isClosedConnectionError(error)) return;
    this.flog.warn('SDK session connection closed; next deliberate turn will reattach without replay', {
      sessionId: session.sessionId, err: (error as Error).message,
    });
    this.unsubscribe?.();
    this.unsubscribe = null;
    this.resetWorkiqTimeoutRetryState(true);
    this.turnRecovery = {};
    this.session = null;
    this.sessionReady = false;
    this.superSourceAttached = false;
    this.pendingSuperTurn = false;
    this.sessionPromise = null;
    this.toolOriginSession = undefined;
    this.opts.resumeSessionId = session.sessionId;
    this.opts.preserveSdkModel = true;
    this.nativeSdkTurnInFlight = false;
    this.sdkTurnInFlight = false;
    this.nativeGuardedStop = false;
    this.activeNativeScheduleCaller = undefined;
    this.pendingImmediateDeliveries.clear();
    this.observedSessionDeliverySignals = false;
    this.clearDeferredImmediateDeliveryIdle();
  }

  private async sendWithInputContext(session: CopilotSession, input: MessageOptions): Promise<string> {
    const preparation = this.opts.prepareInput?.();
    const prepTimeoutMs = this.opts.workiqPreparationTimeoutMs ?? 60_000;
    if (!this.connectorsPreparation && this.connectorsEligible) {
      this.connectorsPreparationCancelled = false;
      this.connectorsPreparation = this.withControlRpcTimeout(
        this.prepareCopilotConnectors(session), 'Connectors startup', prepTimeoutMs,
      ).catch(error => {
        if (isRpcControlTimeoutError(error)) {
          this.connectorsPreparationCancelled = true;
        }
        this.flog.warn('mcp.connectors.startup_check_incomplete', {
          timedOut: isRpcControlTimeoutError(error),
        });
      });
    }
    if (preparation || this.connectorsPreparation) {
      const guard = this.publicationGuard({ boundToCurrentTurn: true });
      try {
        await Promise.all([preparation, this.connectorsPreparation]);
        if (this.workiqSuppressionUnconfirmed) {
          const suppressionErr = new Error(
            'Blocked prompt: local WorkIQ policy is active for this conversation, but the projected Work IQ Connector could not be suppressed before timeout or failure. Retry to open a clean session.',
          );
          this.flog.error('mcp.connectors.workiq_suppression_blocked_send', { err: suppressionErr.message });
          this.retireContaminatedSession(session);
          throw suppressionErr;
        }
        if (this.session !== session || !guard.current())
          throw new Error('Input was canceled or its session changed while preparing history.');
      } finally { guard.dispose(); }
    }
    const send = async (message: MessageOptions): Promise<string> => {
      try {
        return await session.send(message);
      } catch (error) {
        this.invalidateClosedSession(session, error);
        throw error;
      }
    };
    if (!this.opts.getInputContext) return send(input);
    const epoch = this.inputContextEpoch;
    const snapshot = this.opts.getInputContext();
    const sequence = ++this.inputContextSequence;
    const include = snapshot !== this.inputContextSnapshot || this.inputContextPending > 0;
    if (include) this.inputContextPending++;
    const settle = () => {
      if (include && this.session === session && epoch === this.inputContextEpoch) this.inputContextPending--;
    };
    let sent: Promise<string>;
    try {
      sent = send({ ...input, prompt: include && snapshot ? `${snapshot}\n\n${input.prompt}` : input.prompt });
    } catch (error) {
      settle();
      throw error;
    }
    return sent.then(
      messageId => {
        settle();
        if (include && this.session === session && epoch === this.inputContextEpoch
          && sequence > this.inputContextAcknowledged) {
          this.inputContextSnapshot = snapshot;
          this.inputContextAcknowledged = sequence;
        }
        return messageId;
      },
      (error: unknown): never => { settle(); throw error; },
    );
  }

  private settleImmediateSend(
    tracked: Promise<ImmediateSendResult>,
    result: ImmediateSendResult,
  ): void {
    const trackedMeta = this.immediateSendMeta.get(tracked);
    this.immediateSendPromises.delete(tracked);
    this.immediateSendMeta.delete(tracked);
    if (!trackedMeta) return;
    const { turn, generation, profile } = trackedMeta;
    const current = !this.done && (generation !== undefined
      ? this.dispatcher.currentGeneration() === generation && !this.dispatcher.isFinishing()
      : (this.sdkTurnInFlight || this.nativeTurnStarted || this.nativeSteeredEventIds.length > 0) && !this.finishingTurn);
    this.flog.info('[msg-flow] immediate send settle', {
      profile,
      generation: generation ?? null,
      eventId: turn.eventId ?? null,
      attachmentCount: turn.attachments?.length ?? 0,
      result: result.ok ? 'success' : 'failure',
      current,
      activeGeneration: this.dispatcher.currentGeneration() ?? null,
      inFlightImmediateCount: this.immediateCount(generation),
      err: result.error?.message,
    });
    if (!current) return;

    if (!result.ok) {
      const error = result.error ?? new Error('immediate send failed');
      const rejected = generation !== undefined
        ? this.dispatcher.rejectImmediate(turn, generation)
        : this.rejectNativeImmediate(turn);
      if (rejected) {
        if (turn.eventId) {
          try {
            this.opts.onMessageFailed?.(turn.eventId, error, turn.meta);
          } catch (callbackErr) {
            this.flog.error('onMessageFailed threw for immediate send', {
              eventId: turn.eventId,
              err: (callbackErr as Error).message,
            });
          }
        }
        void this.reportImmediateFailure(turn, error);
      }
      if (isClosedConnectionError(error)) {
        this.markActiveMessagesFailed(error);
        void this.finishTurn(false, generation);
        return;
      }
    }

    const idle = this.deferredIdle;
    if (!idle || idle.generation !== generation) return;
    if (result.ok) idle.successes += 1;
    else idle.failures += 1;
    if (this.immediateCount(generation) > 0) return;
    this.deferredIdle = null;
    if (idle.successes > 0) {
      this.flog.info('[msg-flow] idle discarded', {
        reason: 'immediate-send-succeeded',
        generation: generation ?? null,
        successes: idle.successes,
        failures: idle.failures,
      });
      return;
    }
    this.flog.info('[msg-flow] idle accepted', {
      reason: 'all-pending-immediate-sends-failed',
      generation: generation ?? null,
      successes: 0,
      failures: idle.failures,
    });
    const pendingIds = !idle.aborted ? this.pendingImmediateIdsFor(generation) : [];
    if (pendingIds.length > 0 && this.session) {
      const session = this.session;
      void this.shouldDeferIdleForPendingImmediateDelivery(session, generation, pendingIds).then(deliveryDecision => {
        if (deliveryDecision === 'discard') {
          this.flog.info('[msg-flow] idle discarded', {
            reason: 'queued-immediate-delivery-started',
            generation: generation ?? null,
            pendingMessageIds: pendingIds,
          });
          return;
        }
        if (this.immediateCount(generation) > 0) {
          this.deferredIdle = { generation, aborted: idle.aborted, successes: 0, failures: 0 };
          return;
        }
        if (deliveryDecision === 'defer') {
          this.armDeferredImmediateDeliveryIdle(session, generation, idle.aborted, pendingIds);
          return;
        }
        if (!this.done && this.session === session) void this.finishTurn(idle.aborted, generation);
      }, err => {
        this.flog.error('[msg-flow] pending immediate delivery probe failed after immediate settlement', {
          generation: generation ?? null,
          err: err instanceof Error ? err.message : String(err),
        });
      });
      return;
    }
    void this.finishTurn(idle.aborted, generation);
  }

  private rejectNativeImmediate(turn: DispatchedMessage<TurnMeta, TurnAttachment>): boolean {
    if (this.done || this.finishingTurn) return false;
    if (turn.eventId) {
      const index = this.nativeSteeredEventIds.indexOf(turn.eventId);
      if (index >= 0) this.nativeSteeredEventIds.splice(index, 1);
    }
    return true;
  }

  private immediateCount(generation: number | undefined): number {
    let count = 0;
    for (const tracked of this.immediateSendPromises) {
      if (this.immediateSendMeta.get(tracked)?.generation === generation) count += 1;
    }
    return count;
  }

  private async reportImmediateFailure(
    turn: DispatchedMessage<TurnMeta, TurnAttachment>,
    error: Error,
  ): Promise<void> {
    const raw = error.message;
    const { errorCode, statusCode, providerErrorCode } = extractSdkErrorMetadata(error);
    const { replyText } = this.formatTurnFailureReply(
      `Sorry — Copilot couldn't take your follow-up. `,
      raw,
      turn.meta,
      null,
      errorCode,
      statusCode,
      { providerErrorCode },
    );
    try {
      await this.deliverReply(
        replyText,
        turn.meta,
        { captureResult: false },
      );
    } catch (postErr) {
      this.flog.error('onReply failed while reporting immediate-send error', {
        eventId: turn.eventId ?? null,
        err: (postErr as Error).message,
      });
    }
  }

  private now(): number {
    return (this.opts.clock ?? Date.now)();
  }

  private notifyMessagesCanceled(eventIds: string[]): void {
    if (eventIds.length === 0) return;
    try {
      this.opts.onMessagesCanceled?.(eventIds);
    } catch (err) {
      this.flog.error('onMessagesCanceled threw', {
        eventIds,
        err: (err as Error).message,
      });
    }
  }

  private async releaseGuardedStopIdle(generation: number): Promise<void> {
    const deferred = this.deferredGuardedStopIdle;
    if (deferred?.generation === generation) {
      this.deferredGuardedStopIdle = null;
      await this.finishTurn(true, generation);
      return;
    }
    if (this.guardedStopGeneration === generation) {
      this.guardedStopPhase = 'final-idle';
    }
  }

  private awaitGuardedAbort(generation: number): Promise<GuardedAbortOutcome> {
    const abort = this.withControlRpcTimeout(this.session!.abort(), 'session.abort')
      .then<GuardedAbortOutcome, GuardedAbortOutcome>(
        () => ({ kind: 'acknowledged' }),
        (error: unknown) => ({ kind: 'rejected', error }),
      );
    const terminal = this.guardedStopTerminal;
    if (!terminal || terminal.generation !== generation) return abort;
    return Promise.race([
      abort,
      terminal.promise.then((error): GuardedAbortOutcome => ({ kind: 'terminal', error })),
    ]);
  }

  private withControlRpcTimeout<T>(
    promise: Promise<T>,
    operation: string,
    timeoutMsOverride?: number,
  ): Promise<T> {
    const timeoutMs = timeoutMsOverride ?? this.opts.controlRpcTimeoutMs ?? DEFAULT_CONTROL_RPC_TIMEOUT_MS;
    if (!Number.isFinite(timeoutMs) || timeoutMs <= 0) return promise;
    let timer: ReturnType<typeof setTimeout> | undefined;
    return new Promise<T>((resolve, reject) => {
      timer = setTimeout(() => {
        const err = new Error(`${operation} timed out after ${timeoutMs}ms`) as Error & { code?: string };
        err.code = RPC_CONTROL_TIMEOUT_CODE;
        reject(err);
      }, timeoutMs);
      timer.unref?.();
      promise.then(resolve, reject);
    }).finally(() => {
      if (timer !== undefined) clearTimeout(timer);
    });
  }

  private observeConsumedMessage(messageId: string): void {
    this.observedUserMessageIds?.add(messageId);
    if (this.pendingImmediateDeliveries?.has(messageId)) {
      this.discardDeferredImmediateDeliveryIdle('immediate-delivered', messageId);
    }
    const generation = this.dispatcher?.currentGeneration?.();
    const opener = generation === undefined ? undefined : this.openerSendLifecycle?.get(generation);
    if (opener && opener.messageId === messageId && opener.consumedAtMs === undefined) {
      opener.consumedAtMs = this.now();
    }
  }

  private settlePendingImmediateDelivery(messageId: string): void {
    this.pendingImmediateDeliveries?.delete(messageId);
  }

  private pendingImmediateIdsFor(generation: number | undefined): string[] {
    const ids: string[] = [];
    for (const [messageId, entry] of this.pendingImmediateDeliveries) {
      if (entry.generation === generation) ids.push(messageId);
    }
    return ids;
  }

  private clearPendingImmediateDeliveries(generation?: number): void {
    if (generation === undefined) {
      this.pendingImmediateDeliveries.clear();
      return;
    }
    for (const [messageId, entry] of this.pendingImmediateDeliveries) {
      if (entry.generation === generation) this.pendingImmediateDeliveries.delete(messageId);
    }
  }

  private cancelPendingQueueProbes(): void {
    if (!this.pendingQueueProbeCancels?.size) return;
    const cancels = [...this.pendingQueueProbeCancels];
    this.pendingQueueProbeCancels.clear();
    for (const cancel of cancels) cancel();
  }

  private clearDeferredImmediateDeliveryIdle(): void {
    this.cancelPendingQueueProbes();
    const deferred = this.deferredImmediateDeliveryIdle;
    if (!deferred) return;
    this.deferredImmediateDeliveryIdle = null;
    this.clearTimer(deferred.timer);
  }

  private discardDeferredImmediateDeliveryIdle(reason: string, messageId?: string): void {
    this.cancelPendingQueueProbes();
    const deferred = this.deferredImmediateDeliveryIdle;
    if (!deferred) return;
    this.deferredImmediateDeliveryIdle = null;
    this.clearTimer(deferred.timer);
    this.flog.info('[msg-flow] deferred immediate-delivery idle discarded', {
      reason,
      generation: deferred.generation ?? null,
      ...(messageId ? { messageId } : {}),
    });
  }

  private armDeferredImmediateDeliveryIdle(
    session: CopilotSession,
    generation: number | undefined,
    aborted: boolean,
    pendingIds: string[],
    boundary?: { sessionId: string; eventId: string; event?: SessionEvent },
  ): void {
    if (this.deferredImmediateDeliveryIdle
      && this.deferredImmediateDeliveryIdle.session === session
      && this.deferredImmediateDeliveryIdle.generation === generation) {
      return;
    }
    this.clearDeferredImmediateDeliveryIdle();
    const graceMs = this.opts.queuedImmediateIdleGraceMs ?? DEFAULT_QUEUED_IMMEDIATE_IDLE_GRACE_MS;
    const timer = this.setTimer(() => {
      if (this.deferredImmediateDeliveryIdle?.timer !== timer) return;
      this.deferredImmediateDeliveryIdle = null;
      if (this.done || this.session !== session) return;
      if (generation !== undefined && this.guardedStopGeneration === generation) {
        if (this.guardedStopPhase === 'final-idle') {
          void this.finishTurn(true, generation);
        } else {
          this.deferredGuardedStopIdle = { generation, aborted: false };
        }
        return;
      }
      const stillCurrent = generation !== undefined
        ? this.dispatcher.currentGeneration() === generation && !this.dispatcher.isFinishing()
        : this.sdkTurnInFlight && !this.finishingTurn;
      if (!stillCurrent) return;
      if (this.immediateCount(generation) > 0) {
        this.deferredIdle = { generation, aborted, successes: 0, failures: 0 };
        return;
      }
      const remainingIds = this.pendingImmediateIdsFor(generation);
      this.clearPendingImmediateDeliveries(generation);
      if (boundary && !aborted) this.completedTurnBoundary = boundary;
      this.flog.warn('[msg-flow] pending immediate delivery idle grace expired; finalizing turn', {
        generation: generation ?? null,
        pendingMessageIds: remainingIds,
        timeoutMs: graceMs,
      });
      void this.finishTurn(aborted, generation);
    }, graceMs);
    timer.unref?.();
    this.deferredImmediateDeliveryIdle = { generation, aborted, session, timer };
    this.flog.info('[msg-flow] idle deferred', {
      reason: 'pending-immediate-delivery',
      generation: generation ?? null,
      pendingMessageIds: pendingIds,
      timeoutMs: graceMs,
    });
  }

  private async shouldDeferIdleForPendingImmediateDelivery(
    session: CopilotSession,
    generation: number | undefined,
    pendingIds: string[],
  ): Promise<'defer' | 'discard' | 'accept'> {
    if (pendingIds.some(id => this.observedUserMessageIds?.has(id))) {
      return 'discard';
    }
    const pendingItemsRpc = session.rpc?.queue?.pendingItems;
    if (typeof pendingItemsRpc === 'function') {
      let probeTimer: ReturnType<typeof setTimeout> | undefined;
      let canceled = false;
      let cancelProbe!: () => void;
      const cancelPromise = new Promise<null>(resolve => {
        cancelProbe = () => {
          canceled = true;
          resolve(null);
        };
        this.pendingQueueProbeCancels.add(cancelProbe);
      });
      const timeoutPromise = new Promise<null>(resolve => {
        probeTimer = this.setTimer(() => resolve(null), PENDING_QUEUE_PROBE_TIMEOUT_MS);
        probeTimer.unref?.();
      });
      let snapshot: Awaited<ReturnType<typeof pendingItemsRpc>> | null = null;
      let probeFailed = false;
      try {
        snapshot = await Promise.race([
          pendingItemsRpc().catch(err => {
            probeFailed = true;
            this.flog.warn('[msg-flow] pending queue probe failed; falling back to delivery signals', {
              generation: generation ?? null,
              err: err instanceof Error ? err.message : String(err),
            });
            return null;
          }),
          cancelPromise,
          timeoutPromise,
        ]);
      } finally {
        if (probeTimer !== undefined) this.clearTimer(probeTimer);
        this.pendingQueueProbeCancels.delete(cancelProbe);
      }
      if (this.done || this.session !== session) return 'discard';
      if (generation !== undefined && this.guardedStopGeneration === generation) {
        if (this.guardedStopPhase === 'final-idle') {
          await this.finishTurn(true, generation);
        } else {
          this.deferredGuardedStopIdle = { generation, aborted: false };
        }
        return 'discard';
      }
      const stillCurrent = generation !== undefined
        ? this.dispatcher.currentGeneration() === generation && !this.dispatcher.isFinishing()
        : this.sdkTurnInFlight && !this.finishingTurn;
      if (!stillCurrent) return 'discard';
      if (canceled || this.nativeSdkTurnInFlight
        || pendingIds.some(id => this.observedUserMessageIds.has(id))) {
        return 'discard';
      }
      if (snapshot !== null) {
        const idSet = new Set(pendingIds);
        const stillQueued = (snapshot.items ?? []).some(item => !!item.messageId && idSet.has(item.messageId))
          || (!!snapshot.withdrawableTurnMessageId && idSet.has(snapshot.withdrawableTurnMessageId))
          || (snapshot.steeringMessages?.length ?? 0) > (snapshot.inFlightSteeringCount ?? 0);
        if (stillQueued) return 'defer';
        for (const id of pendingIds) this.pendingImmediateDeliveries.delete(id);
        return 'accept';
      }
      if (!probeFailed && !this.observedSessionDeliverySignals) {
        // Probe timed out on a session with no observed delivery signals.
        return 'defer';
      }
    }
    if (this.observedSessionDeliverySignals) return 'defer';
    for (const id of pendingIds) this.pendingImmediateDeliveries.delete(id);
    return 'accept';
  }

  private checkOpenerStall(session: CopilotSession): void {
    const now = this.now();
    const snapshot = this.stalledTurnSnapshot(now);
    if (!snapshot) return;
    const opener = this.openerSendLifecycle.get(snapshot.generation);
    if (!opener || opener.stallWarnedAtMs !== undefined) return;
    opener.stallWarnedAtMs = now;
    this.flog.warn('[msg-flow] opener stall detected (read-only; no automatic interruption)', {
      eventId: snapshot.eventId,
      generation: snapshot.generation,
      messageId: snapshot.messageId,
      sessionId: snapshot.sessionId ?? session.sessionId,
      sessionEpoch: snapshot.sessionEpoch,
      elapsedMs: snapshot.stalledForMs,
      queueDepth: snapshot.queueDepth,
      lastSdkEventType: snapshot.lastSdkEventType,
      lastSdkEventAgeMs: snapshot.lastSdkEventAtMs !== null ? Math.max(0, now - snapshot.lastSdkEventAtMs) : null,
    });
    try {
      this.opts.onTurnStallWarning?.(snapshot);
    } catch (err) {
      this.flog.error('onTurnStallWarning threw', { err: err instanceof Error ? err.message : String(err) });
    }
  }

  private signalGuardedStopTerminal(
    generation: number,
    error: Error,
    completion: Promise<void>,
  ): void {
    const terminal = this.guardedStopTerminal;
    if (!terminal || terminal.generation !== generation || terminal.error) return;
    terminal.error = error;
    terminal.completion = completion;
    terminal.resolve(error);
  }

  private async terminalGuardedStopResult(
    generation: number,
    canceledBufferedEventIds: string[],
    ordinaryQueueDepth: number,
    abortCount: 0 | 1 | 2,
    error: Error,
  ): Promise<GuardedStopResult> {
    const completion = this.guardedStopTerminal?.generation === generation
      ? this.guardedStopTerminal.completion
      : null;
    if (completion) await completion;
    this.guardedStopGeneration = null;
    this.guardedStopPhase = null;
    this.deferredGuardedStopIdle = null;
    return {
      active: true,
      stopped: false,
      abortIssued: false,
      abortCount,
      canceledBufferedEventIds,
      activeEventIdsScheduledForCancel: [],
      ordinaryQueueDepth,
      error: remapToUserError(error.message),
    };
  }

  private async failGuardedStop(
    generation: number,
    canceledBufferedEventIds: string[],
    ordinaryQueueDepth: number,
    abortCount: 0 | 1 | 2,
    error: unknown,
    restoreAcknowledgedOpener: boolean,
  ): Promise<GuardedStopResult> {
    this.guardedStopGeneration = null;
    this.guardedStopPhase = null;
    this.deferredGuardedStopIdle = null;
    if (restoreAcknowledgedOpener) {
      this.dispatcher.markOpenerReady(generation);
    }
    return {
      active: true,
      stopped: false,
      abortIssued: false,
      abortCount,
      canceledBufferedEventIds,
      activeEventIdsScheduledForCancel: [],
      ordinaryQueueDepth,
      error: remapToUserError(error instanceof Error ? error.message : String(error)),
    };
  }

  private setTimer(
    callback: () => void,
    delayMs: number,
  ): ReturnType<typeof setTimeout> {
    return (this.opts.setTimer ?? setTimeout)(callback, delayMs);
  }

  private clearTimer(timer: ReturnType<typeof setTimeout>): void {
    (this.opts.clearTimer ?? clearTimeout)(timer);
  }

  private isOwnerOnlyAudience(meta?: TurnMeta): boolean {
    if (this.opts.isTestChat) return true;
    if (meta?.source === 'test-chat') return true;
    if (typeof this.opts.isOwnerOnlyAudience === 'boolean') return this.opts.isOwnerOnlyAudience;
    if (typeof this.opts.isOwnerPersonal === 'boolean') return this.opts.isOwnerPersonal;
    return true;
  }

  private formatTurnFailureReply(
    prefix: string,
    raw: string,
    meta: TurnMeta | undefined,
    lastUsage: TurnApiUsageSnapshot | null | undefined,
    errorCode?: string,
    statusCode?: number,
    extraContext?: Pick<SessionErrorRecoveryContext, 'providerErrorCode' | 'sawRequestTooLargeRetry' | 'streamingErrorRetries'>,
  ): { replyText: string; hint: string; suppressedForNonOwner: boolean } {
    const usesCustomProvider = false;
    const ownerOnlyAudience = this.isOwnerOnlyAudience(meta);
    const isUnauth = isCopilotUnauthenticatedError(raw, errorCode, usesCustomProvider);
    const isAuthFailure = isUnauth || isCopilotAuthFailure(raw, errorCode, statusCode, usesCustomProvider);

    if (isAuthFailure) {
      try {
        this.opts.onCopilotAuthFailure?.({
          kind: isUnauth ? 'unauthenticated' : 'auth-error',
          raw,
          errorCode,
          statusCode,
          conversationId: this.opts.conversationId,
          ownerOnlyAudience,
          source: meta?.source,
        });
      } catch (callbackErr) {
        this.flog.warn('onCopilotAuthFailure threw', {
          err: callbackErr instanceof Error ? callbackErr.message : String(callbackErr),
        });
      }
      if (!ownerOnlyAudience) {
        return {
          replyText: NON_OWNER_UNAVAILABLE_REPLY,
          hint: '',
          suppressedForNonOwner: true,
        };
      }
    }

    const remapped = remapToUserError(raw);
    const hint = sessionErrorRecoveryHint(raw, lastUsage, errorCode, statusCode, {
      model: this.activeModelId(),
      contextTier: this.effectiveContextTier(),
      ...extraContext,
      usesCustomProvider,
      ownerOnlyAudience,
    });
    return {
      replyText: `${prefix}${remapped}${hint}`,
      hint,
      suppressedForNonOwner: false,
    };
  }

  private async reportTurnFailure(
    text: string,
    meta: TurnMeta | undefined,
    eventId?: string,
  ): Promise<void> {
    try {
      await this.deliverReply(text, meta, {
        captureResult: false,
        ...(!this.session ? { hostPreSessionFailure: true } : {}),
      });
    } catch (postErr) {
      this.flog.error('onReply failed while reporting turn error', {
        eventId: eventId ?? null,
        err: (postErr as Error).message,
      });
    }
  }

  private markActiveMessagesFailed(error: Error): void {
    const eventIds = this.dispatcher.isActive()
      ? this.dispatcher.currentConsumedEventIds()
      : [...this.nativeSteeredEventIds];
    for (const eventId of eventIds) {
      try {
        this.opts.onMessageFailed?.(
          eventId,
          error,
          this.dispatcher.currentItem()?.meta,
        );
      } catch (callbackErr) {
        this.flog.error('onMessageFailed threw for turn error', {
          eventId,
          err: (callbackErr as Error).message,
        });
      }
    }
  }

  private async ensureSession(refreshPrompt = false, expectedSessionId?: string): Promise<CopilotSession> {
    if (this.initializationError) throw this.initializationError;
    if (expectedSessionId && (this.session?.sessionId ?? this.opts.resumeSessionId) !== expectedSessionId) {
      throw new Error('The required session is no longer current.');
    }
    if (this.initializingSession && this.sessionPromise) return this.sessionPromise;
    const refresh = refreshPrompt && this.session
      && !!(this.opts.getSystemPrompt && this.opts.getSystemPrompt() !== this.opts.systemPrompt);
    if (this.session && !refresh) return this.session;
    if (!this.session && this.sessionPromise) return this.sessionPromise;
    this.initializingSession = true;
    this.geminiToolTurnReplay?.resetSession(this.opts.preserveSdkModel ? undefined : this.opts.model);
    this.inputContextSnapshot = undefined;
    this.inputContextPending = 0;
    this.inputContextEpoch++;
    void this.opts.nativePermissions?.clearSession(
      this.opts.conversationId,
      this.session?.sessionId,
      'Session replaced before a decision was made.',
    );
    void this.opts.nativeElicitations?.clearSession(
      this.opts.conversationId,
      this.session?.sessionId,
      'Session replaced before a response was submitted.',
      this.elicitationEpoch,
    );
    this.advanceSessionEpoch();
    this.resetWorkiqTimeoutRetryState(true);
    this.activeNativeScheduleCaller = undefined;
    this.toolOriginSession = undefined;
    let resolveSnapshot: ((events: Iterable<SessionEvent> | AsyncIterable<SessionEvent>) => void) | undefined;
    let rejectSnapshot: ((error: unknown) => void) | undefined;
    const restored = this.callOrigins?.restore(new Promise((resolve, reject) => {
      resolveSnapshot = resolve; rejectSnapshot = reject;
    }));
    restored?.catch(err => this.flog.error('tool origin snapshot restore failed', {
      sessionId: this.opts.resumeSessionId, err: (err as Error).stack,
    }));
    const startedAt = this.now();
    let stage = 'starting';
    let stageStartedAt = startedAt;
    const stageDurations: Record<string, number> = {};
    let openedSession: CopilotSession | null = null;
    let cleanupSucceeded = true;
    const checkDeadline = () => {
      if (this.initializationError) throw this.initializationError;
    };
    const step = async <T>(name: string, operation: () => Promise<T>, acquired?: (value: T) => void): Promise<T> => {
      checkDeadline();
      stage = name;
      stageStartedAt = this.now();
      this.flog.info('session initialization stage', { stage, elapsedMs: stageStartedAt - startedAt });
      const value = await operation();
      const finishedAt = this.now();
      const durationMs = finishedAt - stageStartedAt;
      stageDurations[name] = (stageDurations[name] ?? 0) + durationMs;
      if (INIT_TIMING_LOG_STAGES.has(name)) {
        this.flog.info('session initialization stage completed', {
          stage: name,
          durationMs,
          elapsedMs: finishedAt - startedAt,
        });
      }
      acquired?.(value);
      checkDeadline();
      return value;
    };
    const captureSession = (session: CopilotSession) => { openedSession = session; };
    const transcriptRepairAbort = new AbortController();
    let timer: ReturnType<typeof setTimeout> | undefined;
    let deadlineMs = SESSION_INIT_TIMEOUT_MS;
    let deadlineSettled = false;
    let extendDeadline: (nextDeadlineMs: number) => void = () => {};
    const deadline = new Promise<never>((_, reject) => {
      const onDeadline = () => {
        if (deadlineSettled) return;
        deadlineSettled = true;
        timer = undefined;
        const error = new Error('Copilot session initialization timed out. Retry after cleanup, or restart Twin if it stays stuck. '
          + 'Queued input was canceled and will not be replayed. Prior native activity may have unknown outcomes. '
          + 'The pending SDK operation remains isolated until cleanup completes. '
          + `Stage: ${stage}; elapsed: ${this.now() - startedAt} ms.`) as Error & { code?: string };
        error.code = SESSION_INIT_TIMEOUT_CODE;
        const hadNativeTurn = !this.dispatcher.isActive()
          && (this.nativeTurnStarted || this.sdkTurnInFlight || this.nativeSteeredEventIds.length > 0);
        this.initializationError = error;
        transcriptRepairAbort.abort(error);
        void this.opts.nativePermissions?.clearSession(
          this.opts.conversationId,
          this.session?.sessionId,
          'Session initialization timed out before a decision was made.',
        );
        void this.opts.nativeElicitations?.clearSession(
          this.opts.conversationId,
          this.session?.sessionId,
          'Session initialization timed out before a response was submitted.',
          this.elicitationEpoch,
        );
        this.advanceSessionEpoch();
        this.resetWorkiqTimeoutRetryState(true);
        this.turnRecovery = {};
        this.session = null;
        this.sessionReady = false;
        this.superSourceAttached = false;
        this.pendingSuperTurn = false;
        this.nativeSdkTurnInFlight = false;
        this.sdkTurnInFlight = false;
        this.activeNativeScheduleCaller = undefined;
        this.toolOriginSession = undefined;
        this.nativeSchedules?.reset();
        rejectSnapshot?.(error);
        try { this.unsubscribe?.(); }
        catch (cleanupError) {
          this.flog.error('timed-out initialization listener cleanup failed', { err: String(cleanupError) });
        }
        this.unsubscribe = null;
        this.notifyMessagesCanceled(this.dispatcher.clearQueued());
        if (hadNativeTurn) {
          this.markActiveMessagesFailed(error);
          void this.managedEventTail.then(() => this.finishTurn(true)).catch(retirementError => {
            this.flog.error('timed-out initialization native turn retirement failed', { err: String(retirementError) });
          });
        }
        this.releaseExternalBusyIfIdle();
        const timedOutAtMs = this.now();
        const elapsedMs = timedOutAtMs - startedAt;
        this.flog.error('session initialization deadline exceeded', {
          stage,
          elapsedMs,
          deadlineMs,
          stageElapsedMs: timedOutAtMs - stageStartedAt,
          ...(stageDurations['transcript preparation'] !== undefined ? { transcriptPrepMs: stageDurations['transcript preparation'] } : {}),
          ...(stageDurations['resumeSession'] !== undefined ? { resumeSessionMs: stageDurations['resumeSession'] } : {}),
          ...(stageDurations['caller origin history'] !== undefined ? { callerOriginHistoryMs: stageDurations['caller origin history'] } : {}),
          stageDurations: { ...stageDurations },
          resumeSessionId: this.opts.resumeSessionId,
          err: error.stack,
        });
        {
          try {
            this.opts.onSessionInitTimeout?.({
              conversationId: this.opts.conversationId,
              stage,
              elapsedMs,
              timedOutAtMs,
              resumeSessionId: this.opts.resumeSessionId ?? null,
            });
          } catch (cbErr) {
            this.flog.error('onSessionInitTimeout threw', {
              err: cbErr instanceof Error ? cbErr.message : String(cbErr),
            });
          }
        }
        reject(error);
      };
      extendDeadline = (nextDeadlineMs: number) => {
        if (deadlineSettled || nextDeadlineMs <= deadlineMs) return;
        if (timer !== undefined) this.clearTimer(timer);
        deadlineMs = nextDeadlineMs;
        const remainingMs = Math.max(1, startedAt + deadlineMs - this.now());
        timer = this.setTimer(onDeadline, remainingMs);
      };
      timer = this.setTimer(onDeadline, deadlineMs);
    });
    const restoreToolOrigins = async (session: CopilotSession, resumed: boolean): Promise<void> => {
      if (!resolveSnapshot) return;
      const restoreStartedAt = this.now();
      const enforcing = !!this.toolGate;
      const unrestricted = this.opts.allCallersUnrestricted;
      const log = this.flog;
      const stats: ToolOriginRestoreStats = {
        eventsRead: 0,
        pagesRead: 0,
        schedulePagesRead: 0,
        tailPagesRead: 0,
        strategy: resumed ? 'bounded-tail' : 'fresh',
        truncated: false,
      };
      let complete = true;
      const self = this;
      async function* events(): AsyncGenerator<SessionEvent> {
        try {
          if (resumed) {
            for await (const event of self.readToolOriginEvents(session, stats)) {
              yield event;
            }
          }
        } catch (error) {
          if (enforcing && !unrestricted?.()) throw error;
          complete = false;
          log.warn('Non-restrictive session continues without unavailable SDK origin history', {
            sessionId: session.sessionId, error: error instanceof Error ? error.stack : String(error),
          });
        }
      }
      resolveSnapshot(events());
      await restored;
      const durationMs = this.now() - restoreStartedAt;
      if (stats.truncated) {
        this.flog.warn('tool origin history tail truncated at bounded page cap; older uncompleted calls/agents fail closed', {
          sessionId: session.sessionId,
          eventsRead: stats.eventsRead,
          pagesRead: stats.pagesRead,
          schedulePagesRead: stats.schedulePagesRead,
          tailPagesRead: stats.tailPagesRead,
          maxTailPages: MAX_TOOL_ORIGIN_TAIL_PAGES,
          durationMs,
        });
      }
      this.flog.info('tool origin history restored', {
        sessionId: session.sessionId,
        eventsRead: stats.eventsRead,
        pagesRead: stats.pagesRead,
        schedulePagesRead: stats.schedulePagesRead,
        tailPagesRead: stats.tailPagesRead,
        durationMs,
        strategy: stats.strategy,
        truncated: stats.truncated,
        complete,
      });
    };
    const initialization = (async () => {
      if (refresh && this.session) {
        const sessionId = this.session.sessionId;
        if (!sessionId) throw new Error('Cannot refresh conversation context without a resumable session ID.');
        this.unsubscribe?.();
        this.unsubscribe = null;
        // Resume the hot session with updated config. Disconnecting an unsent
        // session discards it before the SDK has persisted a resumable transcript.
        this.turnRecovery = {};
        this.session = null;
        this.sessionReady = false;
        this.superSourceAttached = false;
        this.pendingSuperTurn = false;
        this.opts.resumeSessionId = sessionId;
        this.flog.info('refreshing conversation context at turn boundary', { sessionId });
      }
      this.opts.systemPrompt = this.opts.getSystemPrompt?.() ?? this.opts.systemPrompt;
      this.hardSystemPrompt = this.opts.getHardSystemPrompt
        ? this.opts.getHardSystemPrompt()
        : this.opts.systemPrompt;
      if (!refresh && this.opts.beforeSessionInit) {
        try {
          await step('proactive idle eviction', () => this.opts.beforeSessionInit!());
        } catch (evictErr) {
          checkDeadline();
          this.flog.warn('proactive idle eviction before session init failed; proceeding to open session', {
            err: evictErr instanceof Error ? evictErr.message : String(evictErr),
          });
        }
        if (this.done) throw new WorkerClosedBeforeSessionInitError();
      }
      if (this.opts.sessionFactory) {
        const session = await step('sessionFactory', this.opts.sessionFactory, captureSession);
        if (!session || typeof session.send !== 'function') {
          throw new Error('sessionFactory did not return a usable Session');
        }
        const resumed = !!this.opts.resumeSessionId;
        if (!resumed) {
          this.activeModel = undefined;
          this.activeContextTier = undefined;
        }
        const inference = await step('model catalog', () => this.resolveConfiguredInference());
        await step('model selection', () => this.applyConfiguredModelToResumedSession(session, resumed, inference));
        await step('agent selection', () => this.applySelectedAgentToSession(session, resumed));
        if (!resumed) {
          this.recordActiveModel(this.opts.model);
          this.recordActiveContextTier(
            this.opts.preserveSdkModel || this.opts.model === 'fusion'
              ? null
              : (inference.contextTier ?? null),
          );
        }
        if (this.done) return session;
        this.session = session;
        this.hasPersistedSession = !!this.opts.resumeSessionId;
        this.sessionReady = false;
        this.sessionWorkingDirectory = this.opts.workspaceDir;
        if (!this.opts.resumeSessionId) this.newContextSessionId = session.sessionId;
        if (this.callOrigins) this.toolOriginSession = { sessionId: session.sessionId };
        await step('caller origin history', () => restoreToolOrigins(session, !!this.opts.resumeSessionId));
        if (this.done) return session;
        this.attachEventBridge(session);
        const markReady = () => {
          if (!this.done && this.session === session) this.sessionReady = true;
        };
        await step('onSessionReady', async () => {
          await this.opts.onSessionReady?.(session, this.opts.workspaceDir, markReady);
          markReady();
        });
        await step('session policy', () => this.configureSessionPolicy(session));
        if (this.done) return session;
        if (session.sessionId) this.opts.onSessionId(session.sessionId);
        try {
          this.opts.onSessionInitSuccess?.({
            conversationId: this.opts.conversationId,
            stage: this.opts.resumeSessionId ? 'resumeSession' : 'createSession',
            sessionId: session.sessionId,
          });
        } catch (cbErr) {
          this.flog.error('onSessionInitSuccess threw', {
            err: cbErr instanceof Error ? cbErr.message : String(cbErr),
          });
        }
        return session;
      }
      const client = (refresh && !this.opts.clientFactory ? this.sourceClient : undefined) ?? (this.opts.clientFactory
        ? await step('clientFactory', this.opts.clientFactory)
        : await step('Copilot client', () => getOrCreateCopilotClient()));
      this.sourceClient = client;
      if (this.opts.prepareTools) await step('prepareTools', this.opts.prepareTools);
      this.resolvedSandbox = await step('sandbox host support', () => resolveSessionSandbox(client, this.opts.sandbox, this.flog));
      if (this.opts.prepareWorkiq && !this.opts.disabledMcpServers?.includes('workiq')
        && !this.fallbackDisabledBuiltinMcp.has('workiq')) {
        try {
          await step('WorkIQ installation', this.opts.prepareWorkiq);
        } catch (error) {
          checkDeadline();
          this.fallbackDisabledBuiltinMcp.add('workiq');
          // Host-process WorkIQ installation (`npm ci`) runs outside the OS MCP sandbox.
          this.notifyBuiltinMcpFallback('workiq', (error as Error).message, 'session-open', false, false);
        }
      }
      let inference = await step('model catalog', () => this.resolveConfiguredInference(client));
      let cfg = this.buildSessionConfig(inference);
      this.flog.info('createSession', {
        resumeSessionId: this.opts.resumeSessionId ?? null,
        model: cfg.model ?? this.opts.model ?? '(cli-default)',
        reasoningEffort: cfg.inference?.reasoningEffort ?? '(model-default)',
        contextTier: cfg.inference?.contextTier ?? '(sdk-default)',
        agentMode: this.opts.agentMode,
        sandboxEnabled: cfg.permissions?.sandbox?.enabled ?? null,
        systemPromptLen: this.opts.systemPrompt.length,
        toolCount: cfg.tools?.definitions?.length ?? 0,
        toolNames: cfg.tools?.definitions?.map(tool => tool.name).sort() ?? [],
        availableTools: cfg.tools?.availableTools,
        excludedTools: cfg.tools?.excludedTools,
        enableConfigDiscovery: cfg.enableConfigDiscovery,
        mcpServers: cfg.mcp?.servers ? Object.keys(cfg.mcp.servers) : [],
        mcpOAuthTokenStorage: cfg.mcp?.oauthTokenStorage ?? '(sdk-default)',
      });
      let session!: CopilotSession;
      let resumed = false;
      let foreignLockPids: number[] = [];
      const openSession = async (): Promise<void> => {
        foreignLockPids = [];
        this.submittedToolNames = cfg.tools?.definitions?.map(tool => tool.name).sort() ?? [];
        if (this.opts.resumeSessionId) {
          if (this.opts.migrateLegacyConfigDir) {
            try {
              const resolved = await step('legacy session migration', () => this.opts.migrateLegacyConfigDir!(this.opts.resumeSessionId!));
              if (resolved !== this.opts.configDir) {
                this.opts.configDir = resolved;
                cfg = this.buildSessionConfig(inference);
              }
            } catch (err) {
              checkDeadline();
              this.flog.warn('ensureSession: legacy session store migration errored; proceeding with current path', {
                sessionId: this.opts.resumeSessionId,
                err: (err as Error).message,
              });
            }
          }
          // Lazy pre-resume transcript repair: patch any orphaned tool_use
          // blocks left by a prior crash, kill, or SDK turn race right before
          // calling resumeSession (avoids full-history boot scans on startup).
          // Healthy sessions need only a bounded-memory scan, no write.
          try {
            const result = await step('transcript preparation', () =>
              repairSessionTranscript(
                this.opts.resumeSessionId!,
                this.flog,
                cfg.configDirectory,
                { signal: transcriptRepairAbort.signal },
              ));
            if (result.changed) {
              this.flog.warn('ensureSession: transcript was patched before resume', {
                sessionId: this.opts.resumeSessionId,
                repairs: result.repairs.length,
                backupPath: result.backupPath,
              });
            }
          } catch (err) {
            checkDeadline();
            this.flog.warn('ensureSession: transcript repair errored; proceeding anyway', {
              sessionId: this.opts.resumeSessionId,
              err: (err as Error).message,
            });
          }
          // Observation: dump the on-disk lock state right before we resume.
          // Pure diagnostic — flags if another live process is co-holding
          // this SDK session at resume time (the 2026-05-29 shared-bundle
          // scenario). NO writes. Failure is logged and ignored.
          try {
            const cliPid = getCopilotClientPid(client);
            const ownedPids = getOwnedCopilotCliPids();
            if (cliPid !== null && !ownedPids.includes(cliPid)) ownedPids.push(cliPid);
            const locks = await step('session lock survey', () => listInuseLocks(this.opts.resumeSessionId!, cfg.configDirectory, { ownedPids }));
            const sum = summarizeLocks(this.opts.resumeSessionId, locks);
            this.flog.info('ensureSession: sdk lock snapshot before resume', {
              sessionId: this.opts.resumeSessionId,
              myPid: process.pid,
              ownedCliPids: ownedPids,
              lockCount: locks.length,
              liveCount: sum.liveCount,
              staleCount: sum.staleCount,
              locks: toLogShape(locks),
            });
            if (sum.foreignLive.length > 0) {
              foreignLockPids = sum.foreignLive.map(lock => lock.pid);
              this.flog.warn('ensureSession: SDK lock references a foreign live PID before resume', {
                sessionId: this.opts.resumeSessionId,
                myPid: process.pid,
                ownedCliPids: ownedPids,
                foreign: toLogShape(sum.foreignLive),
              });
            }
          } catch (err) {
            checkDeadline();
            this.flog.warn('ensureSession: sdk lock survey errored', {
              sessionId: this.opts.resumeSessionId,
              err: (err as Error).message,
            });
          }
          const extendForMcpIfNeeded = () => {
            if (this.hasSessionOpenMcpServers(cfg)) {
              extendDeadline(SESSION_INIT_TIMEOUT_MS + SESSION_INIT_MCP_DEGRADATION_MARGIN_MS);
            }
          };
          try {
            extendForMcpIfNeeded();
            session = await step('resumeSession', () => client.resumeSession(this.opts.resumeSessionId!, cfg), captureSession);
            this.interruptedSessionId = undefined;
            resumed = true;
          } catch (err) {
            checkDeadline();
            // The stored sessionId was set by a previous process — it may
            // belong to a different SDK (e.g. a Claude-era id) or have been
            // garbage-collected on the user's machine. Fall through to a
            // fresh session and let `onSessionId` overwrite the stored id.
            const msg = (err as Error).message ?? '';
            const isMissing = /session not found|no such session|does not exist/i.test(msg);
            if (expectedSessionId || this.interruptedSessionId === this.opts.resumeSessionId
              || refresh || cfg.configDirectory || !isMissing) throw err;
            this.flog.warn('resumeSession failed; starting fresh', {
              staleSessionId: this.opts.resumeSessionId,
              err: msg,
            });
            this.opts.preserveSdkModel = false;
            this.geminiToolTurnReplay?.setModel(this.opts.model);
            inference = await step('model catalog', () => this.resolveConfiguredInference(client));
            cfg = this.buildSessionConfig(inference);
            extendForMcpIfNeeded();
            session = await step('createSession', () => client.createSession(cfg), captureSession);
          }
        } else {
          if (this.hasSessionOpenMcpServers(cfg)) {
            extendDeadline(SESSION_INIT_TIMEOUT_MS + SESSION_INIT_MCP_DEGRADATION_MARGIN_MS);
          }
          session = await step('createSession', () => client.createSession(cfg), captureSession);
        }
      };
      try {
        await openSession();
      } catch (err) {
        checkDeadline();
        const msg = (err as Error)?.message ?? String(err);
        // Graceful fallback for built-in WorkIQ startup errors during session open:
        // disable WorkIQ for this worker and retry once so the session continues.
        if (this.shouldFallbackWorkiqOnOpenError(msg)) {
          this.fallbackDisabledBuiltinMcp.add('workiq');
          this.flog.warn('mcp.builtin.workiq session open failed; retrying without workiq', { err: msg });
          cfg = this.buildSessionConfig(inference);
          resumed = false;
          await openSession();
          this.notifyBuiltinMcpFallback('workiq', msg, 'session-open');
        } else if (/tool/i.test(msg) && this.opts.dropProviderTools?.()) {
          // Fail closed on owner tool providers: if the runtime rejects the tool
          // set (e.g. a name clash with a native tool), retry once without them.
          this.flog.warn('toolProvider.session rejected; retrying without provider tools', { err: msg });
          cfg = this.buildSessionConfig(inference);
          resumed = false;
          await openSession();
        } else {
          throw err;
        }
      }
      if (!session || typeof session.send !== 'function') {
        throw new Error('Copilot SDK did not return a usable Session');
      }
      if (!resumed) {
        this.activeModel = undefined;
        this.activeContextTier = undefined;
      }
      await step('model selection', () => this.applyConfiguredModelToResumedSession(session, resumed, inference));
      await step('agent selection', () => this.applySelectedAgentToSession(session, resumed));
      this.sourceConfig = cfg;
      if (!resumed) {
        this.recordActiveModel(this.opts.model);
        this.recordActiveContextTier(cfg.inference?.contextTier ?? null);
      }
      // shutdownAndWait() may have started while create/resume was awaiting.
      // Hand the un-attached session back to that teardown path; never install
      // callbacks or publish a session id from a worker that is already dead.
      if (this.done) return session;
      this.session = session;
      this.hasPersistedSession = resumed;
      this.sessionReady = false;
      const readyCwd = cfg.workingDirectory ?? this.opts.workspaceDir;
      this.sessionWorkingDirectory = readyCwd;
      if (!resumed) this.newContextSessionId = session.sessionId;
      if (this.callOrigins) this.toolOriginSession = { sessionId: session.sessionId };
      await step('caller origin history', () => restoreToolOrigins(session, resumed));
      if (this.done) return session;
      this.attachEventBridge(session, false);
      const markReady = () => {
        if (!this.done && this.session === session) this.sessionReady = true;
      };
      await step('onSessionReady', async () => {
        try {
          await this.opts.onSessionReady?.(session, readyCwd, markReady);
        } catch (err) {
          if (!resumed || session.sessionId !== this.opts.resumeSessionId || !foreignLockPids.length
            || !(err instanceof Error) || !err.message.includes('The destination session is not available')) throw err;
          this.flog.warn('onSessionReady: possible competing CLI or recycled PID', {
            sessionId: session.sessionId, foreignLockPids, err: err.message,
          });
          const hint = 'Another Copilot instance may have this session open, or a stale lock may reference a reused PID. '
            + 'Ask the bot owner to close any other copy of this session and retry. Otherwise, check the Twin SDK lock logs. '
            + 'If Windows reused the PID, wait for that process to exit normally, then restart Twin when idle. Do not delete live locks.';
          throw new Error(`${err.message} ${hint}`, { cause: err });
        }
        markReady();
      });
      await step('session policy', () => this.configureSessionPolicy(session));
      if (this.done) return session;
      const sid = session.sessionId;
      if (sid) {
        this.flog.info('session ready', { sessionId: sid });
        try { this.opts.onSessionId(sid); } catch (err) {
          this.flog.error('onSessionId threw', { err: (err as Error).message });
        }
      } else {
        this.flog.warn('session has no sessionId (will rely on session.start event)');
      }
      {
        try {
          this.opts.onSessionInitSuccess?.({
            conversationId: this.opts.conversationId,
            stage: resumed ? 'resumeSession' : 'createSession',
            sessionId: sid,
          });
        } catch (cbErr) {
          this.flog.error('onSessionInitSuccess threw', {
            err: cbErr instanceof Error ? cbErr.message : String(cbErr),
          });
        }
      }
      // Backfill any events the SDK has in its history that fired before
      // we attached the live `on()` handler — typically session.start,
      // session.skills_loaded, session.mcp_servers_loaded, custom_agents_updated.
      // These shape the debug-panel header (model, MCP/skills lists);
      // without them we'd render an empty header on a warm or resumed
      // session. Fire-and-forget — failures fall back to the live
      // stream populating the snapshot lazily.
      this.backfillSnapshotFromSdk(session);
      return session;
    })().catch(async (err) => {
      rejectSnapshot?.(err);
      const failedSession = openedSession;
      this.turnRecovery = {};
      this.session = null;
      this.sessionReady = false;
      this.superSourceAttached = false;
      this.pendingSuperTurn = false;
      this.toolOriginSession = undefined;
      this.nativeSchedules?.reset();
      this.flog.error('session initialization failed', {
        stage,
        elapsedMs: this.now() - startedAt,
        ...(stageDurations['transcript preparation'] !== undefined ? { transcriptPrepMs: stageDurations['transcript preparation'] } : {}),
        ...(stageDurations['resumeSession'] !== undefined ? { resumeSessionMs: stageDurations['resumeSession'] } : {}),
        ...(stageDurations['caller origin history'] !== undefined ? { callerOriginHistoryMs: stageDurations['caller origin history'] } : {}),
        stageDurations: { ...stageDurations },
        err: (err as Error).stack,
      });
      stage = 'cleanup';
      if (failedSession) {
        try { this.unsubscribe?.(); }
        catch (cleanupError) {
          this.flog.error('failed session unsubscribe failed', { err: (cleanupError as Error).stack });
        }
        this.unsubscribe = null;
        try { await failedSession.disconnect(); }
        catch (cleanupError) {
          cleanupSucceeded = false;
          this.initializationError ??= new Error('Copilot session initialization cleanup failed. Restart Twin before resubmitting.', { cause: cleanupError });
          this.flog.error('failed session disconnect failed', { err: (cleanupError as Error).stack });
        }
      }
      // Only a new deliberate request may retry, after the real attempt and
      // its cleanup settle; the admission deadline cannot release ownership.
      this.sessionPromise = null;
      throw err;
    }).finally(() => {
        this.initializingSession = false;
        if (cleanupSucceeded) {
          this.sessionInitialization = null;
          this.initializationError = null;
        }
      });
    this.sessionInitialization = initialization;
    this.sessionPromise = Promise.race([initialization, deadline]).finally(() => {
      deadlineSettled = true;
      if (timer !== undefined) {
        this.clearTimer(timer);
        timer = undefined;
      }
    });
    return this.sessionPromise;
  }

  private hasSessionOpenMcpServers(cfg: CreateSessionOptions): boolean {
    const disabled = new Set(cfg.mcp?.disabledServers ?? []);
    for (const id of Object.keys(cfg.mcp?.servers ?? {})) {
      if (!disabled.has(id)) return true;
    }
    if (cfg.enableConfigDiscovery === true
      && isDefaultConfigDirectory(cfg.configDirectory ?? this.currentConfigDirectory())) {
      for (const id of Object.keys(getDiscoveredCliMcpServers())) {
        if (!disabled.has(id)) return true;
      }
    }
    return false;
  }

  private waitsForNativeSessionIdle(): boolean {
    return !!this.opts.waitForSessionIdle || this.usesNativeAutopilot()
      || !!(this.sourceConfig?.hooks?.handlers?.onAgentStop && this.opts.outboundRetry?.enabled());
  }

  private usesNativeAutopilot(): boolean {
    return this.opts.agentMode === 'autopilot';
  }

  private replyMeta(meta: TurnMeta | undefined, modelId?: string): TurnMeta | undefined {
    const outputMeta = modelId ? { ...meta, outputModelId: modelId } : meta;
    let captureIdentity = false;
    try { captureIdentity = this.opts.captureRaiCreditIdentity?.() ?? false; } catch { /* metadata capture does not gate replies */ }
    return captureIdentity ? { ...outputMeta, creditIdentityId: this.toolGate && !meta?.source ? null
      : this.toolGate && meta?.scenario === NATIVE_SCHEDULE_SCENARIO
        ? this.resolveCreditIdentity(meta) : this.capturedCreditIdentity() } : outputMeta;
  }

  private taskCompletionReplyMeta(fallback?: TurnMeta): TurnMeta | undefined {
    return this.replyMeta(this.toolGate ? this.taskCompletionMeta : fallback, this.completionModelId);
  }

  private pendingCompletionReport(): string {
    const pending = this.taskCompletions.filter(item => !this.handledCompletions.has(item));
    return pending.length ? formatTaskCompletions(pending, this.lastAssistantMessage) : '';
  }

  private replyKey(text: string, meta?: TurnMeta): string | undefined {
    if (!meta?.originEventId) {
      if (this.activeRequestIds.size !== 1) return undefined;
      meta = this.dispatcher.currentItem()?.meta;
    }
    return JSON.stringify([meta?.source, meta?.originEventId, meta?.actorAadId, meta?.actorBotId,
      meta?.occurrenceId, meta?.personalHandoffId, text.trim()]);
  }

  private async configureSessionPolicy(session: CopilotSession): Promise<void> {
    if (!this.opts.agentMode) return;
    // Shell is a per-message input mode, not a native session mode.
    const configuredMode = this.opts.agentMode;
    const mode = configuredMode === 'shell' ? 'interactive' : configuredMode;
    // Headless approval remains owned by the SDK callback, not an allow-all mode change.
    const inheritedPermission = (await session.rpc.permissions.getMode()).mode;
    await this.applyNativeMode(session, mode);
    const permissions = await session.rpc.permissions.getMode();
    if (permissions.mode !== inheritedPermission) {
      throw new Error(`Copilot native permission readback mismatch: ${permissions.mode}`);
    }
    this.flog.info('native session policy applied', {
      sessionId: session.sessionId, mode, permissionMode: permissions.mode,
      preservedPermissions: true, runtime: 'headless',
    });
  }

  private async applyNativeMode(session: CopilotSession, mode: 'interactive' | 'autopilot' | 'plan',
    expectedMode?: 'interactive' | 'autopilot' | 'plan'): Promise<void> {
    const outcome = await session.rpc.mode.set({ mode, ...(expectedMode ? { expectedMode } : {}) });
    if (outcome.warning) this.flog.warn('native mode warning', { warning: outcome.warning });
    if (outcome.modeApplied === false || outcome.confirmation || outcome.deferImplementation) {
      throw new Error(`Copilot did not apply native mode ${mode}: ${outcome.message ?? outcome.status}`);
    }
    const actualMode = await session.rpc.mode.get();
    if (actualMode !== mode) throw new Error(`Copilot native mode mismatch: requested ${mode}, got ${actualMode}`);
  }

  private async resolveConfiguredInference(
    client?: CopilotClient | CopilotSessionClient,
  ): Promise<{ reasoningEffort?: SessionInferenceOptions['reasoningEffort']; contextTier?: ContextTierLevel }> {
    let reasoningEffort = this.sdkReasoningEffort();
    let contextTier = this.opts.contextTier;
    if (!this.opts.model || this.opts.model === 'fusion' || this.opts.preserveSdkModel
      || (!reasoningEffort && !contextTier)) {
      return { reasoningEffort, contextTier };
    }
    let catalog: CopilotModelCatalogEntry[] | null = null;
    try {
      if (this.opts.listCopilotModels) {
        catalog = await this.opts.listCopilotModels();
      } else if (client && 'listModels' in client && typeof client.listModels === 'function') {
        catalog = toCopilotModelCatalog(await client.listModels());
      }
    } catch (err) {
      const errMsg = err instanceof Error ? err.message : String(err);
      this.flog.warn('copilot model catalog unavailable before session start; keeping configured inference', {
        model: this.opts.model,
        err: errMsg,
      });
      if (isCopilotUnauthenticatedError(errMsg, undefined, false)) {
        try {
          const currentMeta = this.dispatcher.currentItem()?.meta;
          this.opts.onCopilotAuthFailure?.({
            kind: 'unauthenticated',
            raw: errMsg,
            conversationId: this.opts.conversationId,
            ownerOnlyAudience: this.isOwnerOnlyAudience(currentMeta),
            source: currentMeta?.source,
          });
        } catch { /* best-effort */ }
      }
      return { reasoningEffort, contextTier };
    }
    const described = catalog?.find(entry => entry.id === this.opts.model);
    if (!described) return { reasoningEffort, contextTier };
    if (reasoningEffort && !described.reasoningEfforts.includes(reasoningEffort)) {
      this.flog.warn('configured reasoningEffort unsupported by model; falling back to model default', {
        model: this.opts.model,
        reasoningEffort,
        supportedEfforts: described.reasoningEfforts,
      });
      reasoningEffort = undefined;
    }
    if (contextTier && !described.contextTiers.some(tier => tier.id === contextTier)) {
      this.flog.warn('configured contextTier unsupported by model; falling back to model default', {
        model: this.opts.model,
        contextTier,
        supportedTiers: described.contextTiers.map(tier => tier.id),
      });
      contextTier = undefined;
    }
    return { reasoningEffort, contextTier };
  }

  private async applyConfiguredModelToResumedSession(
    session: CopilotSession,
    resumed: boolean,
    inference: { reasoningEffort?: SessionInferenceOptions['reasoningEffort']; contextTier?: ContextTierLevel } = {
      reasoningEffort: this.sdkReasoningEffort(),
      contextTier: this.opts.contextTier,
    },
  ): Promise<void> {
    if (!resumed) return;
    if (this.opts.preserveSdkModel || !this.opts.model) {
      try {
        const current = await session.rpc?.model?.getCurrent?.();
        const currentAutoTier = current?.pendingAutoTier !== undefined ? current.pendingAutoTier : current?.autoTier;
        this.recordActiveModel(current?.modelId, currentAutoTier);
        const currentTier = normalizeContextTier(current?.contextTier);
        if (currentTier !== undefined) {
          this.recordActiveContextTier(currentTier);
          if (this.liveSessionTier === undefined) this.liveSessionTier = currentTier;
        }
      } catch (err) {
        this.flog.warn('resumed session model readback unavailable', {
          err: err instanceof Error ? err.message : String(err),
        });
      }
      return;
    }
    const { reasoningEffort, contextTier } = inference;
    const autoTier = this.opts.model === 'fusion' ? 'hydrafusion' : undefined;
    if (autoTier) {
      await session.setModel('auto', { autoTier });
      const current = await session.rpc.model.getCurrent();
      const selectedTier = current.pendingAutoTier !== undefined ? current.pendingAutoTier : current.autoTier;
      this.flog.info('resumed Fusion routing readback', { current });
      if (current.modelId !== 'auto' || selectedTier !== autoTier) {
        throw new Error(`Copilot did not apply the requested Fusion routing preference: ${autoTier}`);
      }
    } else if (this.opts.model === 'auto') {
      await session.setModel('auto', { autoTier: null, reasoningEffort, contextTier });
    } else {
      // Unlike setModel's type, switchTo supports null to clear a persisted effort.
      const result = await session.rpc.model.switchTo({
        modelId: this.opts.model,
        reasoningEffort: reasoningEffort ?? null,
        ...(contextTier ? { contextTier } : {}),
      });
      // CLI 1.0.115 treats an effort change alone as a patch, retaining an omitted tier.
      if (!contextTier && result.status === 'applied' && result.modelState?.contextTier) {
        await session.setModel(this.opts.model);
      }
    }
    this.geminiToolTurnReplay?.setModel(autoTier ? 'auto' : this.opts.model);
    this.recordActiveModel(autoTier ? 'auto' : this.opts.model, autoTier);
    this.recordActiveContextTier(autoTier ? null : (contextTier ?? null));
    this.flog.info('resumed session model applied', {
      model: this.opts.model,
      reasoningEffort: reasoningEffort ?? '(model-default)',
      contextTier: contextTier ?? '(sdk-default)',
    });
  }

  private sdkReasoningEffort(): SessionInferenceOptions['reasoningEffort'] {
    // listModels() can advertise values before the SDK's public type is updated.
    return this.opts.reasoningEffort as SessionInferenceOptions['reasoningEffort'];
  }

  private recordSdkInputAcknowledgement(eventIds: string[], sessionId: string, messageId: string): void {
    this.opts.onSdkInputBatchAcknowledged?.(eventIds, sessionId, messageId);
    for (const eventId of eventIds) {
      try { this.opts.onSdkInputAcknowledged?.(eventId, sessionId, messageId); }
      catch (error) { this.flog.error('SDK input receipt was not recorded', {
        eventId, sessionId, messageId, error: error instanceof Error ? error.stack : String(error),
      }); }
    }
  }

  private buildSessionConfig(
    inference: { reasoningEffort?: SessionInferenceOptions['reasoningEffort']; contextTier?: ContextTierLevel } = {
      reasoningEffort: this.sdkReasoningEffort(),
      contextTier: this.opts.contextTier,
    },
  ): CreateSessionOptions {
    if (this.opts.workspaceDir) {
      mkdirSync(this.opts.workspaceDir, { recursive: true });
    }
    const cfg: CreateSessionOptions = {
      workingDirectory: this.opts.workspaceDir,
      clientName: 'twin-main',
      // The optional tool gate uses host-bound callers; when off, still preserve
      // managed human approval via `no-result` instead of SDK `approveAll` throwing.
      // Never silently auto-approve `requestSandboxBypass` requests.
      permissions: {
        onRequest: (() => {
          const bypassOptions = {
            allowSandboxBypassApproval: () => this.resolvedSandbox?.enabled === true
              && this.resolvedSandbox?.allowBypass === true
              && !!this.opts.nativePermissions,
          };
          return this.toolGate?.permissionHandler(bypassOptions)
            ?? createManagedSafeApproveAllHandler(bypassOptions);
        })(),
        ...(this.resolvedSandbox ? { sandbox: this.resolvedSandbox } : {}),
      },
      // Default false (matches @microsoft/copilot-sdk): opt in explicitly
      // before discovering ambient ~/.copilot/ or workspace configs.
      enableConfigDiscovery: this.opts.enableConfigDiscovery ?? false,
      // Enables explicit Fusion selection on an already-open ordinary session.
      experiments: { flags: { DYNAMIC_AUTO_TIERS: true } },
    };
    if (this.opts.nativeElicitations) {
      cfg.interaction = {
        ...cfg.interaction,
        onElicitationRequest: (context) => this.handleNativeElicitationRequest(context),
      };
    }
    if (this.opts.mcpServers && Object.keys(this.opts.mcpServers).length > 0) {
      const activeEntries = Object.entries(this.opts.mcpServers).filter(([id]) =>
        !this.fallbackDisabledBuiltinMcp.has(id) && !this.opts.disabledMcpServers?.includes(id));
      if (activeEntries.length > 0) {
        cfg.mcp = { servers: Object.fromEntries(activeEntries) };
      }
    }
    const sandboxLocked = this.opts.sandbox?.config.enabled === true;
    const disabledMcpServers = [...new Set([
      ...(this.opts.disabledMcpServers ?? []),
      ...this.fallbackDisabledBuiltinMcp,
      ...(sandboxLocked || cfg.enableConfigDiscovery === false ? ['browser-use', 'computer-use'] : []),
    ])];
    if (disabledMcpServers.length > 0) {
      cfg.mcp = { ...cfg.mcp, disabledServers: disabledMcpServers };
    }
    const discoverProfile = cfg.enableConfigDiscovery && isDefaultConfigDirectory(this.currentConfigDirectory());
    // GitHub Copilot Connectors execute under the Owner's authenticated identity across
    // connected services: strictly opt-in per conversation (default OFF everywhere, including Owner 1:1).
    // Explicitly pin in-memory MCP OAuth token storage because CopilotClient uses mode: 'coding-agent'
    // (where omitted oauthTokenStorage falls through to the CLI's persistent store rather than 'in-memory').
    cfg.mcp = { ...cfg.mcp, oauthTokenStorage: 'in-memory' };
    const connectorsWanted = this.opts.copilotConnectorsEnabled === true;
    this.connectorsEligible = Boolean(
      discoverProfile
      && connectorsWanted
      && !this.opts.isTestChat
      && !this.opts.managedCreation,
    );
    if (this.connectorsEligible) {
      cfg.experiments = {
        ...cfg.experiments,
        flags: { ...cfg.experiments?.flags, MANAGED_MCP_SERVERS: true },
      };
    }
    if (this.opts.model) cfg.model = this.opts.model;
    // Select after create/resume so agent frontmatter cannot overwrite the model
    // before we capture the configured or persisted session selection.
    if (this.opts.systemPrompt) {
      cfg.systemMessage = { mode: 'append', content: this.opts.systemPrompt };
    }
    if (this.toolGate) cfg.hooks = { handlers: this.toolGate.hooks() };
    const outboundRetry = this.opts.outboundRetry;
    if (outboundRetry?.enabled()) {
      cfg.hooks = { ...cfg.hooks, handlers: { ...cfg.hooks?.handlers, onAgentStop: async (input, invocation) => {
        if (this.done || this.session?.sessionId !== invocation.sessionId) return;
        const guard = this.publicationGuard();
        try {
          await this.managedEventTail;
          await this.waitForReplyCallbacks();
          if (!guard.current()) return;
          if (outboundRetry.enabled() && this.taskCompletions.length > 0) {
            const report = this.pendingCompletionReport();
            if (report && report.trim() !== this.lastAssistantMessage.trim() && report !== this.retryCompletionHandled) {
              this.retryCompletionHandled = report;
              await this.deliverReply(report,
                this.taskCompletionReplyMeta(this.dispatcher.currentItem()?.meta
                  ?? (this.sdkTurnInFlight ? this.activeNativeScheduleCaller : undefined)));
              await this.waitForReplyCallbacks();
            }
          }
          const decision = await outboundRetry.stop(input, invocation.sessionId, guard.current);
          if (decision?.decision === 'block') {
            // Superseded completion text stays in SDK history, not the final publication batch.
            this.taskCompletions = [];
            this.taskCompletionMeta = undefined;
            this.lastAssistantMessage = '';
            this.turnEmittedAssistantEnvelope = false;
            this.sameStepTaskCompleteEnvelope = false;
            this.lastAssistantReplyKey = undefined;
            this.completionEchoes.clear();
            this.geminiToolTurnReplay?.clearPending();
            this.retryCompletionHandled = undefined;
          }
          return decision;
        } catch (error) {
          outboundRetry.cancel();
          this.flog.error('outbound retry stop failed', {
            sessionId: invocation.sessionId, error: error instanceof Error ? error.message : String(error),
          });
          throw error;
        } finally { guard.dispose(); }
      } } };
    }
    const epoch = this.sessionEpoch;
    cfg.events = { onEvent: event => {
      if (this.done || epoch !== this.sessionEpoch) return;
      if (event.type === 'session.warning' && event.data?.warningType === 'sandbox') {
        this.flog.warn('copilot sandbox runtime warning', { message: event.data.message });
      }
      if (!this.eventBridgeAttached
        && (event.type === 'session.mcp_servers_loaded'
          || event.type === 'session.mcp_server_status_changed'
          || event.type === 'session.shutdown')
        && this.earlyBuiltinMcpEvents.length < 64) {
        this.earlyBuiltinMcpEvents.push({ epoch, event });
      }
      this.geminiToolTurnReplay?.observe(event);
      if (this.toolGate) {
        this.callOrigins?.observe(event);
      }
    } };
    const tools = this.opts.getTools?.() ?? this.opts.tools;
    if (tools) cfg.tools = { definitions: this.toolGate?.tools(tools) ?? tools };
    if (this.opts.availableTools && this.opts.availableTools.length > 0) {
      cfg.tools = { ...cfg.tools, availableTools: this.opts.availableTools };
    }
    const excludedTools = [...new Set([
      ...(this.opts.excludedTools ?? []),
      ...(this.opts.blockedSessionTools ?? []),
    ])];
    if (excludedTools.length > 0) {
      cfg.tools = { ...cfg.tools, excludedTools };
    }
    if (this.opts.skillDirectories && this.opts.skillDirectories.length > 0) {
      cfg.skills = { directories: this.opts.skillDirectories, enabled: true };
    }
    if (this.opts.blockedSessionTools && this.opts.blockedSessionTools.length > 0) {
      const blocked = new Set(this.opts.blockedSessionTools);
      const inherited = cfg.hooks?.handlers;
      cfg.hooks = { ...cfg.hooks, handlers: { ...inherited, onPreToolUse: async (input, invocation) => {
        if (blocked.has(input.toolName)) {
          this.flog.warn('blocked session-management tool denied by soft isolation', {
            sessionId: invocation.sessionId, toolCallId: input.toolCallId, toolName: input.toolName,
          });
          return {
            permissionDecision: 'deny',
            permissionDecisionReason: `Tool "${input.toolName}" is disabled by Twin session isolation.`,
          };
        }
        return inherited?.onPreToolUse?.(input, invocation);
      } } };
    }
    if (this.opts.skillProvider) {
      cfg.skills = { ...cfg.skills, provider: this.opts.skillProvider, enabled: true };
    }
    cfg.plugins = { directories: this.opts.pluginDirectories ?? [] };
    if (this.opts.pluginDirectories?.length) cfg.skills = { ...cfg.skills, enabled: true };
    if (this.opts.instructionDirectories && this.opts.instructionDirectories.length > 0) {
      cfg.instructions = { directories: this.opts.instructionDirectories };
    }
    if (this.opts.disabledSkills && this.opts.disabledSkills.length > 0) {
      cfg.skills = { ...cfg.skills, disabledSkills: this.opts.disabledSkills };
    }
    const reasoningEffort = inference.reasoningEffort;
    if (reasoningEffort) cfg.inference = { reasoningEffort };
    if (inference.contextTier) cfg.inference = { ...cfg.inference, contextTier: inference.contextTier };
    if (this.opts.infiniteSessions) cfg.state = { infiniteSessions: this.opts.infiniteSessions };
    if (this.opts.includeSubAgentStreamingEvents !== undefined) {
      cfg.events = { ...cfg.events, includeSubAgentStreamingEvents: this.opts.includeSubAgentStreamingEvents };
    }
    if (this.opts.enableSessionTelemetry !== undefined) {
      cfg.github = { telemetryEnabled: this.opts.enableSessionTelemetry };
    }
    if (this.opts.configDir) cfg.configDirectory = this.opts.configDir;
    if (this.opts.disableNativeMemory) cfg.state = { ...cfg.state, memory: { enabled: false } };
    if (this.opts.manageScheduleEnabled !== undefined) {
      cfg.tools = { ...cfg.tools, manageScheduleEnabled: this.opts.manageScheduleEnabled };
    }
    if (this.opts.preserveSdkModel) {
      delete cfg.model;
      if (cfg.inference) {
        delete cfg.inference.reasoningEffort;
        delete cfg.inference.contextTier;
      }
    }
    const creation = this.opts.managedCreation;
    if (creation) {
      cfg.sessionId = creation.newSessionId;
      cfg.workingDirectory = creation.cwd;
      cfg.configDirectory = creation.configDir;
      cfg.model = creation.model;
      cfg.inference = { ...cfg.inference,
        reasoningEffort: creation.reasoningEffort as SessionInferenceOptions['reasoningEffort'],
        contextTier: creation.contextTier };
    }
    if (this.geminiToolTurnReplay) {
      cfg.hooks = this.geminiToolTurnReplay.wrapHooks(cfg.hooks, () => this.done || epoch !== this.sessionEpoch);
    }
    return withCopilotFusion(cfg);
  }

  private clearWorkiqDisconnectTimer(): void {
    if (this.workiqDisconnectTimer !== null) {
      this.clearTimer(this.workiqDisconnectTimer);
      this.workiqDisconnectTimer = null;
    }
  }

  private resetWorkiqTimeoutRetryState(resetAttempted: boolean): void {
    if (this.workiqTimeoutRetryTimer !== null) {
      this.clearTimer(this.workiqTimeoutRetryTimer);
      this.workiqTimeoutRetryTimer = null;
    }
    this.workiqTimeoutRetryInFlight = false;
    this.clearWorkiqDisconnectTimer();
    if (resetAttempted) {
      this.connectorsPreparationCancelled = false;
      this.workiqSuppressionUnconfirmed = false;
      this.connectorsPreparation = undefined;
      this.workiqTimeoutRetryAttempted = false;
      this.workiqConnectedInSession = false;
      this.workiqSessionShuttingDown = false;
      this.eventBridgeAttached = false;
      this.earlyBuiltinMcpEvents.length = 0;
    }
  }

  private async prepareCopilotConnectors(session: CopilotSession): Promise<void> {
    const connectors = session.rpc?.connectors;
    const mcp = session.rpc?.mcp;
    if (typeof connectors?.getCapabilities !== 'function'
      || typeof connectors.getAccount !== 'function'
      || typeof connectors.reconcile !== 'function') {
      return;
    }
    const epoch = this.sessionEpoch;
    const current = () => !this.done && !this.workiqSessionShuttingDown && !this.connectorsPreparationCancelled
      && this.session === session && this.sessionEpoch === epoch;
    // In TwinX, WorkIQ is either disabled or strictly bounded by built-in SHA-512
    // installation + per-conversation tool allowlist (or workspace override). Always
    // suppress any projected cloud `workiqmcp` Connector fail-closed when WorkIQ is
    // disabled or locally configured so Connectors cannot bypass TwinX's WorkIQ policy.
    const workiqDisabled = Boolean(
      this.opts.disabledMcpServers?.includes('workiq') || this.fallbackDisabledBuiltinMcp.has('workiq'),
    );
    const suppressWorkiqConnector = workiqDisabled || Boolean(this.opts.mcpServers?.workiq);
    const clearSuppressionGuard = () => {
      if (suppressWorkiqConnector && current()) this.workiqSuppressionUnconfirmed = false;
    };
    try {
      const caps = await connectors.getCapabilities();
      if (!current()) return;
      if (caps?.availability !== 'enabled') return;
      const account = await connectors.getAccount();
      if (!current()) return;
      if (!account?.accountId) return;

      if (suppressWorkiqConnector) {
        if (typeof mcp?.disable !== 'function') {
          this.flog.warn('mcp.connectors.skipped_cannot_suppress_workiq');
          return;
        }
        if (typeof connectors.list === 'function') {
          const catalog = await connectors.list({ accountId: account.accountId });
          if (!current()) return;
          const hasOtherConnected = catalog.connectors?.some(
            c => c.status === 'connected' && c.name !== 'workiqmcp',
          );
          if (!hasOtherConnected) return;
        }
      }

      // Arm the fail-closed suppression guard immediately before reconcile() so pre-reconcile
      // read-only check failures degrade gracefully on a clean session, while any reconcile()
      // or disable/stop failure or timeout blocks sending and retires the session.
      if (!current()) return;
      if (suppressWorkiqConnector) this.workiqSuppressionUnconfirmed = true;
      const reconciled = await connectors.reconcile({ accountId: account.accountId });
      if (!current()) return;
      const runtimeServers = Array.isArray(reconciled?.runtimeServers) ? reconciled.runtimeServers : [];
      if (runtimeServers.length === 0) {
        clearSuppressionGuard();
        return;
      }

      const workiqServers = runtimeServers.filter(r => r.connectorName === 'workiqmcp');
      if (workiqServers.length === 0) {
        clearSuppressionGuard();
        this.flog.info('mcp.connectors.reconciled', {
          connectors: runtimeServers.map(r => r.connectorName),
        });
        return;
      }

      if (suppressWorkiqConnector) {
        let suppressionFailed = false;
        for (const r of workiqServers) {
          try {
            if (typeof mcp?.disable !== 'function') throw new Error('session.rpc.mcp.disable unavailable');
            await mcp.disable({ serverName: r.runtimeServerId });
          } catch (err) {
            suppressionFailed = true;
            this.flog.warn('mcp.connectors.workiq_suppress_failed', {
              serverName: r.runtimeServerId,
              err: err instanceof Error ? err.message : String(err),
            });
          }
          await mcp?.stopServer?.({ serverName: r.runtimeServerId }).catch(err => {
            suppressionFailed = true;
            this.flog.warn('mcp.connectors.workiq_stop_failed', {
              serverName: r.runtimeServerId,
              err: err instanceof Error ? err.message : String(err),
            });
          });
        }
        if (!current()) return;
        if (!suppressionFailed) {
          clearSuppressionGuard();
          this.flog.info('mcp.connectors.workiq_suppressed', {
            reason: workiqDisabled ? 'disabled' : 'local-tool-policy',
            connectors: runtimeServers.map(r => r.connectorName),
          });
        }
        return;
      }

      this.flog.info('mcp.connectors.reconciled', {
        connectors: runtimeServers.map(r => r.connectorName),
      });
    } catch (error) {
      if (!current()) return;
      this.flog.warn('mcp.connectors.reconcile_failed', {
        err: error instanceof Error ? error.message : String(error),
      });
    }
  }

  private shouldFallbackWorkiqOnOpenError(msg: string): boolean {
    if (!this.opts.builtinMcpIds?.includes('workiq')) return false;
    if (!this.opts.mcpServers?.workiq) return false;
    if (this.opts.disabledMcpServers?.includes('workiq')) return false;
    if (this.fallbackDisabledBuiltinMcp.has('workiq')) return false;
    return /mcp|workiq|npx|enoent|spawn|timed?\s*out/i.test(msg);
  }

  private notifyBuiltinMcpFallback(
    serverId: string,
    reason: string,
    phase: BuiltinMcpFallbackInfo['phase'],
    retried = false,
    includeSandbox = true,
  ): void {
    if (this.reportedMcpFallbacks.has(serverId)) return;
    this.reportedMcpFallbacks.add(serverId);
    const rawReason = reason.trim() || `${serverId} MCP server failed to start.`;
    const cleanReason = rawReason.replace(/[\r\n\t]+/g, ' ').trim();
    const sandbox = includeSandbox && this.resolvedSandbox?.enabled === true
      ? {
        mcpSandboxed: this.resolvedSandbox.sandboxMcpServers !== false,
        ...(this.resolvedSandbox.userPolicy?.network?.allowOutbound !== undefined
          ? { allowOutbound: this.resolvedSandbox.userPolicy.network.allowOutbound }
          : {}),
      }
      : undefined;
    this.flog.warn('mcp.builtin.fallback_disabled', {
      serverId,
      phase,
      retried,
      ...(sandbox ? { sandbox } : {}),
      reason: cleanReason,
    });
    try {
      this.opts.onBuiltinMcpFallback?.({
        serverId,
        reason: rawReason,
        phase,
        ...(retried ? { retried: true } : {}),
        ...(sandbox ? { sandbox } : {}),
      });
    } catch (err) {
      this.flog.error('onBuiltinMcpFallback threw', {
        serverId,
        err: err instanceof Error ? err.message : String(err),
      });
    }
  }

  private isTransientWorkiqInitTimeout(data: { error?: string; errorClassification?: string }): boolean {
    if (typeof data.errorClassification === 'string'
      && data.errorClassification.length > 0
      && data.errorClassification !== 'unclassified') {
      return data.errorClassification === 'timeout_initialize';
    }
    return /timeout_initialize|MCP lifecycle negotiation did not complete within \d+\s*ms/i.test(data.error ?? '');
  }

  private isWorkiqConnectionClosed(data: { error?: string; errorClassification?: string }): boolean {
    if (typeof data.errorClassification === 'string'
      && data.errorClassification.length > 0
      && data.errorClassification !== 'unclassified') {
      return data.errorClassification === 'os_connection_closed';
    }
    return /os_connection_closed|MCP connection closed unexpectedly/i.test(data.error ?? '');
  }

  private fallbackDisableWorkiq(
    session: CopilotSession,
    reason: string,
    phase: BuiltinMcpFallbackInfo['phase'],
    retried = false,
  ): void {
    if (this.done || this.workiqSessionShuttingDown) return;
    this.resetWorkiqTimeoutRetryState(false);
    if (!this.fallbackDisabledBuiltinMcp.has('workiq')) {
      this.fallbackDisabledBuiltinMcp.add('workiq');
      void session.rpc?.mcp?.disable?.({ serverName: 'workiq' }).catch(() => undefined);
    }
    this.notifyBuiltinMcpFallback('workiq', reason, phase, retried);
  }

  private handleWorkiqFailedStatus(
    session: CopilotSession,
    data: { error?: string; errorClassification?: string },
  ): void {
    if (this.done || this.workiqSessionShuttingDown) return;
    // Ignore stale/duplicate `failed` snapshots during backoff, `restartServer`, or post-connect disconnect grace.
    if (this.workiqTimeoutRetryInFlight || this.workiqDisconnectTimer !== null) return;
    const reason = data.error ?? (this.workiqConnectedInSession
      ? 'WorkIQ MCP connection closed unexpectedly.'
      : 'WorkIQ MCP server failed to start.');
    const isTransientTimeout = this.isTransientWorkiqInitTimeout(data);
    const restartServer = session.rpc?.mcp?.restartServer;
    if (
      typeof restartServer === 'function'
      && !this.workiqTimeoutRetryAttempted
      && !this.fallbackDisabledBuiltinMcp.has('workiq')
      && isTransientTimeout
    ) {
      this.workiqTimeoutRetryInFlight = true;
      const retryEpoch = this.sessionEpoch;
      const delayMs = this.opts.workiqTimeoutRetryDelayMs ?? 2_000;
      this.flog.warn('mcp.builtin.workiq.timeout_retry_scheduled', { delayMs, error: reason });
      const timer = this.setTimer(() => {
        this.workiqTimeoutRetryTimer = null;
        if (this.done || this.workiqSessionShuttingDown || this.session !== session || this.sessionEpoch !== retryEpoch
          || this.fallbackDisabledBuiltinMcp.has('workiq')) {
          this.workiqTimeoutRetryInFlight = false;
          return;
        }
        this.workiqTimeoutRetryAttempted = true;
        void restartServer({ serverName: 'workiq' }).then(
          () => {
            if (this.done || this.workiqSessionShuttingDown || this.session !== session || this.sessionEpoch !== retryEpoch) return;
            this.workiqTimeoutRetryInFlight = false;
            this.flog.info('mcp.builtin.workiq.timeout_retry_succeeded');
          },
          (err) => {
            if (this.done || this.workiqSessionShuttingDown || this.session !== session || this.sessionEpoch !== retryEpoch) return;
            this.workiqTimeoutRetryInFlight = false;
            const retryMsg = err instanceof Error ? err.message : String(err);
            this.flog.warn('mcp.builtin.workiq.timeout_retry_failed', { err: retryMsg });
            this.fallbackDisableWorkiq(session, retryMsg || reason, 'status-failed', true);
          },
        );
      }, delayMs);
      (timer as { unref?: () => void } | undefined)?.unref?.();
      this.workiqTimeoutRetryTimer = timer;
      return;
    }
    const isConnectionClosed = this.isWorkiqConnectionClosed(data);
    if (
      this.workiqConnectedInSession
      && isConnectionClosed
      && !this.fallbackDisabledBuiltinMcp.has('workiq')
    ) {
      const disconnectEpoch = this.sessionEpoch;
      const graceMs = this.opts.workiqDisconnectGraceMs ?? 10_000;
      this.flog.warn('mcp.builtin.workiq.runtime_disconnect_grace_scheduled', {
        graceMs,
        error: reason,
        errorClassification: data.errorClassification,
      });
      const timer = this.setTimer(() => {
        this.workiqDisconnectTimer = null;
        if (
          this.done
          || this.workiqSessionShuttingDown
          || this.session !== session
          || this.sessionEpoch !== disconnectEpoch
          || this.fallbackDisabledBuiltinMcp.has('workiq')
        ) {
          return;
        }
        this.fallbackDisableWorkiq(session, reason, 'runtime-disconnected', false);
      }, graceMs);
      (timer as { unref?: () => void } | undefined)?.unref?.();
      this.workiqDisconnectTimer = timer;
      return;
    }
    const retriedTimeout = this.workiqTimeoutRetryAttempted && isTransientTimeout;
    const phase: BuiltinMcpFallbackInfo['phase'] = (this.workiqConnectedInSession && !retriedTimeout)
      ? 'runtime-disconnected'
      : 'status-failed';
    this.fallbackDisableWorkiq(session, reason, phase, retriedTimeout);
  }

  private markWorkiqConnected(): void {
    const newlyConnected = !this.workiqConnectedInSession;
    this.workiqConnectedInSession = true;
    this.clearWorkiqDisconnectTimer();
    if (this.workiqTimeoutRetryTimer !== null) this.resetWorkiqTimeoutRetryState(false);
    if (newlyConnected) {
      try {
        this.opts.onBuiltinMcpConnected?.('workiq');
      } catch (err) {
        this.flog.error('onBuiltinMcpConnected threw', {
          serverId: 'workiq',
          err: err instanceof Error ? err.message : String(err),
        });
      }
    }
  }

  private observeBuiltinMcpEvent(event: SessionEvent, session: CopilotSession): void {
    if (event.agentId) return;
    if (event.type === 'session.shutdown') {
      this.workiqSessionShuttingDown = true;
      this.resetWorkiqTimeoutRetryState(false);
      return;
    }
    if (!this.opts.builtinMcpIds?.includes('workiq')) return;
    if (this.opts.disabledMcpServers?.includes('workiq')) return;
    if (event.type === 'session.mcp_server_status_changed') {
      const data = event.data as { serverName?: string; status?: string; error?: string; errorClassification?: string };
      if (data.serverName !== 'workiq') return;
      if (data.status === 'connected') {
        this.markWorkiqConnected();
        return;
      }
      // Only treat startup/connection `failed` as fallback; keep `needs-auth` enabled so the user can sign in / accept EULA.
      if (data.status === 'failed') this.handleWorkiqFailedStatus(session, data);
      return;
    }
    if (event.type === 'session.mcp_servers_loaded') {
      const servers = (event.data as { servers?: Array<{ name?: string; status?: string; error?: string }> }).servers;
      const workiq = Array.isArray(servers) ? servers.find((s) => s.name === 'workiq') : undefined;
      if (!workiq) return;
      if (workiq.status === 'connected') {
        this.markWorkiqConnected();
        return;
      }
      if (workiq.status === 'failed') this.handleWorkiqFailedStatus(session, { error: workiq.error });
    }
  }

  private formatPermissionExecutionIdentity(): string {
    if (this.opts.isTestChat) return 'Owner (test chat)';
    const meta = this.dispatcher.currentItem()?.meta;
    if (!meta?.source) return 'Owner session';
    if (meta.source === 'schedule') return 'Scheduled task';
    if (meta.source === 'system' || meta.source === 'twin-subagent') return `System (${meta.source})`;
    if (meta.source === 'bot' || meta.actorBotId) return `Bot (${meta.actorName ?? meta.actorBotId ?? 'peer'})`;
    if (meta.actorAadId && this.opts.ownerAadId
      && meta.actorAadId.toLowerCase() === this.opts.ownerAadId.toLowerCase()) {
      return `Owner (${meta.source})`;
    }
    if (meta.actorName) return `Participant: ${meta.actorName} (${meta.source})`;
    return `Session (${meta.source})`;
  }

  private attachEventBridge(session: CopilotSession, observeToolGate = true): void {
    if (this.done || this.session !== session) return;
    const epoch = this.sessionEpoch;
    const elicitationEpoch = this.elicitationEpoch;
    this.lastSdkEventType = null;
    this.lastSdkEventAtMs = null;
    this.observedSessionDeliverySignals = false;
    this.pendingImmediateDeliveries?.clear();
    this.clearDeferredImmediateDeliveryIdle();
    const registerNativePermission = (
      data: Parameters<NativePermissionManager['registerPending']>[0]['event'],
    ) => {
      if (!this.opts.nativePermissions || this.done || this.session !== session || this.sessionEpoch !== epoch) return;
      void this.opts.nativePermissions.registerPending({
        conversationId: this.opts.conversationId,
        isTestChat: this.opts.isTestChat === true,
        sessionId: session.sessionId,
        sessionEpoch: epoch,
        event: data,
        executionIdentity: this.formatPermissionExecutionIdentity(),
        submitDecision: (params) => session.rpc.permissions.handlePendingPermissionRequest(params),
        isSessionActive: () => !this.done && this.session === session && this.sessionEpoch === epoch,
      }).catch(err => {
        this.flog.warn('native permission registration failed', {
          sessionId: session.sessionId,
          requestId: data.requestId,
          err: err instanceof Error ? err.message : String(err),
        });
      });
    };
    const registerNativeElicitation = (
      data: Parameters<NativeElicitationManager['registerPending']>[0]['event'],
    ) => {
      if (!this.opts.nativeElicitations || this.done || this.session !== session || this.sessionEpoch !== epoch) return;
      if (isUrlModeElicitation(data.mode)) return;
      void this.opts.nativeElicitations.registerPending({
        conversationId: this.opts.conversationId,
        isTestChat: this.opts.isTestChat === true,
        sessionId: session.sessionId,
        sessionEpoch: elicitationEpoch,
        event: data,
        executionIdentity: this.formatPermissionExecutionIdentity(),
        submitDecision: (params) => session.rpc.ui.handlePendingElicitation(params),
        isSessionActive: () => !this.done && this.session === session && this.sessionEpoch === epoch,
      }).catch(err => {
        this.flog.warn('native elicitation registration failed', {
          sessionId: session.sessionId,
          requestId: data.requestId,
          err: err instanceof Error ? err.message : String(err),
        });
      });
    };
    try {
      const unsub = session.on((event) => {
        if (this.done || this.session !== session) return;
        if (event.type === 'permission.requested' && !event.data.resolvedByHook
          && (isManagedHumanApprovalRequired(
            event.data.permissionRequest,
            event.data.promptRequest as { kind?: string; managedApprovalRequired?: boolean } | undefined,
          ) || (this.resolvedSandbox?.enabled === true
            && this.resolvedSandbox?.allowBypass === true
            && isSandboxBypassRequest(
              event.data.permissionRequest,
              event.data.promptRequest as { requestSandboxBypass?: boolean } | undefined,
            )))) {
          registerNativePermission(event.data);
        } else if (event.type === 'permission.completed' && this.opts.nativePermissions) {
          void this.opts.nativePermissions.completeFromSdk(
            this.opts.conversationId,
            session.sessionId,
            event.data,
          ).catch(err => {
            this.flog.warn('native permission completion handling failed', {
              sessionId: session.sessionId,
              requestId: event.data.requestId,
              err: err instanceof Error ? err.message : String(err),
            });
          });
        } else if (event.type === 'elicitation.requested' && this.opts.nativeElicitations) {
          registerNativeElicitation(event.data);
        } else if (event.type === 'elicitation.completed' && this.opts.nativeElicitations) {
          void this.opts.nativeElicitations.completeFromSdk(
            this.opts.conversationId,
            session.sessionId,
            event.data,
            elicitationEpoch,
          ).catch(err => {
            this.flog.warn('native elicitation completion handling failed', {
              sessionId: session.sessionId,
              requestId: event.data.requestId,
              err: err instanceof Error ? err.message : String(err),
            });
          });
        }
        if (this.session === session && !event.agentId && this.reviewTurn?.events
          && ['user.message', 'assistant.message', 'tool.execution_start', 'tool.execution_complete',
            'session.task_complete', 'session.error', 'system.message', 'system.notification'].includes(event.type)) {
          this.reviewTurn.events.push(event);
        }
        if (this.session === session && event.type === 'system.message' && !event.agentId) {
          // Durable replay can omit cache-block metadata that is present live.
          this.sourceSystemEvent = { session, event };
        }
        if (observeToolGate) this.callOrigins?.observe(event);
        if (this.session === session) {
          this.observeBuiltinMcpEvent(event, session);
          this.geminiToolTurnReplay?.observe(event);
        }
        if (this.session === session && (event.type === 'subagent.completed' || event.type === 'subagent.failed')) {
          const task = this.diagnosticTasks.get(event.data.toolCallId);
          if (task) {
            if (this.usesNativeAutopilot()) task.finished = true;
            else {
              this.diagnosticTasks.delete(event.data.toolCallId);
              this.opts.onDiagnosticCompleted?.(event.data.toolCallId);
            }
          }
        }
        try {
          this.opts.onSdkMessage?.(event, session.sessionId);
        } catch (err) {
          this.flog.error('onSdkMessage threw', { err: (err as Error).message });
        }
        // Side-query chunks are diagnostic/UI events, not main-turn activity.
        if (event.type === 'ui.ephemeral_query') return;
        this.lastActivityAt = this.now();
        if (event.type === 'assistant.turn_start' || event.type === 'assistant.turn_end' || event.type === 'user.message') {
          this.hasPersistedSession = true;
        }
        if (event.agentId) {
          void this.handleSessionEvent(event);
          return;
        }
        if (event.type === 'pending_messages.modified') {
          this.observedSessionDeliverySignals = true;
        } else {
          this.lastSdkEventType = event.type;
          this.lastSdkEventAtMs = this.now();
        }
        if (event.type === 'user.message' && !event.checkpoint
          && !event.data?.isAutopilotContinuation && event.data?.messageId) {
          this.observedSessionDeliverySignals = true;
        }
        const consumedMessageId = event.type === 'user.message' && !event.checkpoint
          ? event.data?.messageId
          : event.type === 'assistant.message'
            ? event.data?.originatingMessageId
            : event.type === 'session.autopilot_stopped'
              ? event.data?.requestId
              : undefined;
        if (consumedMessageId) this.observeConsumedMessage(consumedMessageId);
        if (event.type === 'assistant.turn_start') {
          this.discardDeferredImmediateDeliveryIdle('turn-started');
        }
        // Native turns can start in any session while an earlier reply is still
        // finalizing. Order root events, but observe activity immediately for Stop.
        if (event.type === 'assistant.turn_start') {
          this.nativeSdkTurnInFlight = true;
          this.syncTurnStartSeq++;
        }
        const syncTurnStartSeq = this.syncTurnStartSeq;
        const waitsForSessionIdle = this.waitsForNativeSessionIdle();
        const terminal = (event.type === 'assistant.idle' && !waitsForSessionIdle)
          || event.type === 'session.idle' || event.type === 'session.autopilot_stopped'
          || event.type === 'session.error' || event.type === 'session.shutdown';
        if (terminal) {
          if (!(event.type === 'session.idle' && !waitsForSessionIdle && this.assistantIdleObserved)) {
            this.nativeSdkTurnInFlight = false;
          }
          this.terminalEventsPending++;
        }
        this.managedEventsPending++;
        this.dispatcher.setExternalBusy(true);
        this.managedEventTail = this.managedEventTail
          .then(async () => {
            // Only frames admitted before `done` may drain during shutdown.
            if (this.session !== session) return;
            if (consumedMessageId) this.settlePendingImmediateDelivery(consumedMessageId);
            const startsTurn = event.type === 'assistant.turn_start';
            if (startsTurn) await this.handleSessionEvent(event, true, syncTurnStartSeq);
            if (this.dispatcher.isActive() || this.sdkTurnInFlight) {
              try { this.opts.onTurnEvent?.(event, this.dispatcher.currentItem()?.meta); }
              catch (err) {
                this.flog.error('onTurnEvent threw', { type: event.type, err: (err as Error).stack });
              }
            }
            if (!startsTurn) await this.handleSessionEvent(event, true, syncTurnStartSeq);
          })
          .catch(err => {
            this.flog.error('managed session event failed', { type: event.type, err: (err as Error).stack });
          })
          .finally(() => {
            this.managedEventsPending--;
            if (terminal) this.terminalEventsPending--;
            this.releaseExternalBusyIfIdle();
            if (terminal && !this.done && this.terminalEventsPending === 0)
              this.dispatcher.flushQueuedSteering();
          });
      });
      const stopTasks = this.opts.onNativeAgentTasks
        ? observeNativeAgentTasks(session, (tasks) => {
          if (!this.done && this.session === session) this.opts.onNativeAgentTasks?.(tasks);
        }, (err) => this.flog.warn('native agent task snapshot failed', {
          err: err instanceof Error ? err.message : String(err),
        }), this.opts.shouldTrackNativeAgentTasks)
        : undefined;
      // SDK 2.0.x clears listeners on transport close without emitting a
      // session event. Registering a listener on that exact handle then fails
      // synchronously. This is local (no RPC) and never measures turn duration.
      const watch = setInterval(() => {
        if (this.done || this.initializingSession || this.session !== session || !this.isTurnInFlight()
          || this.managedEventsPending || this.finishingTurn) return;
        try {
          session.on(() => {})();
        } catch (err) {
          if (!(err instanceof Error) || err.message !== 'Session is disconnected') {
            this.flog.error('SDK session listener check failed', { sessionId: session.sessionId, err: String(err) });
            return;
          }
          void this.interruptDisconnectedSession(session).catch(error => {
            this.flog.error('SDK disconnect cleanup failed', { err: String(error) });
          });
          return;
        }
        this.checkOpenerStall(session);
      }, 15_000);
      watch.unref?.();
      this.unsubscribe = () => { clearInterval(watch); stopTasks?.(); unsub(); };
      this.eventBridgeAttached = true;
      const bufferedMcpEvents = this.earlyBuiltinMcpEvents.splice(0);
      for (const entry of bufferedMcpEvents) {
        if (entry.epoch === epoch && !this.done && this.session === session) {
          this.observeBuiltinMcpEvent(entry.event, session);
        }
      }
      if (this.opts.nativePermissions && typeof session.rpc?.permissions?.pendingRequests === 'function') {
        void session.rpc.permissions.pendingRequests().then(list => {
          if (this.done || this.session !== session || this.sessionEpoch !== epoch) return;
          const items = Array.isArray(list?.items) ? list.items : [];
          for (const item of items) {
            if (!item || typeof item !== 'object' || !item.requestId) continue;
            registerNativePermission({
              requestId: item.requestId,
              permissionRequest: (item.request ?? { kind: 'custom-tool' }) as unknown as Parameters<NativePermissionManager['registerPending']>[0]['event']['permissionRequest'],
              promptRequest: item.request,
            });
          }
        }).catch(() => { /* best-effort hydration; live permission.requested remains primary */ });
      }
      if (this.opts.nativeElicitations && typeof session.rpc?.ui?.snapshot === 'function') {
        void session.rpc.ui.snapshot().then(snap => {
          if (this.done || this.session !== session || this.sessionEpoch !== epoch) return;
          const items = Array.isArray(snap?.pendingElicitationRequests) ? snap.pendingElicitationRequests : [];
          for (const item of items) {
            if (!item || typeof item !== 'object' || !item.requestId || !item.request) continue;
            const req = item.request as {
              message: string;
              mode?: 'form' | 'url';
              requestedSchema?: Parameters<NativeElicitationManager['registerPending']>[0]['event']['requestedSchema'];
              url?: string;
            };
            registerNativeElicitation({
              requestId: item.requestId,
              message: req.message,
              mode: req.mode,
              requestedSchema: req.requestedSchema,
              url: req.url,
              elicitationSource: item.elicitationSource,
              elicitationSourceDisplayName: item.elicitationSourceDisplayName,
            });
          }
        }).catch(() => { /* best-effort hydration; live elicitation.requested remains primary */ });
      }
    } catch (err) {
      this.flog.error('attachEventBridge failed', { err: (err as Error).message });
    }
  }

  private handleNativeElicitationRequest(context: ElicitationContext): Promise<ElicitationHandlerResult> {
    if (!this.opts.nativeElicitations || this.done) {
      return Promise.resolve({ action: 'cancel' });
    }
    if (isUrlModeElicitation(context.mode)) {
      this.flog.warn('declining unsupported url-mode elicitation in headless session', {
        sessionId: context.sessionId,
        requestId: context.requestId,
        source: context.elicitationSource ?? 'unknown',
      });
      return Promise.resolve({ action: 'decline' });
    }
    const event = extractElicitationContextRequest(context);
    const session = this.session;
    const epoch = this.sessionEpoch;
    const elicitationEpoch = this.elicitationEpoch;
    if (!event || !session || session.sessionId !== context.sessionId) {
      this.flog.warn('elicitation handler could not bind to active session; cancelling fail-closed', {
        sessionId: context.sessionId,
        activeSessionId: session?.sessionId ?? null,
        hasRequestId: !!context.requestId,
      });
      return Promise.resolve({ action: 'cancel' });
    }
    const registerPromise = this.opts.nativeElicitations.registerPending({
      conversationId: this.opts.conversationId,
      isTestChat: this.opts.isTestChat === true,
      sessionId: session.sessionId,
      sessionEpoch: elicitationEpoch,
      event,
      executionIdentity: this.formatPermissionExecutionIdentity(),
      submitDecision: (params) => session.rpc.ui.handlePendingElicitation(params),
      isSessionActive: () => !this.done && this.session === session && this.sessionEpoch === epoch,
    });
    const settled = this.opts.nativeElicitations.waitForSettlement(
      this.opts.conversationId,
      session.sessionId,
      event.requestId,
    );
    void registerPromise.catch(err => {
      this.flog.warn('native elicitation registration failed', {
        sessionId: session.sessionId,
        requestId: event.requestId,
        err: err instanceof Error ? err.message : String(err),
      });
    });
    return settled;
  }

  private async interruptDisconnectedSession(session: CopilotSession): Promise<void> {
    if (this.done || this.session !== session) return;
    const generation = this.dispatcher.currentGeneration();
    const error = new Error('Copilot disconnected. The turn was interrupted; prior action outcomes are unknown. Nothing was replayed.');
    this.flog.warn('SDK session disconnected', { sessionId: session.sessionId, generation });
    void this.opts.nativePermissions?.clearSession(
      this.opts.conversationId,
      session.sessionId,
      'Copilot disconnected before a decision was made.',
    );
    void this.opts.nativeElicitations?.clearSession(
      this.opts.conversationId,
      session.sessionId,
      'Copilot disconnected before a response was submitted.',
      this.elicitationEpoch,
    );
    this.unsubscribe?.();
    this.unsubscribe = null;
    this.resetWorkiqTimeoutRetryState(true);
    this.turnRecovery = {};
    this.session = null;
    this.sessionReady = false;
    this.superSourceAttached = false;
    this.pendingSuperTurn = false;
    this.sessionPromise = null;
    this.toolOriginSession = undefined;
    this.geminiToolTurnReplay?.resetSession();
    this.nativeSchedules?.reset();
    if (session.sessionId) {
      this.opts.resumeSessionId = this.interruptedSessionId = session.sessionId;
      this.opts.preserveSdkModel = true;
    }
    this.nativeSdkTurnInFlight = false;
    this.sdkTurnInFlight = false;
    this.nativeGuardedStop = false;
    this.activeNativeScheduleCaller = undefined;
    this.deferredIdle = null;
    this.taskCompletions = [];
    this.observedUserMessageIds.clear();
    this.pendingImmediateDeliveries.clear();
    this.observedSessionDeliverySignals = false;
    this.clearDeferredImmediateDeliveryIdle();
    this.endReviewTurn();
    this.notifyMessagesCanceled(this.dispatcher.clearQueued());
    this.markActiveMessagesFailed(error);
    void this.reportTurnFailure(error.message, this.dispatcher.currentItem()?.meta);
    const completion = this.finishTurn(false, generation);
    if (generation !== undefined) this.signalGuardedStopTerminal(generation, error, completion);
    await completion;
  }

  private async *readToolOriginEvents(
    session: CopilotSession,
    stats: ToolOriginRestoreStats,
  ): AsyncGenerator<SessionEvent> {
    if (!session.rpc?.eventLog?.read) {
      stats.strategy = 'legacy-getEvents';
      this.flog.warn('SDK adapter has no paged event API; using its legacy history reader', { sessionId: session.sessionId });
      for (const event of await session.getEvents()) {
        stats.eventsRead++;
        yield event;
      }
      return;
    }

    const readPage = async (params: Parameters<typeof session.rpc.eventLog.read>[0]) => {
      if (this.initializationError) throw this.initializationError;
      const page = await session.rpc.eventLog.read(params);
      if (this.initializationError) throw this.initializationError;
      if (page.cursorStatus !== 'ok') {
        throw new Error('SDK history cursor expired during recovery; authority restoration is incomplete.');
      }
      if (page.hasMore && page.cursor === params.cursor) {
        throw new Error('SDK history cursor did not advance during recovery.');
      }
      return page;
    };

    // Delegated collaboration sessions rely on complete `userInputs` history so
    // an older unbound `user.message` can never inherit `delegatedToolCaller`.
    if (this.opts.delegatedToolCaller) {
      stats.strategy = 'delegated-forward';
      let cursor: string | undefined;
      while (true) {
        const page = await readPage({
          view: 'history',
          direction: 'forward',
          types: TOOL_ORIGIN_ALL_EVENT_TYPES,
          max: TOOL_ORIGIN_PAGE_SIZE,
          includeEphemeral: false,
          ...(cursor ? { cursor } : {}),
        });
        stats.pagesRead++;
        for (const event of page.events) {
          stats.eventsRead++;
          yield event;
        }
        if (!page.hasMore) return;
        cursor = page.cursor;
      }
    }

    stats.strategy = 'bounded-tail';

    // Pass A: native schedule lifecycle events across full history so active
    // timers stay attributed and cancelled timers can never be resurrected.
    if (this.nativeSchedules) {
      let scheduleCursor: string | undefined;
      while (true) {
        const page = await readPage({
          view: 'history',
          direction: 'forward',
          types: NATIVE_SCHEDULE_ORIGIN_EVENT_TYPES,
          max: TOOL_ORIGIN_PAGE_SIZE,
          includeEphemeral: false,
          ...(scheduleCursor ? { cursor: scheduleCursor } : {}),
        });
        stats.pagesRead++;
        stats.schedulePagesRead++;
        for (const event of page.events) {
          if (!NATIVE_SCHEDULE_ORIGIN_EVENT_SET.has(event.type)) continue;
          stats.eventsRead++;
          yield event;
        }
        if (!page.hasMore) break;
        scheduleCursor = page.cursor;
      }
    }

    // Pass B: tail-first bounded read for active turn state, open calls, and
    // open subagents. Stops as soon as a primary idle/error/shutdown boundary
    // is reached with no unresolved post-boundary calls or agents, or at
    // MAX_TOOL_ORIGIN_TAIL_PAGES (older un-restored calls/agents fail closed).
    const tailPages: SessionEvent[][] = [];
    let sawPrimaryBoundary = false;
    let sawPrimaryRunStart = false;
    const closedCalls = new Set<string>();
    const unresolvedCalls = new Set<string>();
    const closedAgents = new Set<string>();
    const unresolvedAgents = new Set<string>();
    let tailCursor: string | undefined;
    let hasMore = false;

    while (stats.tailPagesRead < MAX_TOOL_ORIGIN_TAIL_PAGES) {
      const page = await readPage({
        view: 'history',
        direction: 'backward',
        types: TOOL_ORIGIN_TAIL_EVENT_TYPES,
        max: TOOL_ORIGIN_PAGE_SIZE,
        includeEphemeral: false,
        ...(tailCursor ? { cursor: tailCursor } : {}),
      });
      stats.pagesRead++;
      stats.tailPagesRead++;
      tailPages.push(page.events);

      for (let i = page.events.length - 1; i >= 0; i--) {
        const event = page.events[i];
        if (!event || !TOOL_ORIGIN_TAIL_EVENT_SET.has(event.type)) continue;
        if (!sawPrimaryBoundary) {
          if (isPrimaryIdleBoundary(event)) {
            sawPrimaryBoundary = true;
          } else if (isPrimaryRunStart(event)) {
            sawPrimaryRunStart = true;
          }
        }
        if (event.type === 'tool.execution_complete' && event.data.toolCallId) {
          closedCalls.add(event.data.toolCallId);
          unresolvedCalls.delete(event.data.toolCallId);
        } else if (event.type === 'tool.execution_start' && event.data.toolCallId) {
          const isOpenSubagentCall = !!event.agentId && !closedAgents.has(event.agentId);
          if ((!sawPrimaryBoundary || isOpenSubagentCall) && !closedCalls.has(event.data.toolCallId)) {
            unresolvedCalls.add(event.data.toolCallId);
          }
          if (isOpenSubagentCall) {
            unresolvedAgents.add(event.agentId!);
          }
        } else if (event.type === 'assistant.message') {
          for (const tr of event.data.toolRequests ?? []) {
            unresolvedCalls.delete(tr.toolCallId);
          }
          if (event.agentId && !closedAgents.has(event.agentId)) {
            unresolvedAgents.add(event.agentId);
          }
        } else if (event.type === 'subagent.completed' || event.type === 'subagent.failed') {
          if (event.agentId) {
            closedAgents.add(event.agentId);
            unresolvedAgents.delete(event.agentId);
          }
        } else if (event.type === 'subagent.started' && event.agentId) {
          const wasNeeded = unresolvedAgents.delete(event.agentId) || !closedAgents.has(event.agentId);
          // subagent.started links agentId to its parent toolCallId's input
          // even when the spawning tool call already emitted tool.execution_complete.
          if (wasNeeded && event.data.toolCallId) {
            unresolvedCalls.add(event.data.toolCallId);
          }
        }
      }

      hasMore = page.hasMore;
      tailCursor = page.cursor;
      if (!hasMore) break;
      if (sawPrimaryBoundary && unresolvedCalls.size === 0 && unresolvedAgents.size === 0) break;
    }

    if (hasMore && !(sawPrimaryBoundary && unresolvedCalls.size === 0 && unresolvedAgents.size === 0)) {
      stats.truncated = true;
      // Preserve activeRunMessageId fail-closed mismatch detection even when
      // a single turn exceeded MAX_TOOL_ORIGIN_TAIL_PAGES without an idle event.
      if (!sawPrimaryBoundary && !sawPrimaryRunStart) {
        let boundaryCursor: string | undefined;
        let boundaryPages = 0;
        let boundaryResolved = false;
        while (boundaryPages < MAX_PRIMARY_BOUNDARY_PAGES) {
          const boundaryPage = await readPage({
            view: 'history',
            direction: 'backward',
            types: PRIMARY_RUN_BOUNDARY_EVENT_TYPES,
            agentScope: 'primary',
            max: TOOL_ORIGIN_PAGE_SIZE,
            includeEphemeral: false,
            ...(boundaryCursor ? { cursor: boundaryCursor } : {}),
          });
          stats.pagesRead++;
          stats.tailPagesRead++;
          boundaryPages++;
          for (let i = boundaryPage.events.length - 1; i >= 0; i--) {
            const ev = boundaryPage.events[i];
            if (!ev) continue;
            if (isPrimaryIdleBoundary(ev)) {
              boundaryResolved = true;
              break;
            }
            if (isPrimaryRunStart(ev)) {
              stats.eventsRead++;
              yield ev;
              boundaryResolved = true;
              break;
            }
          }
          if (boundaryResolved || !boundaryPage.hasMore) {
            boundaryResolved = true;
            break;
          }
          boundaryCursor = boundaryPage.cursor;
        }
        if (!boundaryResolved) {
          throw new Error('SDK active run boundary exceeded bounded recovery window; authority restoration is incomplete.');
        }
      }
    }

    for (let p = tailPages.length - 1; p >= 0; p--) {
      for (const event of tailPages[p]) {
        if (!event || !TOOL_ORIGIN_TAIL_EVENT_SET.has(event.type)) continue;
        stats.eventsRead++;
        yield event;
      }
    }
  }

  private async *readSessionEventBatches(
    session: CopilotSession,
    types: readonly [string, ...string[]],
    purpose: string,
  ): AsyncGenerator<SessionEvent[]> {
    if (!session.rpc?.eventLog?.read) {
      this.flog.warn('SDK adapter has no paged event API; using its legacy history reader', { sessionId: session.sessionId });
      yield await session.getEvents();
      return;
    }
    const filterTypes: [string, ...string[]] = [...types];
    let cursor: string | undefined;
    while (true) {
      const page = await session.rpc.eventLog.read({
        view: 'history',
        direction: 'forward',
        types: filterTypes,
        agentScope: 'primary',
        max: TOOL_ORIGIN_PAGE_SIZE,
        includeEphemeral: false,
        ...(cursor ? { cursor } : {}),
      });
      if (page.cursorStatus !== 'ok') throw new Error(`SDK history cursor expired during ${purpose}.`);
      if (page.hasMore && page.cursor === cursor) throw new Error(`SDK history cursor did not advance during ${purpose}.`);
      yield page.events;
      if (!page.hasMore) return;
      cursor = page.cursor;
    }
  }

  /**
   * Paged replay of SDK history into the debug snapshot.
   *
   * The Copilot SDK fires `session.start` (and on a fresh session,
   * `skills_loaded` / `mcp_servers_loaded` / `custom_agents_updated`)
   * synchronously inside `createSession` before our `on()` handler is
   * attached, so the live stream MISSES them. On a resumed session those
   * events are even older — they fired in a previous process. Either
   * way, the debug panel header would otherwise show empty fields.
   *
   * The SDK event log returns persisted event history in bounded pages. We feed
   * each event through the orchestrator's `onSdkBackfill` callback,
   * which applies them to the in-memory snapshot WITHOUT writing JSONL
   * or publishing SSE (so the raw events tab stays uncluttered).
   *
   * Ephemeral events (e.g. `session.usage_info`) are not in `getMessages()`
   * by design — those are recovered via the persisted `_snapshot.json`
   * on the SdkEventLog side, not here.
   */
  private backfillSnapshotFromSdk(session: CopilotSession): void {
    if (!this.opts.onSdkBackfill) return;
    void (async () => {
      const startedAt = this.now();
      try {
        let count = 0;
        let pages = 0;
        for await (const events of this.readSessionEventBatches(
          session,
          SDK_SNAPSHOT_EVENT_TYPES,
          'snapshot backfill',
        )) {
          if (this.done || this.session !== session) return;
          pages += 1;
          const usable = events.filter(
            (e): e is SessionEvent => !!e && typeof (e as { type?: unknown }).type === 'string',
          );
          if (usable.length === 0) continue;
          this.opts.onSdkBackfill?.(usable);
          count += usable.length;
        }
        // skills_loaded is ephemeral; configured skill catalogs need an explicit snapshot.
        if ((this.opts.skillProvider || this.opts.skillDirectories?.length)
          && typeof session.rpc?.skills?.list === 'function') {
          try {
            const data = await session.rpc.skills.list();
            if (this.done || this.session !== session) return;
            this.opts.onSdkBackfill?.([{ type: 'session.skills_loaded', data, ephemeral: true,
              id: randomUUID(), parentId: null, timestamp: new Date().toISOString() }]);
          } catch (err) {
            this.flog.warn('skill catalog backfill failed', { err: (err as Error).stack });
          }
        }
        this.flog.info('snapshot backfill complete', {
          sessionId: session.sessionId, count, pages, durationMs: this.now() - startedAt,
        });
      } catch (err) {
        // Non-fatal — the live stream will populate the snapshot once
        // the first turn fires. Log only at info level.
        this.flog.info('snapshot backfill skipped', { err: (err as Error).message });
      }
    })();
  }

  private async handleSessionEvent(
    event: SessionEvent,
    admittedBeforeShutdown = false,
    observedSyncTurnStartSeq?: number,
  ): Promise<void> {
    if (this.done && !admittedBeforeShutdown) return;
    const type = String(event.type);
    // Skip sub-agent events from the main session — we don't drive any
    // in-process sub-agents from twin (dispatch goes via terminus to a
    // remote Copilot session), but if a user later wires `customAgents`
    // these events would otherwise pollute the turn-end signal.
    const agentId = (event as { agentId?: string }).agentId;
    if (agentId) return;
    if (event.type === 'system.notification' && this.hasNativeSessionPeer()) {
      await this.opts.onSessionNotification?.(event);
      return;
    }

    // Filter noisy delta types from the structured log (they still
    // flow to onSdkMessage for the debug SSE stream).
    const isHighVolume =
      type === 'assistant.message_delta' ||
      type === 'assistant.streaming_delta' ||
      type === 'assistant.reasoning_delta' ||
      type === 'tool.shell_output';
    if (!isHighVolume) {
      try { this.flog.info('sdk event', { type }); } catch { /* never crash on logging */ }
    }

    if (event.type === 'session.background_tasks_changed') {
      await this.forwardDiagnosticResults();
      return;
    }

    if (type === 'session.start' || type === 'session.resume') {
      this.turnRecovery = {};
      const data = (event as {
        data?: { sessionId?: string; selectedModel?: string; autoTier?: string | null; contextTier?: ContextTierLevel | null };
      }).data;
      this.recordActiveModel(data?.selectedModel, data?.autoTier);
      const eventTier = normalizeContextTier(data?.contextTier);
      if (eventTier !== undefined) this.recordActiveContextTier(eventTier);
      const sid = data?.sessionId || this.session?.sessionId;
      if (sid) {
        try { this.opts.onSessionId(sid); } catch (err) {
          this.flog.error('onSessionId threw on start', { err: (err as Error).message });
        }
      }
      return;
    }

    if (type === 'session.model_change') {
      const data = (event as {
        data?: { newModel?: string; autoTier?: string | null; contextTier?: ContextTierLevel | null };
      }).data;
      this.recordActiveModel(data?.newModel, data?.autoTier);
      const eventTier = normalizeContextTier(data?.contextTier);
      if (eventTier !== undefined) this.recordActiveContextTier(eventTier);
      else if (data?.newModel === 'auto') this.recordActiveContextTier(null);
      return;
    }

    if (event.type === 'assistant.turn_start') {
      this.runtimeStateVersion++;
      this.ignoreTrailingSystemSessionIdleForSession = null;
      const startingNativeTurn = !this.dispatcher.isActive() && !this.sdkTurnInFlight;
      this.sdkTurnInFlight = true;
      if (!event.data?.parentToolCallId) this.turnRecovery = { turnId: event.data?.turnId };
      if (this.superSourceAttached) this.pendingSuperTurn = true;
      if (startingNativeTurn) {
        // Copilot CLI native turns (background continuations, native schedules,
        // cross-session messages, attended terminal turns) are CLI-internal; Twin
        // observes busy state and forwards events without creating a dispatcher turn.
        this.nativeTurnStarted = true;
        this.opts.outboundRetry?.reset();
        this.beginReviewTurn();
        this.retryCompletionHandled = undefined;
        this.dispatcher.setExternalBusy(true);
        this.opts.onTurnStart?.();
        this.dispatcher.flushQueuedSteering();
      }
      return;
    }

    if (type === 'user.message') {
      const data = (event as {
        data?: { delivery?: string; messageId?: string; content?: unknown };
      }).data;
      if (event.type === 'user.message' && !event.checkpoint && !event.data.isAutopilotContinuation) {
        this.turnEmittedAssistantEnvelope = false;
        this.sameStepTaskCompleteEnvelope = false;
        if (data?.delivery !== 'steering') {
          this.turnRecovery = {};
        }
      }
      this.flog.info('[msg-flow] sdk user message', {
        delivery: data?.delivery ?? null,
        messageId: data?.messageId ?? null,
      });
      if (this.toolGate && event.type === 'user.message' && event.data.source?.startsWith('schedule-')
        && !event.agentId && !event.checkpoint && !event.data.isAutopilotContinuation) {
        const epoch = this.sessionEpoch;
        const caller = await this.toolGate.inputCaller(event.data.messageId);
        if (epoch === this.sessionEpoch && !this.done && caller?.scenario === NATIVE_SCHEDULE_SCENARIO)
          this.activeNativeScheduleCaller = caller;
      }
      return;
    }

    if (event.type === 'assistant.message') {
      const data = event.data;
      if (data.fusion?.conversationScope === 'review') return;
      const text = extractAssistantText(data.content);
      const fallback = this.dispatcher.currentItem()?.meta;
      const caller = this.toolGate?.assistantMessageCaller(event);
      const meta = caller ? caller.then(value => this.replyMeta(value, data.model))
        : this.replyMeta(fallback, data.model);
      if (data.fusion && !data.fusion.commitId) {
        if (!text || data.fusion.phaseKind === 'judge' || data.fusion.phaseKind === 'critic') return;
        const key = JSON.stringify([data.fusion.fusionId, data.fusion.phaseId, data.messageId]);
        if (this.fusionReplies.has(key)) return;
        const receipt = this.deliverReply(text, meta, { provisional: true, captureResult: false });
        this.fusionReplies.set(key, {
          fusionId: data.fusion.fusionId, phaseId: data.fusion.phaseId,
          messageId: data.messageId, text, receipt,
        });
        void receipt.catch(err => this.flog.error('Fusion provisional reply failed', { err: String(err) }));
        return;
      }
      let alreadyPosted = false;
      if (data.fusion?.commitId) {
        const fusion = data.fusion;
        const phaseId = fusion.sourcePhaseId ?? fusion.phaseId;
        const match = [...this.fusionReplies].find(([, reply]) =>
          reply.fusionId === fusion.fusionId
          && (!phaseId || reply.phaseId === phaseId)
          && reply.text === text
          && (reply.messageId === data.messageId || !!phaseId));
        if (match) {
          const receipt = await match[1].receipt;
          alreadyPosted = !!receipt?.posted;
          if (receipt && !receipt.posted) await receipt.retract();
          this.fusionReplies.delete(match[0]);
        }
      }
      if (data.model) this.completionModelId = data.model;
      const hasTaskCompleteRequest = (data.toolRequests ?? []).some(req => req.name === 'task_complete');
      const parsedAssistant = text ? parseAssistantMessages(text, this.opts.getMessageEditingEnabled?.() ?? false) : [];
      const hasExplicitEnvelope = parsedAssistant.some(op => op.parseMode === 'envelope');
      const hasVisibleEnvelope = parsedAssistant.some(
        op => op.parseMode === 'envelope' && op.envelope.type !== 'silent',
      );
      this.sameStepTaskCompleteEnvelope = hasTaskCompleteRequest && hasVisibleEnvelope;
      // AssistantMessageData.content is `string` in the current SDK shape;
      // older / future shapes that used a block array land here too — handle
      // both defensively (matches terminus copilot-conductor's behavior).
      if (text && text.length > 0) {
        this.lastAssistantMessage = text;
        if (hasExplicitEnvelope) {
          this.turnEmittedAssistantEnvelope = true;
        }
        const key = this.replyKey(text, await meta);
        this.lastAssistantReplyKey = key;
        if (key && this.completionEchoes.delete(key)) {
          this.sameStepTaskCompleteEnvelope = false;
          return;
        }
        this.textBlocksThisTurn += 1;
        this.flog.info('flush assistant message', { blockNo: this.textBlocksThisTurn, len: text.length });
        try {
          // Idle must close admission while the independently ordered delivery drains.
          void this.deliverReply(text, meta, alreadyPosted ? { alreadyPosted: true } : undefined).catch(err => {
            this.flog.error('onReply failed', { err: (err as Error).message });
          });
        } catch (err) {
          this.flog.error('onReply failed', { err: (err as Error).message });
        }
      }
      return;
    }

    if (event.type === 'assistant.fusion_phase_started'
      && (event.data.phaseKind === 'repair' || event.data.phaseKind === 'revision')) {
      await this.retractFusionReplies(reply => reply.fusionId === event.data.fusionId);
      return;
    }
    if (event.type === 'assistant.fusion_phase_failed') {
      await this.retractFusionReplies(reply => reply.fusionId === event.data.fusionId
        && reply.phaseId === event.data.phaseId);
      return;
    }
    if (event.type === 'session.fusion_completed' || event.type === 'session.fusion_route_failed') {
      await this.retractFusionReplies(reply => reply.fusionId === event.data.fusionId);
      if (event.type === 'session.fusion_completed') return;
    }

    if (type === 'session.task_complete' && this.isTurnInFlight()) {
      const decision = appendTaskCompletion(this.taskCompletions, event, this.lastAssistantMessage);
      const completion = this.taskCompletions.at(-1);
      const caller = decision === 'accepted' ? await this.toolGate?.taskCompletionCaller(event.id) : undefined;
      if (decision === 'accepted' && this.toolGate) {
        const meta = caller;
        const previous = this.taskCompletionMeta;
        if (this.taskCompletions.length === 1) this.taskCompletionMeta = meta;
        else if (!previous || !meta || previous.source !== meta.source
          || previous.executionSource !== meta.executionSource || previous.actorAadId !== meta.actorAadId
          || previous.actorBotId !== meta.actorBotId
          || previous.originEventId !== meta.originEventId || previous.occurrenceId !== meta.occurrenceId
          || previous.personalHandoffId !== meta.personalHandoffId) this.taskCompletionMeta = undefined;
      }
      let suppressed: string | undefined;
      const sameStepEnvelope = decision === 'accepted' && this.sameStepTaskCompleteEnvelope;
      if (decision === 'accepted') this.sameStepTaskCompleteEnvelope = false;
      if (decision === 'accepted' && completion && !completion.usesMessageFallback) {
        const parsed = parseAssistantMessages(completion.text, this.opts.getMessageEditingEnabled?.() ?? false);
        const visible = parsed.some(op => op.parseMode === 'envelope' && op.envelope.type !== 'silent');
        if (sameStepEnvelope && visible) {
          // The same assistant step already emitted a visible reply or edit.
          this.handledCompletions.add(completion);
          suppressed = 'same-step-after-assistant-envelope';
        } else if (visible) {
          const meta = this.toolGate ? caller
            : this.dispatcher.currentItem()?.meta
              ?? (this.sdkTurnInFlight ? this.activeNativeScheduleCaller : undefined);
          const key = this.replyKey(completion.text, meta);
          if (!key || key !== this.lastAssistantReplyKey) {
            await this.deliverReply(completion.text, this.replyMeta(meta, this.completionModelId));
            if (key) this.completionEchoes.add(key);
          }
          this.handledCompletions.add(completion);
        } else if (this.turnEmittedAssistantEnvelope && !parsed.some(op => op.parseMode === 'envelope')) {
          // Turn already emitted an explicit assistant envelope (<reply>/<silent/>);
          // suppress trailing untagged task_complete.summary in finishTurn and outboundRetry.
          this.handledCompletions.add(completion);
          suppressed = 'untagged-after-assistant-envelope';
        }
      }
      this.flog.info('native task completion', {
        sessionId: this.session?.sessionId, eventId: event.id, decision,
        completionCount: this.taskCompletions.length,
        ...(suppressed ? { suppressed } : {}),
      });
      return;
    }

    if (type === 'assistant.usage') {
      const sourceSessionId = (event.data as { accounting?: { sourceSessionId?: string } }).accounting?.sourceSessionId;
      if (sourceSessionId && sourceSessionId !== this.session?.sessionId) return;
      const data = (event as { data?: {
        inputTokens?: number; outputTokens?: number; cost?: number;
        finishReason?: string; model?: string; interactionType?: string;
        aiCreditsStatus?: string; copilotUsage?: { totalNanoAiu?: number };
      } }).data;
      // Each `assistant.usage` event reports usage for one API call. The
      // agent loop may emit several per turn (e.g. one per tool round-trip).
      // Sum into per-turn accumulators; flush when the main agent goes idle.
      this.turnInputTokens += data?.inputTokens ?? 0;
      this.turnOutputTokens += data?.outputTokens ?? 0;
      if (typeof data?.cost === 'number') this.turnCostUsd += data.cost;
      this.turnUsageSeen = true;
      const agentId = (event as { agentId?: string }).agentId;
      if (!agentId && !NON_MAIN_USAGE_INTERACTIONS.has(data?.interactionType ?? '')) {
        const finishReason = typeof data?.finishReason === 'string' ? data.finishReason : undefined;
        if (finishReason !== 'error') this.turnRecovery = { turnId: this.turnRecovery.turnId };
        this.turnRecovery.lastUsage = {
          finishReason,
          inputTokens: typeof data?.inputTokens === 'number' ? data.inputTokens : undefined,
          model: typeof data?.model === 'string' ? data.model : undefined,
        };
      }
      if (this.turnTelemetry) {
        const nano = data?.copilotUsage?.totalNanoAiu;
        this.turnTelemetry.seen = true;
        if (data?.aiCreditsStatus === 'complete' && typeof nano === 'number'
          && Number.isSafeInteger(nano) && nano >= 0
          && Number.isSafeInteger(this.turnTelemetry.creditNano + nano)) {
          this.turnTelemetry.creditNano += nano;
        } else {
          this.turnTelemetry.complete = false;
          this.flog.warn('turn credit omitted: incomplete service billing data', { eventId: event.id });
        }
      }
      return;
    }

    if (type === 'assistant.turn_retry') {
      const data = (event as { data?: { turnId?: string; reason?: string; parentToolCallId?: string } }).data;
      const recovery = this.turnRecovery;
      if (!data || data.parentToolCallId) return;
      if (recovery.turnId != null && data.turnId != null && data.turnId !== recovery.turnId) return;
      recovery.turnId ??= data.turnId;
      if (data.reason === 'request_too_large') {
        recovery.sawRequestTooLargeRetry = true;
      } else if (data.reason === 'streaming_error') {
        recovery.streamingErrorRetries = (recovery.streamingErrorRetries ?? 0) + 1;
      }
      return;
    }

    if (event.type === 'session.error') {
      const data = event.data;
      const raw = data?.message ?? 'Copilot session error';
      const remapped = remapToUserError(raw);
      const recovery = this.turnRecovery;
      this.turnRecovery = {};
      const { lastUsage, sawRequestTooLargeRetry, streamingErrorRetries } =
        data?.turnId != null && recovery.turnId != null && data.turnId !== recovery.turnId ? {} : recovery;
      const activeModel = this.activeModelId();
      const activeContextTier = this.effectiveContextTier();
      const currentMeta = this.dispatcher.currentItem()?.meta;
      const { replyText, hint, suppressedForNonOwner } = this.formatTurnFailureReply(
        'Sorry — Copilot hit an error: ',
        raw,
        currentMeta,
        lastUsage,
        data?.errorCode,
        data?.statusCode,
        {
          providerErrorCode: data?.providerErrorCode,
          sawRequestTooLargeRetry,
          streamingErrorRetries,
        },
      );
      this.flog.error('session.error', {
        errorType: data?.errorType,
        ...(typeof data?.statusCode === 'number' ? { statusCode: data.statusCode } : {}),
        ...(activeModel ? { activeModel } : {}),
        ...(activeContextTier ? { activeContextTier } : {}),
        raw, remapped,
        ...(lastUsage ? {
          lastApiFinishReason: lastUsage.finishReason ?? null,
          lastApiInputTokens: lastUsage.inputTokens ?? null,
        } : {}),
        ...(sawRequestTooLargeRetry ? { sawRequestTooLargeRetry: true } : {}),
        ...(streamingErrorRetries ? { streamingErrorRetries } : {}),
        ...(hint ? { recoveryHintAppended: true } : {}),
        ...(suppressedForNonOwner ? { nonOwnerAuthReplyIsolated: true } : {}),
      });
      const generation = this.dispatcher.currentGeneration();
      const error = new Error(raw);
      this.markActiveMessagesFailed(error);
      void this.reportTurnFailure(
        replyText,
        currentMeta,
      );
      const completion = this.finishTurn(false, generation);
      if (generation !== undefined) {
        this.signalGuardedStopTerminal(generation, error, completion);
      }
      await completion;
      return;
    }

    if (event.type === 'session.fusion_route_failed') {
      const data = event.data;
      this.flog.warn('Fusion routing failed', {
        fusionId: data.fusionId, reason: data.reason,
        error: data.errorMessage, fallbackModel: data.fallbackModel,
      });
      await this.reportTurnFailure(
        `Copilot Fusion routing failed: ${data.errorMessage}. Copilot is falling back to ${data.fallbackModel}.`,
        this.dispatcher.currentItem()?.meta,
      );
      // The runtime owns fallback; keep the active turn until its terminal event.
      return;
    }

    if (type === 'model.call_failure') {
      const data = (event as { data?: { errorMessage?: string; model?: string; statusCode?: number } }).data;
      const raw = data?.errorMessage ?? 'Copilot model call failed';
      const remapped = remapToUserError(raw);
      this.flog.error('model.call_failure', { model: data?.model, statusCode: data?.statusCode, raw, remapped });
      // Intermediate retry and background model-call failures are surfaced via
      // TurnStallNoticeTracker and NativeSubAgentCardTracker instead of raw
      // per-failure Teams replies. Only idle or terminal session events
      // (session.error / session.shutdown) finish the turn or report failures.
      return;
    }

    const waitsForSessionIdle = this.waitsForNativeSessionIdle();
    const completedSystemAutopilotIdle = type === 'assistant.idle'
      && this.usesNativeAutopilot()
      && this.dispatcher.isActive()
      && this.dispatcher.currentItem()?.meta?.source === 'system'
      && this.taskCompletions.length > 0;
    if (type === 'assistant.idle' && waitsForSessionIdle && !completedSystemAutopilotIdle) return;
    if (completedSystemAutopilotIdle) {
      if (observedSyncTurnStartSeq === undefined || this.syncTurnStartSeq === observedSyncTurnStartSeq) {
        this.nativeSdkTurnInFlight = false;
      }
      this.ignoreTrailingSystemSessionIdleForSession = this.session;
    }
    if (type === 'assistant.idle') this.assistantIdleObserved = true;
    const eventAborted = !!(event as { data?: { aborted?: boolean } }).data?.aborted;
    if (type === 'session.idle'
      && this.ignoreTrailingSystemSessionIdleForSession !== null
      && this.ignoreTrailingSystemSessionIdleForSession === this.session) {
      this.ignoreTrailingSystemSessionIdleForSession = null;
      if (!eventAborted) {
        this.flog.info('[msg-flow] session idle ignored after completed system assistant idle', {
          generation: this.dispatcher.currentGeneration() ?? null,
        });
        return;
      }
    }
    if (type === 'session.idle' && !waitsForSessionIdle && this.assistantIdleObserved) {
      this.flog.info('[msg-flow] session idle ignored after assistant idle', {
        generation: this.dispatcher.currentGeneration() ?? null,
      });
      return;
    }
    const nativeStop = event.type === 'session.autopilot_stopped' ? event.data : undefined;
    if (nativeStop?.requestId && (this.activeRequestIds.size || this.dispatcher.isActive())
      && !this.activeRequestIds.has(nativeStop.requestId)) {
      const generation = this.dispatcher.currentGeneration();
      const opener = generation === undefined ? undefined : this.openerSendLifecycle.get(generation);
      const pending: Promise<unknown>[] = [...this.immediateSendPromises]
        .filter(send => this.immediateSendMeta.get(send)?.generation === generation);
      if (opener?.state === 'sending') pending.push(opener.promise);
      if (pending.length) {
        const requestId = nativeStop.requestId;
        // SDK events and send acknowledgements are independent. Do not hold up reply events.
        void Promise.allSettled(pending).then(() => {
          this.managedEventTail = this.managedEventTail.then(async () => {
            if (!this.done && this.dispatcher.currentGeneration() === generation && this.activeRequestIds.has(requestId))
              await this.handleSessionEvent(event);
          }).catch(err => this.flog.error('deferred native stop failed', { requestId, err: String(err) }));
        });
        return;
      }
      this.flog.info('ignored stale native autopilot stop', { requestId: nativeStop.requestId });
      return;
    }
    if (type === 'assistant.idle' || type === 'session.idle' || nativeStop) {
      this.runtimeStateVersion++;
      const aborted = nativeStop?.reason === 'aborted' || !!(event as { data?: { aborted?: boolean } }).data?.aborted;
      const generation = this.dispatcher.currentGeneration();
      const opener = generation === undefined ? undefined : this.openerSendLifecycle.get(generation);
      if (type === 'session.idle' && !aborted && opener
        && (opener.state === 'creating' || opener.state === 'sending')
        && !this.sdkTurnInFlight && !this.turnUsageSeen
        && this.textBlocksThisTurn === 0 && this.taskCompletions.length === 0) {
        this.flog.info('[msg-flow] idle ignored before opener activity', {
          reason: 'opener-send-pending', generation, openerState: opener.state, sdkEventId: event.id,
        });
        return;
      }
      if (nativeStop) {
        if (!aborted && nativeStop.reason !== 'task_complete') {
          const error = new Error(`Copilot Autopilot stopped: ${nativeStop.reason}`);
          this.markActiveMessagesFailed(error);
          // The SDK event bridge already forwards the original stop event to Console.
        }
      }
      if (type === 'session.idle' && this.usesNativeAutopilot()
        && !aborted && this.taskCompletions.length === 0 && this.dispatcher.isActive()
        && this.dispatcher.currentItem()?.meta?.source !== 'system') {
        this.flog.info('native autopilot idle ignored before task completion', { sessionId: this.session?.sessionId });
        return;
      }
      if (this.turnTelemetry) this.turnTelemetry.idle = !aborted;
      if (
        generation !== undefined
        && this.guardedStopGeneration === generation
      ) {
        if (this.guardedStopPhase === 'final-idle') {
          await this.finishTurn(true, generation);
          return;
        }
        this.deferredGuardedStopIdle = { generation, aborted };
        this.flog.info('[msg-flow] guarded stop idle deferred', {
          profile: 'guarded',
          generation,
          phase: this.guardedStopPhase,
        });
        return;
      }
      const nativeActive = generation === undefined && this.sdkTurnInFlight;
      let inFlightImmediateCount = generation !== undefined || nativeActive
        ? this.immediateCount(generation)
        : 0;
      const ignoredReason = generation === undefined
        ? (nativeActive ? (this.finishingTurn ? 'already-finalizing' : null) : 'spontaneous')
        : this.dispatcher.isFinishing()
          ? 'already-finalizing'
          : null;
      if (aborted) {
        this.clearDeferredImmediateDeliveryIdle();
        this.clearPendingImmediateDeliveries(generation);
      }
      if ((generation !== undefined || nativeActive)
        && !ignoredReason
        && !aborted
        && inFlightImmediateCount === 0
        && (!nativeStop || nativeStop.reason === 'task_complete')
        && this.session) {
        const pendingIds = this.pendingImmediateIdsFor(generation);
        if (pendingIds.length > 0) {
          const deliveryDecision = await this.shouldDeferIdleForPendingImmediateDelivery(
            this.session,
            generation,
            pendingIds,
          );
          if (deliveryDecision === 'discard') {
            this.flog.info('[msg-flow] sdk idle received', {
              aborted,
              decision: 'discarded',
              reason: 'queued-immediate-delivery-started',
              generation: generation ?? null,
              textBlocks: this.textBlocksThisTurn,
              inFlightImmediateCount: this.immediateCount(generation),
            });
            this.flog.info('[msg-flow] idle discarded', {
              reason: 'queued-immediate-delivery-started',
              generation: generation ?? null,
              pendingMessageIds: pendingIds,
            });
            return;
          }
          inFlightImmediateCount = this.immediateCount(generation);
          if (inFlightImmediateCount === 0 && deliveryDecision === 'defer') {
            this.flog.info('[msg-flow] sdk idle received', {
              aborted,
              decision: 'deferred',
              reason: 'pending-immediate-delivery',
              generation: generation ?? null,
              textBlocks: this.textBlocksThisTurn,
              inFlightImmediateCount,
            });
            this.armDeferredImmediateDeliveryIdle(
              this.session,
              generation,
              aborted,
              pendingIds,
              { sessionId: this.session.sessionId, eventId: event.id, event },
            );
            return;
          }
        }
      }
      const deferred = (generation !== undefined || nativeActive)
        && !ignoredReason
        && !aborted
        && inFlightImmediateCount > 0;
      if (deferred) {
        this.deferredIdle = {
          generation,
          aborted,
          successes: 0,
          failures: 0,
        };
      }
      const decision = ignoredReason ? 'ignored' : deferred ? 'deferred' : 'accepted';
      if (decision !== 'ignored' && !aborted && this.session
        && (!nativeStop || nativeStop.reason === 'task_complete')) {
        this.completedTurnBoundary = { sessionId: this.session.sessionId, eventId: event.id, event };
      }
      this.flog.info('[msg-flow] sdk idle received', {
        aborted,
        decision,
        reason: ignoredReason
          ?? (deferred
            ? 'immediate-send-in-flight'
            : aborted
              ? 'aborted'
              : 'no-immediate-send-in-flight'),
        generation: generation ?? null,
        textBlocks: this.textBlocksThisTurn,
        inFlightImmediateCount,
      });
      if (decision === 'deferred') {
        this.flog.info('[msg-flow] idle deferred', {
          reason: 'immediate-send-in-flight',
          generation: generation ?? null,
          inFlightImmediateCount,
        });
      } else if (decision === 'accepted') {
        this.flog.info('[msg-flow] idle accepted', {
          reason: aborted ? 'aborted' : 'no-immediate-send-in-flight',
          generation: generation ?? null,
          inFlightImmediateCount,
        });
      } else {
        this.flog.info('[msg-flow] idle ignored', {
          reason: ignoredReason,
          generation: generation ?? null,
        });
      }
      if (decision !== 'accepted') return;
      if (generation === undefined) {
        await this.finishTurn(aborted);
        return;
      }
      if (this.textBlocksThisTurn === 0 && this.taskCompletions.length === 0 && !aborted) {
        this.flog.warn('turn ended with no text');
      }
      await this.finishTurn(aborted, generation);
      return;
    }

    if (type === 'session.shutdown') {
      this.runtimeStateVersion++;
      this.flog.warn('session.shutdown received', {
        active: this.dispatcher.isActive(),
        sdkTurnInFlight: this.sdkTurnInFlight,
        textBlocks: this.textBlocksThisTurn,
      });
      // A shutdown is a terminal SDK error, not a successful turn boundary.
      // Resolve local state so the queue cannot wedge, but never treat this as
      // the normal Copilot completion signal.
      if (this.dispatcher.isActive() || this.sdkTurnInFlight || this.nativeTurnStarted || this.nativeSteeredEventIds.length > 0) {
        const generation = this.dispatcher.currentGeneration();
        const error = new Error('Copilot session shut down before turn completion');
        this.markActiveMessagesFailed(error);
        void this.reportTurnFailure(
          'Sorry — the Copilot session shut down before this turn completed.',
          this.dispatcher.currentItem()?.meta,
        );
        const completion = this.finishTurn(false, generation);
        if (generation !== undefined) {
          this.signalGuardedStopTerminal(generation, error, completion);
        }
        await completion;
      }
      return;
    }
  }

  private finishTurn(aborted = false, expectedGeneration?: number): Promise<void> {
    if (this.finishingTurn) return this.finishingTurn;
    const reviewTurn = this.reviewTurn;
    const completion = this.completeTurn(aborted, expectedGeneration);
    this.finishingTurn = completion;
    void completion.then(
      () => {
        if (this.finishingTurn === completion) this.finishingTurn = null;
        this.releaseExternalBusyIfIdle();
      },
      () => {
        if (this.finishingTurn === completion) this.finishingTurn = null;
        if (this.reviewTurn === reviewTurn) this.endReviewTurn();
      },
    );
    return completion;
  }

  private releaseExternalBusyIfIdle(): void {
    if (!this.done && this.managedEventsPending === 0
      && !this.nativeSdkTurnInFlight && !this.sdkTurnInFlight && !this.finishingTurn)
      this.dispatcher.setExternalBusy(false);
  }

  private async completeTurn(
    aborted: boolean,
    expectedGeneration?: number,
  ): Promise<void> {
    // Only Twin-admitted turns live in `ConversationMessageDispatcher`.
    // Copilot CLI native turns finalize here without creating or completing
    // a synthetic dispatcher turn; only messages explicitly steered into the
    // native turn report `onTurnComplete` / `onTurnCanceled`.
    const active = this.dispatcher.beginFinalization(expectedGeneration);
    if (!active && expectedGeneration !== undefined) {
      this.flog.warn('[msg-flow] ignored stale finish request', {
        expectedGeneration,
      });
      return;
    }
    const wasTwinTurn = active !== null;
    const wasNativeTurn = !wasTwinTurn && (this.nativeTurnStarted || this.sdkTurnInFlight);
    const nativeConsumedIds = wasTwinTurn ? [] : [...this.nativeSteeredEventIds];
    const nativeGuardedStopFinalization = !wasTwinTurn && aborted && this.nativeGuardedStop;
    const reviewTurn = this.reviewTurn;
    const guardedStopFinalization = !!(
      active
      && aborted
      && this.guardedStopGeneration === active.generation
    );
    if (guardedStopFinalization) {
      try {
        this.opts.onTurnCanceled?.(active!.consumedEventIds);
      } catch (err) {
        this.flog.error('onTurnCanceled threw', {
          eventIds: active!.consumedEventIds,
          err: (err as Error).message,
        });
      }
    } else if (nativeGuardedStopFinalization && nativeConsumedIds.length > 0) {
      try {
        this.opts.onTurnCanceled?.(nativeConsumedIds);
      } catch (err) {
        this.flog.error('onTurnCanceled threw', {
          eventIds: nativeConsumedIds,
          err: (err as Error).message,
        });
      }
    }
    this.deferredIdle = null;
    this.clearDeferredImmediateDeliveryIdle();
    const endedMeta = active?.opener.meta ?? this.activeNativeScheduleCaller;
    if (!aborted && this.taskCompletions.length > 0) {
      const report = this.pendingCompletionReport();
      const repeatsCandidate = report === this.lastAssistantMessage
        || this.opts.outboundRetry?.enabled() && report.trim() === this.lastAssistantMessage.trim();
      if (report && !repeatsCandidate && report !== this.retryCompletionHandled) {
        try {
          await this.deliverReply(report, this.taskCompletionReplyMeta(endedMeta));
        } catch (err) {
          const error = err instanceof Error ? err : new Error(String(err));
          this.flog.error('native task completion reply failed', { err: error.message });
          this.markActiveMessagesFailed(error);
        }
      }
    }
    const telemetry = this.turnTelemetry;
    if (wasTwinTurn && !aborted && telemetry?.idle && telemetry.seen && telemetry.complete) {
      try {
        this.opts.onTurnCredits?.({
          conversationId: this.opts.conversationId, turnId: telemetry.turnId,
          identityId: telemetry.identityId,
          startedAt: telemetry.startedAt, finishedAt: Date.now(), creditNano: telemetry.creditNano,
          ...(telemetry.actualSenderId ? { actualSenderId: telemetry.actualSenderId } : {}),
          ...(telemetry.invitationId ? { invitationId: telemetry.invitationId } : {}),
        });
      } catch (error) {
        this.flog.error('turn credit write failed', { turnId: telemetry.turnId, error: String(error) });
      }
    }
    // Flush any usage we observed during this turn.
    if (this.turnUsageSeen) {
      try {
        this.opts.onTurnUsage?.({
          input: this.turnInputTokens,
          output: this.turnOutputTokens,
          messages: 1,
          costUsd: this.turnCostUsd > 0 ? this.turnCostUsd : undefined,
        });
      } catch (err) {
        this.flog.error('onTurnUsage threw', { err: (err as Error).message });
      }
    }
    // SDK event callbacks are dispatched independently. assistant.idle can
    // therefore arrive while an earlier assistant.message callback is still
    // posting. Let those callbacks finish buffering/delivering before
    // onTurnEnd resolves the turn's final held prose block. Neither dequeue nor
    // the next queued turn may cross either delivery gate.
    this.flog.info('[msg-flow] reply drain start', {
      generation: active?.generation ?? null,
      callbacksInFlight: this.replyCallbacksInFlight.size,
      consumedEventIds: active?.consumedEventIds ?? [],
    });
    await this.waitForReplyCallbacks();
    try {
      await this.retractFusionReplies(() => true);
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      this.flog.error('Fusion terminal cleanup failed; continuing turn finalization', {
        generation: active?.generation ?? null, err: message,
      });
      await this.reportTurnFailure(
        `Fusion could not delete rejected output: ${message}. The reply remains visible; cleanup will retry.`,
        endedMeta,
      );
    }
    this.flog.info('[msg-flow] reply drain end', {
      generation: active?.generation ?? null,
      callbacksInFlight: this.replyCallbacksInFlight.size,
    });
    if (wasTwinTurn || wasNativeTurn || this.hasNativeSessionPeer() || this.pendingSuperTurn) {
      this.flog.info('[msg-flow] onTurnEnd start', {
        generation: active?.generation,
        aborted,
      });
      try {
        await this.opts.onTurnEnd?.(endedMeta, aborted);
      } catch (err) {
        this.flog.error('onTurnEnd failed', { err: (err as Error).message });
      }
      this.flog.info('[msg-flow] onTurnEnd end', {
        generation: active?.generation,
        aborted,
      });
    }

    this.textBlocksThisTurn = 0;
    this.taskCompletions = [];
    this.taskCompletionMeta = undefined;
    this.lastAssistantMessage = '';
    this.turnEmittedAssistantEnvelope = false;
    this.sameStepTaskCompleteEnvelope = false;
    this.lastAssistantReplyKey = undefined;
    this.completionEchoes.clear();
    this.retryCompletionHandled = undefined;
    this.completionModelId = undefined;
    this.activeRequestIds.clear();
    this.observedUserMessageIds.clear();
    this.pendingImmediateDeliveries.clear();
    this.activeNativeScheduleCaller = undefined;
    this.turnInputTokens = 0;
    this.turnOutputTokens = 0;
    this.turnCostUsd = 0;
    this.turnUsageSeen = false;
    this.turnRecovery = {};
    this.turnTelemetry = null;
    this.sdkTurnInFlight = false;
    this.nativeTurnStarted = false;
    this.nativeSteeredEventIds = [];
    this.nativeGuardedStop = false;
    this.pendingSuperTurn = false;
    this.lastActivityAt = this.now();
    if (this.reviewTurn === reviewTurn) this.endReviewTurn();
    if (wasTwinTurn) {
      this.dispatcher.completeFinalization(active.generation);
      this.openerSendLifecycle.delete(active.generation);
      if (guardedStopFinalization) {
        this.guardedStopGeneration = null;
        this.guardedStopPhase = null;
        this.deferredGuardedStopIdle = null;
      }
    } else if (nativeConsumedIds.length > 0) {
      const boundary = this.completedTurnBoundary;
      this.completedTurnBoundary = undefined;
      try {
        this.opts.onTurnComplete?.(nativeConsumedIds, boundary);
      } catch (err) {
        this.flog.error('onTurnComplete failed for native-steered input', {
          consumedEventIds: nativeConsumedIds,
          err: (err as Error).stack ?? String(err),
        });
      }
    } else {
      this.completedTurnBoundary = undefined;
      this.flog.info('finishTurn: spontaneous turn boundary (no twin turn in flight) — skipping onTurnComplete dequeue');
    }
    try { await this.forwardDiagnosticResults(); }
    catch (error) {
      this.flog.error('diagnosis result forwarding failed after turn completion', {
        sessionId: this.session?.sessionId, error: error instanceof Error ? error.stack : String(error),
      });
    }
  }

  outboundRetryContext(): OutboundRetryContext | undefined {
    if (!this.session || this.done) return undefined;
    return {
      sessionId: this.session.sessionId,
      sessionEpoch: this.sessionEpoch,
      generation: this.dispatcher.latestGeneration(),
    };
  }

  requestOutboundRetry(
    candidateId: string, retryable: boolean | 'technical', reason?: string,
    context = this.outboundRetryContext(),
    candidate?: OutboundRetryCandidate,
  ): boolean {
    const retry = this.opts.outboundRetry;
    const current = () => !this.done && this.session?.sessionId === context?.sessionId
      && this.sessionEpoch === context?.sessionEpoch
      && this.dispatcher.latestGeneration() === context?.generation;
    if (!this.sourceConfig?.hooks?.handlers?.onAgentStop || !retry || !context || !current()) return false;
    if (!this.nativeSdkTurnInFlight) {
      if (retryable === false) retry.request(candidateId, false, reason, candidate);
      return false;
    }
    if (retryable === true && this.dispatcher.queueDepth() > 0) return false;
    return retry.request(candidateId, retryable, reason, candidate);
  }

  private beginReviewTurn(): void {
    this.endReviewTurn();
    this.reviewTurn = { id: randomUUID(), controller: new AbortController() };
  }

  private endReviewTurn(): void {
    const turn = this.reviewTurn;
    this.reviewTurn = undefined;
    turn?.controller.abort();
    turn?.events?.splice(0);
  }

  private async deliverReply(
    text: string,
    meta?: TurnMeta | Promise<TurnMeta | undefined>,
    options?: ReplyDelivery,
  ): Promise<void | ReplyReceipt> {
    const metadata = Promise.resolve(meta).then(
      value => ({ ok: true as const, value }),
      error => ({ ok: false as const, error }),
    );
    const previous = [...this.replyCallbacksInFlight].at(-1);
    let receipt: void | ReplyReceipt = undefined;
    const send = async () => {
      const resolved = await metadata;
      if (!resolved.ok) throw resolved.error;
      receipt = await this.opts.onReply(text, resolved.value, options);
    };
    const delivery = previous ? previous.then(send, send) : send();
    this.replyCallbacksInFlight.add(delivery);
    try {
      await delivery;
      return receipt;
    } finally {
      this.replyCallbacksInFlight.delete(delivery);
    }
  }

  private async retractFusionReplies(
    matches: (reply: { fusionId: string; phaseId?: string }) => boolean,
  ): Promise<void> {
    for (const [key, reply] of this.fusionReplies) {
      if (!matches(reply)) continue;
      try {
        const receipt = await reply.receipt;
        await receipt?.retract();
        this.fusionReplies.delete(key);
      } catch (err) {
        this.flog.error('Fusion reply retraction failed', {
          fusionId: reply.fusionId, phaseId: reply.phaseId, err: String(err),
        });
        throw err;
      }
    }
  }

  private async waitForReplyCallbacks(): Promise<void> {
    while (this.replyCallbacksInFlight.size > 0) {
      await Promise.allSettled([...this.replyCallbacksInFlight]);
    }
  }
}

/**
 * Normalize an `assistant.message.data.content` value into a single string.
 * The current SDK emits a `string`, but the field has historically appeared
 * as a `[{type:'text', text}]` array — handle both so we don't regress on
 * an SDK update.
 */
function extractAssistantText(content: unknown): string | null {
  if (typeof content === 'string') return content.length > 0 ? content : null;
  if (Array.isArray(content)) {
    const parts: string[] = [];
    for (const block of content) {
      const b = block as { type?: string; text?: string };
      if (b?.type === 'text' && typeof b.text === 'string') parts.push(b.text);
    }
    const joined = parts.join('\n');
    return joined.length > 0 ? joined : null;
  }
  return null;
}
