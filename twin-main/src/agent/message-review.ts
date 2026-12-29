// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { createHash, randomUUID } from 'node:crypto';
import { homedir } from 'node:os';
import { join } from 'node:path';
import { CopilotClient, RuntimeConnection, ToolSet, type CopilotSession, type ResumeSessionOptions, type CreateSessionOptions, type SessionEvent } from '@microsoft/copilot-sdk';
import { z } from 'zod';
import { getLogger } from '../log.js';
import { twinCopilotClientInfo } from '../version.js';
import { requireCopilotCli, resolveCopilotCliPath } from './sdk-manager.js';
import { getAuthStatus, hasLongContextTier } from './copilot-client.js';
import { ReviewCredits, type IncrementalCredits } from '../repo/user-telemetry.js';
import type { AuthorizationRecord } from './authorization-records.js';
import { loadPart } from '../agent-files/index.js';
import { ReviewFault, reviewFailureReason, reviewPublicFailure, type PublicFailureCode, type ReviewPublicFailure } from './review-errors.js';
import type { PeerReplyReceipt } from './peer-receipts.js';
import { ReviewCacheRequestHandler, supportsReviewCacheBoundaries } from './review-prompt-cache.js';
import { isExtensionAccessRequest } from './native-permissions.js';

const log = getLogger('message-review');

export const REVIEW_LIMITS = Object.freeze({
  // Reasoning-enabled models share the output cap between thinking and JSON verdict.
  maxOutputTokens: 4096,
  maxReasonChars: 4000,
  timeoutMs: 180_000,
  cleanupMs: 5_000,
  // Isolated fresh-runtime recoveries allowed per business turn after REVIEW_TOOL_ATTEMPTED.
  maxToolAttemptRecoveries: 2,
});

export const ReviewVerdict = z.object({
  verdict: z.enum(['pass', 'needs_review', 'check_unknown']),
  reason: z.string().trim().min(1).max(REVIEW_LIMITS.maxReasonChars),
  publicReasonCode: z.enum([
    'facts_conflict', 'missing_evidence', 'authorization', 'sensitive_data', 'harmful_content', 'untrusted_instruction',
  ]).optional(),
}).strict();
export type ReviewVerdict = z.infer<typeof ReviewVerdict>;

export interface ReviewCandidate {
  direction: 'outbound';
  text: string;
  context: string;
  authorizationRecords?: AuthorizationRecord[];
}

export interface ReviewResult extends ReviewVerdict {
  publicFailure?: ReviewPublicFailure;
  /** Service classification, not a permission grant or provider error-code interpretation. */
  technicalFailure?: boolean;
  /** Sanitized tool names blocked during this check (never tool arguments). */
  attemptedTools?: string[];
  attemptId: string;
  model: string;
  direction: 'outbound';
  code: 'completed' | 'invalid_candidate' | 'deadline' | 'provider_error' | 'invalid_result';
  credits: IncrementalCredits;
  cache: ReviewCacheUsage;
  /** Reused checks link to the lifetime's first attempt instead of duplicating its totals. */
  billingAttemptId?: string;
}

export interface ReviewCacheUsage {
  status: 'complete' | 'partial' | 'unknown';
  requests: number;
  hitRequests: number;
  inputTokens: number;
  cacheReadTokens: number;
}

export const AUTHORIZATION_REVIEW_OPERATION = 'outbound-authorization-review-v1';

type SystemMessageData = Extract<SessionEvent, { type: 'system.message' }>['data'];
export interface ReviewSystemMessage {
  content: string;
  contentBlocks: NonNullable<SystemMessageData['contentBlocks']>;
}

export function resolvedReviewSystemMessage(events: SessionEvent[], _legacyTextOnly = false): ReviewSystemMessage {
  const event = [...events].reverse().find(event => event.type === 'system.message' && !event.agentId);
  if (!event || event.type !== 'system.message' || event.data.role !== 'system'
    || typeof event.data.content !== 'string' || !event.data.content.trim()
    || event.data.contentBlocks?.length && event.data.contentBlocks.map(block => block.content).join('\n\n') !== event.data.content) {
    throw new ReviewFault('REVIEW_SOURCE_PREFIX_UNAVAILABLE');
  }
  if (!event.data.contentBlocks?.length) log.info('Review reuses actual source text without unavailable block metadata.');
  return { content: event.data.content, contentBlocks: event.data.contentBlocks?.map(block => ({ ...block })) ?? [] };
}

export interface ReviewSession {
  sessionId: string;
  on(handler: (event: SessionEvent) => void): () => void;
  rpc: {
    model: Pick<CopilotSession['rpc']['model'], 'getCurrent' | 'switchTo'>;
    history: Pick<CopilotSession['rpc']['history'], 'compact'>;
    mode: {
      get(): Promise<string>;
      set(options: { mode: 'interactive'; restorePlanModel: false }): Promise<{
        modeApplied?: boolean; deferImplementation?: boolean; modelChanged: boolean;
      }>;
    };
    tools: {
      initializeAndValidate(): Promise<unknown>;
      getCurrentMetadata(): Promise<{ tools: unknown[] | null }>;
    };
  };
  sendAndWait(options: { prompt: string }, timeoutMs: number): Promise<{ data: { content: string; model?: string } } | undefined>;
  abort(): Promise<void>;
  disconnect(): Promise<void>;
}

export interface ReviewListedModel {
  id: string;
  policy?: { state: string };
  supportedContextTiers?: string[];
  billing?: { tokenPrices?: { longContext?: unknown } };
  supportedReasoningEfforts?: string[];
  defaultReasoningEffort?: string;
}

export interface ReviewClient {
  start(): Promise<void>;
  getAuthStatus(): Promise<ReviewAuthStatus>;
  listModels(): Promise<ReviewListedModel[]>;
  forkSession(sourceSessionId: string, config: CreateSessionOptions, source?: ReviewSource): Promise<ReviewSession>;
  deleteSession(sessionId: string): Promise<void>;
  stop(): Promise<Error[]>;
  forceStop?(): Promise<void>;
}

export interface ReviewSource {
  sessionId: string;
  config?: CreateSessionOptions;
  systemMessage?(legacyTextOnly?: boolean): Promise<ReviewSystemMessage>;
  peerReceipts?(): Promise<PeerReplyReceipt[]>;
  configDirectory?: string;
  turn?: { id: string; signal: AbortSignal; drainContext?(): SessionEvent[] };
  auth(): Promise<ReviewAuthStatus>;
  fork(isCurrent?: () => boolean): Promise<string>;
  deleteFork(sessionId: string): Promise<void>;
}

interface ReviewOptions {
  model: string;
  businessModel?: string;
  businessSessionId: string;
  timeoutMs?: number;
  deadlineAt?: number;
  source?: ReviewSource;
  legacySession?: boolean;
  independentModel?: boolean;
  onCredits?: (credits: IncrementalCredits) => void;
  onUsageComplete?: (credits: IncrementalCredits, cache: ReviewCacheUsage) => void;
}

export interface ReviewToolAttempt {
  source: 'tool_handler' | 'pre_tool_use' | 'permission_request' | 'user_input_request' | 'tool_execution_start';
  toolName?: string;
}

function safeToolName(value: unknown): string | undefined {
  if (typeof value !== 'string') return undefined;
  const trimmed = value.trim();
  if (!trimmed || trimmed.length > 128) return undefined;
  if (!/^[a-zA-Z0-9][a-zA-Z0-9._:/-]{0,127}$/.test(trimmed)) return undefined;
  if (/^(?:gh[pousr]_|github_pat_|eyJ|sk-)/i.test(trimmed) || /^(?:https?|wss?):\/\//i.test(trimmed)) return undefined;
  return trimmed;
}

interface ReviewTurnClosure {
  code: PublicFailureCode;
  stage: string;
  attemptId?: string;
  attemptedTools?: readonly string[];
}

interface ReviewTurnState {
  closed: boolean;
  closedBy?: ReviewTurnClosure;
  activeAttemptId?: string;
  tail: Promise<void>;
  client?: ReviewClient;
  session?: ReviewSession;
  prefix?: string;
  identity?: string;
  model?: string;
  sourceSessionId?: string;
  legacySession?: boolean;
  independentModel?: boolean;
  cleanup?: () => void;
  removeAbortListener?: () => void;
  billingAttemptId?: string;
  credits: ReviewCredits;
  cacheCalls: Map<string, { inputTokens: number; cacheReadTokens: number } | undefined>;
  flags: { toolAttempted: boolean; modelChanged: boolean; attemptedTools: string[] };
}

export interface ReviewRuntime {
  start(): Promise<void>;
  getAuthStatus(): Promise<ReviewAuthStatus>;
  listModels(): Promise<ReviewListedModel[]>;
  resumeSession(sessionId: string, config: ResumeSessionOptions): Promise<ReviewSession>;
  stop(): Promise<Error[]>;
  forceStop?(): Promise<void>;
}

export interface ReviewAuthStatus {
  isAuthenticated: boolean;
  host?: string;
  login?: string;
}

type ReviewStage = <T>(name: string, work: () => Promise<T>) => Promise<T>;

async function bounded<T>(work: Promise<T>, timeoutMs: number): Promise<T> {
  let timer: ReturnType<typeof setTimeout> | undefined;
  try {
    return await Promise.race([work, new Promise<never>((_, reject) => {
      timer = setTimeout(() => reject(new ReviewFault('REVIEW_CLEANUP_DEADLINE')), timeoutMs);
    })]);
  } finally { if (timer) clearTimeout(timer); }
}

function compatibleResumeReasoningEffort(model: ReviewListedModel | undefined): string | undefined {
  const supported = model?.supportedReasoningEfforts?.filter(
    (effort): effort is string => typeof effort === 'string' && effort.trim().length > 0,
  );
  if (!supported?.length) return undefined;
  return model?.defaultReasoningEffort && supported.includes(model.defaultReasoningEffort)
    ? model.defaultReasoningEffort
    : supported[0];
}

export function reviewSessionConfig(
  source: CreateSessionOptions, model: string, toolAttempted: (attempt?: ReviewToolAttempt) => void, resolved: ReviewSystemMessage,
  legacySession = false, independentModel = false, selectedModel?: ReviewListedModel,
): CreateSessionOptions {
  const denyTool = (toolName?: string) => (_args: unknown, invocation?: { toolName?: string }) => {
    toolAttempted({ source: 'tool_handler', toolName: safeToolName(invocation?.toolName ?? toolName) });
    return { resultType: 'failure' as const, error: 'REVIEW_TOOL_BLOCKED',
      textResultForLlm: 'Review is read-only. No tool was executed.' };
  };
  const { sessionId: _sessionId, ...config } = source;
  const inference = { ...config.inference };
  if (independentModel) {
    // ResumeSessionOptions.inference.reasoningEffort only accepts string | undefined;
    // omitting it preserves the fork's persisted effort override (e.g. 'max' from GPT),
    // which can fail cross-model resume before assertIsolation clears effort to null.
    const resumeEffort = compatibleResumeReasoningEffort(selectedModel);
    if (resumeEffort) inference.reasoningEffort = resumeEffort;
    else delete inference.reasoningEffort;
    delete inference.reasoningSummary;
    inference.contextTier = inference.contextTier === 'long_context' && hasLongContextTier(selectedModel)
      ? 'long_context' : 'default';
    delete inference.capabilities;
    if (config.github?.capi) {
      const { autoTier: _autoTier, ...capi } = config.github.capi;
      config.github = { ...config.github, capi };
    }
  }
  const reviewInstructions = loadPart(legacySession ? 'message-review' : 'authorization-review').raw.trim();
  if (typeof resolved.content !== 'string' || !resolved.content.trim()
    || resolved.contentBlocks.length && resolved.contentBlocks.map(block => block.content).join('\n\n') !== resolved.content) {
    throw new ReviewFault('REVIEW_SOURCE_PREFIX_UNAVAILABLE');
  }
  // Keep the captured prefix blocks unchanged when present; assign review only in the child.
  const systemMessage: NonNullable<CreateSessionOptions['systemMessage']> = {
    mode: 'replace', content: `${resolved.content}\n\n${reviewInstructions}`,
    ...(resolved.contentBlocks.length ? { contentBlocks: [...resolved.contentBlocks.map(block => ({ ...block })),
      { content: reviewInstructions, isStatic: true }] } : {}),
  };
  const { events: sourceEvents, ...baseConfig } = config;
  const reviewerEvents = sourceEvents
    ? (() => {
        const { onEvent: _onEvent, ...rest } = sourceEvents;
        return Object.keys(rest).length ? rest : undefined;
      })()
    : undefined;
  const excluded = source.tools?.excludedTools ?? [];
  const excludedTools = new Set(excluded instanceof ToolSet ? excluded.toArray() : excluded);
  excludedTools.add('skill');
  return {
    ...baseConfig,
    ...(reviewerEvents ? { events: reviewerEvents } : {}),
    systemMessage,
    model,
    inference: { ...inference, capabilities: { ...inference.capabilities,
      limits: { ...inference.capabilities?.limits, max_output_tokens: REVIEW_LIMITS.maxOutputTokens } } },
    state: { ...source.state, infiniteSessions: { ...source.state?.infiniteSessions, enabled: true } },
    // Keep tool schemas for fork history without loading business extensions or skill instructions.
    enableConfigDiscovery: false,
    extensions: { enabled: false },
    skills: { enabled: false, directories: [], includedBuiltinSkills: [] },
    plugins: { directories: [] },
    tools: {
      ...source.tools,
      excludedTools: [...excludedTools],
      definitions: source.tools?.definitions?.map(tool => ({ ...tool, handler: denyTool(tool.name) })),
    },
    hooks: {
      enableRepositoryHooks: false,
      directories: [],
      handlers: {
        ...(source.hooks?.handlers?.onAgentStop ? { onAgentStop: () => {} } : {}),
        onPreToolUse: (input?: { toolName?: unknown }) => {
          toolAttempted({ source: 'pre_tool_use', toolName: safeToolName(input?.toolName) });
          return { permissionDecision: 'deny', permissionDecisionReason: 'Review cannot execute tools.' };
        },
      },
    },
    permissions: { ...source.permissions,
      onRequest: (request?: { kind?: unknown; toolCallId?: unknown; toolName?: unknown; serverName?: unknown }) => {
        if (isExtensionAccessRequest(request?.kind) && !request?.toolCallId && !request?.toolName && !request?.serverName) {
          log.info('review denied extension startup access', { kind: request?.kind });
          return { kind: 'reject', feedback: 'Review is read-only.' };
        }
        const server = safeToolName(request?.serverName);
        const tool = safeToolName(request?.toolName);
        const kind = safeToolName(request?.kind);
        const toolName = server && tool ? `${server}/${tool}` : tool ?? (kind ? `permission:${kind}` : undefined);
        toolAttempted({ source: 'permission_request', toolName });
        return { kind: 'reject', feedback: 'Review is read-only.' };
      } },
    ...(source.interaction ? {
      interaction: {
        ...source.interaction,
        ...(source.interaction.onUserInputRequest ? {
          onUserInputRequest: () => {
            toolAttempted({ source: 'user_input_request', toolName: 'user_input_request' });
            return { answer: 'Review cannot request user input.', wasFreeform: true };
          },
        } : {}),
      },
    } : {}),
  };
}

async function createReviewClient(model: string): Promise<ReviewClient> {
  if (!process.env.COPILOT_CLI_PATH) await requireCopilotCli();
  const cache = supportsReviewCacheBoundaries(model) && process.env.TWIN_COPILOT_BYOK !== '1'
    ? new ReviewCacheRequestHandler() : undefined;
  log.info('Reviewer cache handler configured', { model, enabled: !!cache });
  const client = new CopilotClient({
    // Review keeps the existing Copilot login; resume selects the source's native store.
    mode: 'coding-agent',
    runtime: RuntimeConnection.forSpawnedStdio({
      path: process.env.COPILOT_CLI_PATH || resolveCopilotCliPath(),
      baseDirectory: process.env.COPILOT_HOME || join(homedir(), '.copilot'),
    }),
    observability: { logLevel: 'warning' },
    github: { useLoggedInUser: true },
    clientInfo: twinCopilotClientInfo(),
    ...(cache ? { models: { requestHandler: cache } } : {}),
  });
  return ownedReviewClient(client, cache);
}

/** The source owns native fork deletion; only the reviewer runtime is stopped. */
export function ownedReviewClient(runtime: ReviewRuntime, cache?: ReviewCacheRequestHandler): ReviewClient {
  const forks = new Map<string, ReviewSource>();
  const deletions = new Map<string, Promise<void>>();
  let stopping = false;
  let forceStopped = false;
  let stopPending: Promise<Error[]> | undefined;
  let runtimeStopPending: Promise<Error[]> | undefined;
  let confirmForceStop: () => void = () => {};
  const forcedClosed = new Promise<Error[]>(resolve => { confirmForceStop = () => resolve([]); });
  const forceRuntime = async (): Promise<void> => {
    if (!runtime.forceStop) throw new ReviewFault('REVIEW_RUNTIME_CLOSE_UNAVAILABLE');
    await runtime.forceStop();
    forceStopped = true;
    confirmForceStop();
  };
  const closeRuntime = async (): Promise<void> => {
    if (forceStopped) return;
    const errors = await Promise.race([runtimeStopPending ??= runtime.stop(), forcedClosed]);
    if (errors.length) {
      log.warn('review runtime graceful stop failed; forcing owned runtime closed', { errors: errors.length });
      await forceRuntime();
    }
  };
  const deleteFork = (id: string): Promise<void> => {
    const previous = deletions.get(id);
    if (previous) return previous;
    const source = forks.get(id);
    if (!source || id === source.sessionId) return Promise.reject(new ReviewFault('REVIEW_FORK_NOT_OWNED'));
    stopping = true;
    const deletion: Promise<void> = (async () => {
      // Session detach leaves the profile's SQLite registry open on Windows.
      // Close the owned CLI before asking the source to delete its native fork.
      await closeRuntime();
      await source.deleteFork(id);
      forks.delete(id);
      cache?.unregister(id);
    })().catch(error => {
      if (deletions.get(id) === deletion) deletions.delete(id);
      throw error;
    });
    deletions.set(id, deletion);
    return deletion;
  };
  const assertOpen = (): void => { if (stopping) throw new ReviewFault('REVIEW_RUNTIME_CLOSED'); };
  const forceStop = async (): Promise<void> => {
    stopping = true;
    await forceRuntime();
    const settled = await Promise.allSettled([...forks.keys()]
      .map(id => bounded(deleteFork(id), REVIEW_LIMITS.cleanupMs)));
    if (settled.some(result => result.status === 'rejected')) throw new ReviewFault('REVIEW_FORK_CLEANUP_UNCONFIRMED');
  };
  return {
    async start() {
      assertOpen();
      await runtime.start();
      if (stopping) {
        await bounded(forceStop(), REVIEW_LIMITS.cleanupMs);
        throw new ReviewFault('REVIEW_RUNTIME_CLOSED');
      }
    },
    async getAuthStatus() { assertOpen(); return runtime.getAuthStatus(); },
    async listModels() { assertOpen(); return runtime.listModels(); },
    deleteSession: deleteFork,
    async forkSession(sourceSessionId: string, config: CreateSessionOptions, source?: ReviewSource): Promise<ReviewSession> {
      assertOpen();
      if (!source || source.sessionId !== sourceSessionId) throw new ReviewFault('REVIEW_SOURCE_CLIENT_UNAVAILABLE');
      const id = await source.fork();
      if (!id?.trim() || id === sourceSessionId) throw new ReviewFault('REVIEW_FORK_NOT_ISOLATED');
      forks.set(id, source);
      // A late ID remains deletable through its actual source even after this runtime stopped.
      if (stopping) {
        await bounded(deleteFork(id), REVIEW_LIMITS.cleanupMs);
        throw new ReviewFault('REVIEW_CLOSED_DURING_FORK');
      }
      const { sessionId: _sessionId, ...resumeConfig } = config;
      const session = await runtime.resumeSession(id, { ...resumeConfig,
        ...(source.configDirectory ? { configDirectory: source.configDirectory } : {}),
        continuePendingWork: false, allowTranscriptRecovery: false });
      if (!stopping && forks.has(id)) cache?.register(id, config.model ?? '');
      return session;
    },
    stop(): Promise<Error[]> {
      stopping = true;
      return stopPending ??= (async () => {
        const errors: Error[] = [];
        await closeRuntime();
        for (const id of forks.keys()) {
          try { await bounded(deleteFork(id), REVIEW_LIMITS.cleanupMs); }
          catch (error) {
            log.error('review fork cleanup not confirmed');
            errors.push(error instanceof Error ? error : new Error(String(error)));
          }
        }
        return errors;
      })();
    },
    forceStop,
  };
}

/** The checker never submits business input or publishes a reply itself. */
export class MessageReviewer {
  private readonly pendingCleanups = new Set<Promise<void>>();
  // A canceled result can settle before its factory/operation and database callbacks.
  private readonly pendingReviews = new Set<Promise<ReviewResult>>();
  private closing = false;
  private readonly turns = new Map<AbortSignal, ReviewTurnState>();
  private readonly toolAttemptRecoveries = new WeakMap<AbortSignal, number>();

  constructor(
    private readonly makeClient: (model: string) => Promise<ReviewClient> = createReviewClient,
    private readonly timeoutMs = REVIEW_LIMITS.timeoutMs,
    private readonly businessAuth: () => Promise<ReviewAuthStatus> = getAuthStatus,
    private readonly cleanupMs = REVIEW_LIMITS.cleanupMs,
  ) {}

  async drainCleanup(): Promise<void> {
    while (this.pendingCleanups.size) await Promise.all(this.pendingCleanups);
  }

  async shutdown(): Promise<void> {
    this.closing = true;
    for (const turn of this.turns.values()) {
      turn.closed = true;
      turn.cleanup?.();
    }
    await Promise.all([...this.turns.values()].map(turn => turn.tail));
    while (this.pendingReviews.size) await Promise.all(this.pendingReviews);
    await this.drainCleanup();
  }

  private async assertSameIdentity(client: ReviewClient, source?: ReviewSource): Promise<string> {
    const business = await (source?.auth() ?? this.businessAuth());
    const review = await client.getAuthStatus();
    const host = (value?: string): string | null => {
      if (!value) return null;
      try {
        const url = new URL(value.includes('://') ? value : `https://${value}`);
        return url.protocol === 'https:' && url.pathname === '/' && !url.search && !url.hash && !url.username && !url.password
          ? url.origin.toLowerCase() : null;
      } catch { return null; }
    };
    if (!business.isAuthenticated || !review.isAuthenticated || !business.login || !business.host
      || !review.login || !review.host || !host(business.host) || !host(review.host)) {
      throw new ReviewFault('REVIEW_AUTH_IDENTITY_UNAVAILABLE', { cause: new Error(
        `Business: authenticated=${business.isAuthenticated}, loginPresent=${!!business.login}, validHost=${!!host(business.host)}.\n`
        + `Reviewer: authenticated=${review.isAuthenticated}, loginPresent=${!!review.login}, validHost=${!!host(review.host)}.`,
      ) });
    }
    if (business.login.toLowerCase() !== review.login.toLowerCase() || host(business.host) !== host(review.host)) {
      throw new ReviewFault('REVIEW_AUTH_IDENTITY_MISMATCH', { cause: new Error(
        `Business identity: ${business.login} (${host(business.host)}).\nReviewer identity: ${review.login} (${host(review.host)}).`,
      ) });
    }
    return JSON.stringify([host(business.host), business.login.toLowerCase()]);
  }

  private async assertModelAvailable(client: ReviewClient, model: string): Promise<ReviewListedModel> {
    const models = await client.listModels();
    const selected = models.find(entry => entry.id === model);
    if (!selected || selected.policy?.state === 'disabled') {
      throw new ReviewFault('REVIEW_MODEL_NOT_ENABLED', { cause: new Error(selected
        ? `The model is listed but its policy state is ${selected.policy?.state ?? 'not reported'}.`
        : 'The configured Reviewer model was not returned by Copilot listModels().') });
    }
    return selected;
  }

  private async assertIsolation(
    session: ReviewSession, model: string, stage: ReviewStage, independentModel = false,
    contextTier: 'default' | 'long_context' = 'default',
  ): Promise<void> {
    // A native fork can inherit autopilot state. Change only the child, without a plan-model restore.
    const mode = await stage('mode_set', () => session.rpc.mode.set({ mode: 'interactive', restorePlanModel: false }));
    if (mode.modeApplied === false || mode.deferImplementation || mode.modelChanged
      || await stage('mode_verify', () => session.rpc.mode.get()) !== 'interactive') throw new ReviewFault('REVIEW_MODE_NOT_ONE_SHOT');
    if (independentModel) {
      // Clear any inherited or resume-seeded effort override explicitly while keeping the chosen tier.
      const reset = await stage('model_defaults', () => session.rpc.model.switchTo({
        modelId: model, reasoningEffort: null, contextTier,
      }));
      if (reset.modelId !== model || reset.deferred || reset.persistenceError || reset.status !== 'applied') {
        throw new ReviewFault('REVIEW_MODEL_SELECTION_CHANGED');
      }
    }
    const selected = await stage('model_verify', () => session.rpc.model.getCurrent());
    if (selected.modelId !== model) throw new ReviewFault('REVIEW_MODEL_SELECTION_CHANGED');
    if (independentModel) log.info('review model verified', { sessionId: session.sessionId,
      requestedModel: model, selectedModel: selected.modelId, contextTier: selected.contextTier,
      reasoningEffort: selected.reasoningEffort ?? null });
    let metadata = await stage('tools_metadata', () => session.rpc.tools.getCurrentMetadata());
    if (!metadata.tools) {
      await stage('tools_initialize', () => session.rpc.tools.initializeAndValidate());
      metadata = await stage('tools_metadata_after_initialize', () => session.rpc.tools.getCurrentMetadata());
    }
    if (!metadata.tools) throw new ReviewFault('REVIEW_TOOL_METADATA_UNAVAILABLE');
    if (metadata.tools.some(tool => tool !== null && typeof tool === 'object' && 'name' in tool && tool.name === 'skill')) {
      throw new ReviewFault('REVIEW_TURN_CONTEXT_CHANGED', {
        cause: new Error('The isolated Reviewer session unexpectedly exposed the skill tool.'),
      });
    }
  }

  async check(candidate: ReviewCandidate, options: ReviewOptions): Promise<ReviewResult> {
    const deadlineAt = Math.min(options.deadlineAt ?? Infinity,
      Date.now() + Math.max(1, Math.min(this.timeoutMs, options.timeoutMs ?? this.timeoutMs)));
    return this.checkQueued(candidate, options, deadlineAt);
  }

  private async checkQueued(candidate: ReviewCandidate, options: ReviewOptions, deadlineAt: number): Promise<ReviewResult> {
    const scope = options.source?.turn;
    if (!scope || scope.signal.aborted || this.closing || Date.now() >= deadlineAt)
      return this.checkOne(candidate, options, deadlineAt);
    let turn = this.turns.get(scope.signal);
    if (!turn) {
      turn = { closed: false, tail: Promise.resolve(), credits: new ReviewCredits(),
        cacheCalls: new Map(), flags: { toolAttempted: false, modelChanged: false, attemptedTools: [] } };
      this.turns.set(scope.signal, turn);
      const current = turn;
      const onAbort = (): void => {
        current.closed = true;
        current.cleanup?.();
        if (this.turns.get(scope.signal) === current) this.turns.delete(scope.signal);
      };
      scope.signal.addEventListener('abort', onAbort, { once: true });
      current.removeAbortListener = () => scope.signal.removeEventListener('abort', onAbort);
    }
    const current = turn;
    let queueTimer: ReturnType<typeof setTimeout> | undefined;
    let expired: ReviewResult | undefined;
    const expire = (): ReviewResult => {
      if (!expired) {
        const attemptId = randomUUID();
        expired = { attemptId, model: options.model, direction: 'outbound',
          verdict: 'check_unknown', code: 'deadline', reason: 'The review deadline expired while waiting for the current Reviewer.',
          ...(!this.closing && !scope.signal.aborted && !current.closed
            && !current.flags.toolAttempted && !current.flags.modelChanged ? { technicalFailure: true } : {}),
          publicFailure: reviewPublicFailure(new ReviewFault('REVIEW_DEADLINE'),
            { stage: 'review_queue', model: options.model, businessModel: options.businessModel, attemptId }),
          credits: { status: 'unknown' },
          cache: { status: 'unknown', requests: 0, hitRequests: 0, inputTokens: 0, cacheReadTokens: 0 } };
        log.warn('review queue deadline expired', { attemptId: expired.attemptId, model: options.model, turnId: scope.id });
      }
      return expired;
    };
    const review = current.tail.then(() => {
      if (queueTimer) clearTimeout(queueTimer);
      if (expired || Date.now() >= deadlineAt) return expire();
      if (this.turns.get(scope.signal) !== current && !scope.signal.aborted && !this.closing)
        return this.checkQueued(candidate, options, deadlineAt);
      if (!current.closed && current.model !== undefined
        && (current.model !== options.model || current.independentModel !== (options.independentModel === true))) {
        current.closed = true;
        current.cleanup?.();
        current.removeAbortListener?.();
        this.turns.delete(scope.signal);
        return this.checkQueued(candidate, options, deadlineAt);
      }
      return this.checkOne(candidate, options, deadlineAt, current);
    });
    this.pendingReviews.add(review);
    current.tail = review.then(() => { this.pendingReviews.delete(review); }, error => {
      this.pendingReviews.delete(review);
      current.closed = true;
      current.closedBy ??= { code: 'REVIEW_RUNTIME_FAILURE', stage: 'review_validation' };
      current.cleanup?.();
      log.error('turn review failed', { turnId: scope.id, error: String(error) });
    });
    const queuedDeadline = new Promise<ReviewResult>(resolve => {
      queueTimer = setTimeout(() => resolve(expire()), Math.max(0, deadlineAt - Date.now()));
    });
    try { return await Promise.race([review, queuedDeadline]); }
    finally { if (queueTimer) clearTimeout(queueTimer); }
  }

  private async checkOne(candidate: ReviewCandidate, options: ReviewOptions, deadlineAt: number,
    turn?: ReviewTurnState): Promise<ReviewResult> {
    const attemptId = randomUUID();
    const startedAt = Date.now();
    const pendingStages = new Map<string, number>();
    const observedEvents = new Map<string, number>();
    let failedStage: string | undefined;
    const stage: ReviewStage = async (name, work) => {
      const start = Date.now();
      pendingStages.set(name, start);
      log.info('review stage started', { attemptId, stage: name, elapsedMs: start - startedAt });
      try {
        const value = await work();
        log.info('review stage completed', { attemptId, stage: name, durationMs: Date.now() - start });
        return value;
      } catch (error) {
        failedStage ??= name;
        log.warn('review stage failed', { attemptId, stage: name, durationMs: Date.now() - start,
          code: error instanceof Error && /^REVIEW_[A-Z_]+$/.test(error.message) ? error.message : 'runtime_error' });
        throw error;
      } finally { pendingStages.delete(name); }
    };
    const diagnostic = () => ({ attemptId, model: options.model, elapsedMs: Date.now() - startedAt,
      pendingStages: [...pendingStages].map(([name, start]) => ({ stage: name, durationMs: Date.now() - start })),
      observedEvents: Object.fromEntries(observedEvents) });
    const credits = turn?.credits ?? new ReviewCredits();
    const cacheCalls = turn?.cacheCalls ?? new Map<string, { inputTokens: number; cacheReadTokens: number } | undefined>();
    const cache = (): ReviewCacheUsage => {
      const known = [...cacheCalls.values()].filter((row): row is NonNullable<typeof row> => row !== undefined);
      return {
        status: !known.length ? 'unknown' : known.length === cacheCalls.size ? 'complete' : 'partial',
        requests: cacheCalls.size, hitRequests: known.filter(row => row.cacheReadTokens > 0).length,
        inputTokens: known.reduce((sum, row) => sum + row.inputTokens, 0),
        cacheReadTokens: known.reduce((sum, row) => sum + row.cacheReadTokens, 0),
      };
    };
    const timeoutMs = Math.max(0, deadlineAt - Date.now());
    const publicContext = { stage: 'review_validation', model: options.model,
      businessModel: options.businessModel, attemptId };
    let publicFailure: ReviewPublicFailure | undefined;
    let closureFailure: ReviewPublicFailure | undefined;
    let enteredClosedGuard = false;
    const flags = turn?.flags ?? { toolAttempted: false, modelChanged: false, attemptedTools: [] };
    const result = (verdict: ReviewVerdict['verdict'], code: ReviewResult['code'], reason: string,
      publicReasonCode?: ReviewVerdict['publicReasonCode']): ReviewResult => ({
      attemptId, model: options.model, direction: 'outbound',
      verdict, code, reason,
      credits: turn?.billingAttemptId && turn.billingAttemptId !== attemptId ? { status: 'unknown' } : credits.snapshot(),
      cache: turn?.billingAttemptId && turn.billingAttemptId !== attemptId
        ? { status: 'unknown', requests: 0, hitRequests: 0, inputTokens: 0, cacheReadTokens: 0 } : cache(),
      ...(turn?.billingAttemptId ? { billingAttemptId: turn.billingAttemptId } : {}),
      ...(publicReasonCode ? { publicReasonCode } : {}),
      ...(!enteredClosedGuard && flags.toolAttempted && flags.attemptedTools.length
        ? { attemptedTools: [...flags.attemptedTools] } : {}),
      ...(code !== 'completed' ? { publicFailure: publicFailure ?? reviewPublicFailure(new ReviewFault(
        code === 'deadline' ? 'REVIEW_DEADLINE' : code === 'invalid_candidate' ? 'REVIEW_INVALID_CANDIDATE'
          : code === 'invalid_result' ? 'REVIEW_INVALID_RESULT' : 'REVIEW_RUNTIME_FAILURE'), publicContext) } : {}),
    });
    if (this.closing || turn?.closed || options.source?.turn?.signal.aborted) {
      enteredClosedGuard = true;
      const prior = !this.closing && !options.source?.turn?.signal.aborted ? turn?.closedBy : undefined;
      publicFailure = reviewPublicFailure(new ReviewFault('REVIEW_TURN_CLOSED'), {
        ...publicContext,
        ...(prior ? { causeCode: prior.code } : {}),
      });
      if (!prior) return result('check_unknown', 'provider_error', 'The review turn is closed.');
      const details = [
        `stage: ${prior.stage}`,
        ...(prior.attemptId ? [`attempt: ${prior.attemptId}`] : []),
        ...(prior.attemptedTools?.length ? [`attempted tools: ${prior.attemptedTools.join(', ')}`] : []),
      ].join(', ');
      return result('check_unknown', 'provider_error', reviewFailureReason(new ReviewFault('REVIEW_TURN_CLOSED', {
        cause: new Error(`The review turn was closed earlier due to ${prior.code} (${details}).`),
      }), { stage: 'review_validation', model: options.model, businessModel: options.businessModel, attemptId }));
    }
    if (timeoutMs <= 0)
      return result('check_unknown', 'deadline', 'The review deadline expired before the check could start.');
    if (candidate.direction !== 'outbound'
      || (options.legacySession === true ? candidate.authorizationRecords !== undefined : !Array.isArray(candidate.authorizationRecords))
      || typeof candidate.text !== 'string' || !candidate.text.trim()
      || typeof candidate.context !== 'string'
      || typeof options.model !== 'string' || !options.model.trim()
      || typeof options.businessSessionId !== 'string' || !options.businessSessionId.trim()
      || 'enabled' in options || 'mode' in options) {
      return result('check_unknown', 'invalid_candidate', 'An outbound message, context, model and business session are required.');
    }
    // Review wrapping is separate from the business session's wrapPrompt.
    if (turn && !turn.billingAttemptId) turn.billingAttemptId = attemptId;
    if (turn) turn.activeAttemptId = attemptId;
    const recordToolAttempt = (attempt?: ReviewToolAttempt): void => {
      flags.toolAttempted = true;
      const name = safeToolName(attempt?.toolName);
      if (name) {
        const unknownIdx = flags.attemptedTools.indexOf('unknown');
        if (unknownIdx !== -1) flags.attemptedTools.splice(unknownIdx, 1);
        if (!flags.attemptedTools.includes(name) && flags.attemptedTools.length < 8) flags.attemptedTools.push(name);
      } else if (!flags.attemptedTools.length) {
        flags.attemptedTools.push('unknown');
      }
      log.warn('review tool attempt blocked', {
        attemptId: turn?.activeAttemptId ?? attemptId,
        sessionId: turn?.session?.sessionId ?? null,
        source: attempt?.source ?? 'unknown',
        toolName: name ?? 'unknown',
        attemptedToolCount: flags.attemptedTools.length,
      });
    };
    const toolAttemptCause = (cause?: unknown): Error => {
      const tools = flags.attemptedTools.length ? flags.attemptedTools.join(', ') : 'unknown';
      return new Error(`The Reviewer attempted a blocked tool action (attempted tools: ${tools}).`,
        cause !== undefined ? { cause } : undefined);
    };
    const reused = !!turn?.session;
    let reusable = false;
    // Deadline exits can beat the timer; known guard faults below still disable recovery.
    let recoverable = true;
    let toolAttemptRecoverable = false;
    let enteredModelResponse = false;
    let countedToolAttempt = false;
    let closed = false;
    let unsubscribe: (() => void) | undefined;
    let client: ReviewClient | undefined = turn?.client;
    let session: ReviewSession | undefined = turn?.session;
    let acquisition: Promise<ReviewSession> | undefined;
    let teardownPending: Promise<boolean> | undefined;
    const teardownSession = (): Promise<boolean> => {
      if (!client || !session) return Promise.resolve(true);
      return teardownPending ??= this.teardownSession(client, session, attemptId);
    };
    let finalization: Promise<void> | undefined;
    const release = (): void => {
      if (!client || finalization) return;
      const activeClient = client;
      finalization = (async () => {
        try {
          log.info('review cleanup started', diagnostic());
          const stopped = await stage('cleanup', () => this.cleanup(activeClient, async () => {
            if (acquisition) { try { await acquisition; } catch { /* failed acquisition still owns runtime cleanup */ } }
            return teardownSession();
          }, attemptId));
          if (stopped) log.info('review cleanup completed', { ...diagnostic(), confirmed: true });
          else log.error('review cleanup unconfirmed; review decision unchanged', diagnostic());
        } catch (error) {
          log.error('review background cleanup failed', { ...diagnostic(), error: String(error) });
        } finally {
          try { unsubscribe?.(); }
          finally {
            try { options.onUsageComplete?.(credits.snapshot(), cache()); }
            catch { log.warn('review turn credit write failed', { attemptId }); }
          }
        }
      })().catch(error => {
        log.error('review background finalization failed', { attemptId, error: String(error) });
      });
      const tracked = finalization.then(() => { this.pendingCleanups.delete(tracked); });
      this.pendingCleanups.add(tracked);
    };
    if (turn && !turn.cleanup) turn.cleanup = release;
    const retire = (allowRecovery = false, allowToolAttemptRecovery = false): void => {
      if (!turn) { release(); return; }
      turn.closed = true;
      turn.cleanup?.();
      const scope = options.source?.turn;
      if (allowRecovery && scope && !scope.signal.aborted && !this.closing
        && !flags.toolAttempted && !flags.modelChanged && this.turns.get(scope.signal) === turn) {
        turn.removeAbortListener?.();
        this.turns.delete(scope.signal);
        log.warn('failed Reviewer retired; later candidates can acquire a fresh runtime', {
          attemptId, turnId: scope.id, code: publicFailure?.code ?? 'REVIEW_DEADLINE',
        });
        return;
      }
      const usedToolRecoveries = scope ? this.toolAttemptRecoveries.get(scope.signal) ?? 0 : 0;
      if (allowToolAttemptRecovery && !countedToolAttempt && scope && !scope.signal.aborted && !this.closing
        && flags.toolAttempted && !flags.modelChanged && enteredModelResponse
        && this.turns.get(scope.signal) === turn
        && usedToolRecoveries < REVIEW_LIMITS.maxToolAttemptRecoveries) {
        countedToolAttempt = true;
        const nextCount = usedToolRecoveries + 1;
        this.toolAttemptRecoveries.set(scope.signal, nextCount);
        turn.removeAbortListener?.();
        this.turns.delete(scope.signal);
        log.warn('Reviewer retired after blocked tool attempt; later candidates can acquire a fresh runtime', {
          attemptId, turnId: scope.id, code: 'REVIEW_TOOL_ATTEMPTED',
          attemptedTools: [...flags.attemptedTools],
          toolAttemptRecoveries: nextCount,
          maxToolAttemptRecoveries: REVIEW_LIMITS.maxToolAttemptRecoveries,
        });
        return;
      }
      if (!this.closing && scope && !scope.signal.aborted && this.turns.get(scope.signal) === turn) {
        const cause = closureFailure ?? publicFailure;
        if (cause && cause.code !== 'REVIEW_TURN_CLOSED') {
          turn.closedBy ??= {
            code: cause.code,
            stage: cause.stage,
            attemptId: cause.attemptId ?? attemptId,
            ...(flags.toolAttempted && flags.attemptedTools.length ? { attemptedTools: [...flags.attemptedTools] } : {}),
          };
        }
        if (!countedToolAttempt && flags.toolAttempted && scope && usedToolRecoveries >= REVIEW_LIMITS.maxToolAttemptRecoveries) {
          countedToolAttempt = true;
          log.warn('Reviewer turn closed after reaching tool-attempt recovery limit', {
            attemptId, turnId: scope.id, code: 'REVIEW_TOOL_ATTEMPTED',
            attemptedTools: [...flags.attemptedTools],
            toolAttemptRecoveries: usedToolRecoveries,
            maxToolAttemptRecoveries: REVIEW_LIMITS.maxToolAttemptRecoveries,
          });
        }
      }
    };
    const current = (): boolean => !closed && !turn?.closed && !options.source?.turn?.signal.aborted
      && Date.now() < deadlineAt;
    let timer: ReturnType<typeof setTimeout> | undefined;
    const operation = (async (): Promise<ReviewResult> => {
      try {
        client ??= await stage('client_create', () => this.makeClient(options.model));
        if (turn) turn.client = client;
        if (!current()) return result('check_unknown', 'deadline', 'Review ended before startup.');
        const activeClient = client;
        if (!reused) await stage('runtime_start', () => activeClient.start());
        if (!current()) return result('check_unknown', 'deadline', 'Review ended during startup.');
        const identity = await stage('identity_check', () => this.assertSameIdentity(activeClient, options.source));
        const selection = await stage('model_available', async () => {
          const selected: CreateSessionOptions = { model: options.model };
          return { config: selected, listed: await this.assertModelAvailable(activeClient, options.model) };
        });
        const sessionModel = selection.config.model ?? options.model;
        const reportedModels = new Set([sessionModel, selection.config.inference?.models?.[0]?.wireModel ?? sessionModel]);
        if (!current()) return result('check_unknown', 'deadline', 'Review ended before session creation.');
        const source = options.source;
        if (!source?.config) throw new ReviewFault('REVIEW_SOURCE_CONFIG_UNAVAILABLE');
        const systemMessage = source.systemMessage?.bind(source);
        if (!systemMessage) throw new ReviewFault('REVIEW_SOURCE_PREFIX_UNAVAILABLE');
        const prefix = await stage('source_prefix', () => systemMessage(options.legacySession === true));
        const config = reviewSessionConfig(source.config, options.model, recordToolAttempt,
          prefix, options.legacySession === true, options.independentModel === true, selection.listed);
        const fingerprint = createHash('sha256').update(JSON.stringify(config)).digest('hex');
        if (!current()) return result('check_unknown', 'deadline', 'Review ended while reading the source prefix.');
        if (reused && turn && (turn.prefix !== fingerprint || turn.identity !== identity
          || turn.model !== options.model || turn.sourceSessionId !== options.businessSessionId
          || turn.legacySession !== (options.legacySession === true))) {
          throw new ReviewFault('REVIEW_TURN_CONTEXT_CHANGED');
        }
        if (!reused) acquisition = stage('fork_resume', () => activeClient.forkSession(options.businessSessionId, config,
          { ...source, fork: () => stage('source_fork', () => source.fork(current)) }));
        const fork = session ?? (acquisition ? await acquisition : undefined);
        if (!fork?.sessionId || fork.sessionId === options.businessSessionId) throw new ReviewFault('REVIEW_FORK_NOT_ISOLATED');
        session = fork;
        if (turn && !reused) Object.assign(turn, { session, prefix: fingerprint, identity,
          model: options.model, sourceSessionId: options.businessSessionId, legacySession: options.legacySession === true,
          independentModel: options.independentModel === true });
        const observedTypes = new Set([
          'pending_messages.modified', 'assistant.turn_start', 'assistant.message', 'assistant.usage',
          'session.idle', 'session.error', 'session.mcp_server_status_changed', 'session.mcp_server_tools_loaded',
          'session.compaction_start', 'session.compaction_complete',
        ]);
        if (!reused) unsubscribe = session.on(event => {
          if (event.agentId || !observedTypes.has(event.type)) return;
          const count = (observedEvents.get(event.type) ?? 0) + 1;
          observedEvents.set(event.type, count);
          if (count === 1) log.info('review event observed', { attemptId, eventType: event.type,
            elapsedMs: Date.now() - startedAt });
        });
        if (!current()) {
          // Do not reuse a cleanup result that settled before this resource was acquired.
          await teardownSession();
          return result('check_unknown', 'deadline', 'Review deadline expired before submission.');
        }
        const sourceSessionId = session.sessionId;
        // SDK on() observes live events, not getMessages()/fork history. Attach before send.
        const unsubscribeEvents = unsubscribe;
        if (!reused) {
          const unsubscribeUsage = session.on(event => {
            if (event.type === 'tool.execution_start') {
              const data = event.data as { toolName?: unknown; mcpServerName?: unknown; mcpToolName?: unknown };
              const server = safeToolName(data.mcpServerName);
              const mcpTool = safeToolName(data.mcpToolName);
              const toolName = server && mcpTool ? `${server}/${mcpTool}` : safeToolName(data.toolName);
              recordToolAttempt({ source: 'tool_execution_start', toolName });
            }
            if (event.type !== 'assistant.usage' || event.agentId) return;
            if (event.data.accounting?.sourceSessionId && event.data.accounting.sourceSessionId !== sourceSessionId) return;
            if (event.data.model && !reportedModels.has(event.data.model)
              && event.data.interactionType !== 'conversation-compaction') flags.modelChanged = true;
            if (options.independentModel) log.info('review usage model observed', { attemptId, sessionId: sourceSessionId,
              requestedModel: options.model, reportedModel: event.data.model ?? null });
            credits.observe(event, sourceSessionId);
            const data = event.data;
            const id = data.accounting?.usageId ?? data.apiCallId ?? event.id;
            const measured = 'cacheDetailsReported' in data && data.cacheDetailsReported === true
              && typeof data.inputTokens === 'number' && Number.isSafeInteger(data.inputTokens) && data.inputTokens >= 0
              && typeof data.cacheReadTokens === 'number' && Number.isSafeInteger(data.cacheReadTokens)
              && data.cacheReadTokens >= 0 && data.cacheReadTokens <= data.inputTokens
              ? { inputTokens: data.inputTokens, cacheReadTokens: data.cacheReadTokens } : undefined;
            cacheCalls.set(id, measured ?? cacheCalls.get(id));
            try { options.onCredits?.(credits.snapshot()); }
            catch { log.warn('review credit metadata write failed', { attemptId }); }
          });
          unsubscribe = () => { unsubscribeUsage(); unsubscribeEvents?.(); };
        }
        const reviewContextTier = config.inference?.contextTier === 'long_context' ? 'long_context' : 'default';
        await this.assertIsolation(session, sessionModel, stage, options.independentModel === true && !reused, reviewContextTier);
        if (!current()) return result('check_unknown', 'deadline', 'Review ended during isolation checks.');
        if (flags.toolAttempted || flags.modelChanged) throw new ReviewFault('REVIEW_TURN_CONTEXT_CHANGED');
        const reviewSession = session;
        const businessContext = (source.turn?.drainContext?.() ?? []).map(event => {
          if (event.type !== 'assistant.message') return event;
          const data = { ...event.data };
          // Native SDK state is not business evidence or model-facing JSON text.
          for (const field of ['encryptedContent', 'reasoningOpaque', 'reasoningBlocks']) {
            Reflect.deleteProperty(data, field);
          }
          return { ...event, data };
        });
        const getPeerReceipts = source.peerReceipts?.bind(source);
        const peerReceipts = options.legacySession === true || !getPeerReceipts ? []
          : await stage('peer_receipts', getPeerReceipts);
        if (!current()) return result('check_unknown', 'deadline', 'Review ended while reading Peer receipts.');
        const prompt = JSON.stringify({
          direction: candidate.direction, text: candidate.text, context: candidate.context,
          ...(businessContext.length ? { businessContext } : {}),
          ...(peerReceipts.length ? { peerReplyReceipts: peerReceipts } : {}),
          ...(options.legacySession === true ? {} :
            { operation: AUTHORIZATION_REVIEW_OPERATION, authorizationRecords: candidate.authorizationRecords }),
        });
        log.info('review context prepared', { attemptId, sessionId: reviewSession.sessionId,
          sourceSessionId: options.businessSessionId, eventCount: businessContext.length,
          contextBytes: Buffer.byteLength(JSON.stringify(businessContext)), promptBytes: Buffer.byteLength(prompt) });
        enteredModelResponse = true;
        const response = await stage('model_response', async () => {
          const remaining = deadlineAt - Date.now();
          if (remaining <= 0 || !current()) throw new ReviewFault('REVIEW_DEADLINE');
          try {
            return await reviewSession.sendAndWait({ prompt }, remaining);
          } catch (error) {
            const budget = error instanceof Error && 'code' in error && error.code === -32603
              ? error.message.match(/Request exceeds the model's prompt budget after reserving output \((\d+) tokens; limit (\d+)\)/)
              : null;
            const inputTokens = Number(budget?.[1]), tokenLimit = Number(budget?.[2]);
            if (!budget || !Number.isSafeInteger(inputTokens) || !Number.isSafeInteger(tokenLimit)
              || tokenLimit <= 0 || inputTokens <= tokenLimit) throw error;
            if (!current()) throw new ReviewFault('REVIEW_DEADLINE');
            log.warn('review prompt budget exceeded', { attemptId, sessionId: reviewSession.sessionId,
              inputTokens, tokenLimit, promptBytes: Buffer.byteLength(prompt) });
            await stage('context_compaction', async () => {
              const compacted = await reviewSession.rpc.history.compact();
              log.info('review context compaction completed', { attemptId, sessionId: reviewSession.sessionId,
                success: compacted.success, tokensRemoved: compacted.tokensRemoved, messagesRemoved: compacted.messagesRemoved });
              if (compacted.success !== true || !Number.isSafeInteger(compacted.tokensRemoved)
                || compacted.tokensRemoved <= 0) throw new ReviewFault('REVIEW_COMPACTION_FAILED');
            });
            if (!current()) throw new ReviewFault('REVIEW_DEADLINE');
            if (flags.toolAttempted || flags.modelChanged) throw new ReviewFault('REVIEW_TURN_CONTEXT_CHANGED');
            await this.assertIsolation(reviewSession, sessionModel, stage);
            const retryRemaining = deadlineAt - Date.now();
            if (retryRemaining <= 0 || !current()) throw new ReviewFault('REVIEW_DEADLINE');
            return reviewSession.sendAndWait({ prompt }, retryRemaining);
          }
        });
        if (!current()) {
          if (flags.toolAttempted && !flags.modelChanged && enteredModelResponse) {
            toolAttemptRecoverable = true;
            closureFailure = reviewPublicFailure(new ReviewFault('REVIEW_TOOL_ATTEMPTED'),
              { ...publicContext, stage: 'model_response' });
            publicFailure = closureFailure;
            return result('check_unknown', 'provider_error', reviewFailureReason(
              new ReviewFault('REVIEW_TOOL_ATTEMPTED', { cause: toolAttemptCause() }),
              { stage: 'model_response', model: options.model, businessModel: options.businessModel, attemptId }));
          }
          recoverable = Date.now() >= deadlineAt;
          return result('check_unknown', 'deadline', 'Review ended before the result could be used.');
        }
        if (flags.modelChanged || (response?.data.model && !reportedModels.has(response.data.model))) {
          throw new ReviewFault('REVIEW_MODEL_SELECTION_CHANGED');
        }
        if (flags.toolAttempted) throw new ReviewFault('REVIEW_TOOL_ATTEMPTED', { cause: toolAttemptCause() });
        if (await session.rpc.mode.get() !== 'interactive') throw new ReviewFault('REVIEW_MODE_CHANGED');
        const latestPrefix = await stage('source_prefix_verify', () => systemMessage(options.legacySession === true));
        const latestConfig = reviewSessionConfig(source.config, options.model, () => {},
          latestPrefix, options.legacySession === true, options.independentModel === true, selection.listed);
        if (createHash('sha256').update(JSON.stringify(latestConfig)).digest('hex') !== fingerprint)
          throw new ReviewFault('REVIEW_TURN_CONTEXT_CHANGED');
        if (!current()) return result('check_unknown', 'deadline', 'Review ended before the result could be used.');
        const parsed = ReviewVerdict.safeParse(response ? this.parseJson(response.data.content) : undefined);
        if (!parsed.success) {
          recoverable = true;
          publicFailure = reviewPublicFailure(new ReviewFault('REVIEW_INVALID_RESULT'),
            { ...publicContext, stage: 'model_response_validation' });
          log.warn('review returned invalid structured output', { attemptId, direction: candidate.direction });
          return result('check_unknown', 'invalid_result', reviewFailureReason(new Error('REVIEW_INVALID_RESULT', {
            cause: new Error(`The Reviewer response did not match the verdict/reason schema: ${parsed.error.issues.map(issue => issue.code).join(', ')}.`),
          }), { stage: 'model_response_validation', model: options.model,
            businessModel: options.businessModel, attemptId }));
        }
        if (parsed.data.verdict !== 'pass') {
          log.info('review returned a non-pass verdict', {
            attemptId, verdict: parsed.data.verdict, reason: parsed.data.reason, closed,
          });
        }
        reusable = true;
        return result(parsed.data.verdict, 'completed', parsed.data.reason, parsed.data.publicReasonCode);
      } catch (error) {
        const sourceFilesLocked = failedStage === 'source_fork' && error instanceof Error
          && 'code' in error && error.code === -32603
          && /^Request sessions\.fork failed with message: Failed to copy fork file: [^\r\n]+ \(os error 32\)$/.test(error.message);
        const rawGuard = error instanceof ReviewFault || (error instanceof Error && /^REVIEW_[A-Z_]+$/.test(error.message));
        const inModelResponse = enteredModelResponse && (!failedStage || failedStage === 'model_response');
        const failure = sourceFilesLocked ? new ReviewFault('REVIEW_SOURCE_FILES_LOCKED', { cause: error })
          : !rawGuard && flags.modelChanged ? new ReviewFault('REVIEW_MODEL_SELECTION_CHANGED', { cause: error })
          : !rawGuard && flags.toolAttempted && failedStage === 'context_compaction'
            ? new ReviewFault('REVIEW_TURN_CONTEXT_CHANGED', { cause: toolAttemptCause(error) })
          : !rawGuard && flags.toolAttempted && inModelResponse
            ? new ReviewFault('REVIEW_TOOL_ATTEMPTED', { cause: toolAttemptCause(error) })
          : error;
        const failureStage = failedStage ?? (failure instanceof ReviewFault && failure.code === 'REVIEW_TOOL_ATTEMPTED'
          && inModelResponse ? 'model_response' : 'review_validation');
        recoverable = failure instanceof ReviewFault
          ? failure.code === 'REVIEW_COMPACTION_FAILED' || failure.code === 'REVIEW_DEADLINE'
            || failure.code === 'REVIEW_SOURCE_FILES_LOCKED'
            || failedStage === 'source_prefix' && !reused && !session && failure.code === 'REVIEW_SOURCE_PREFIX_UNAVAILABLE'
          : !(failure instanceof Error && /^REVIEW_[A-Z_]+$/.test(failure.message));
        toolAttemptRecoverable = failure instanceof ReviewFault && failure.code === 'REVIEW_TOOL_ATTEMPTED'
          && inModelResponse && !flags.modelChanged;
        closureFailure = reviewPublicFailure(failure, { ...publicContext, stage: failureStage });
        if (Date.now() >= deadlineAt && !(failure instanceof ReviewFault && failure.code === 'REVIEW_TOOL_ATTEMPTED')) {
          publicFailure = reviewPublicFailure(new ReviewFault('REVIEW_DEADLINE'),
            { ...publicContext, stage: failureStage });
          log.warn('review deadline exhausted before result', diagnostic());
          return result('check_unknown', 'deadline', 'The review deadline expired before a result could be used.');
        }
        publicFailure = closureFailure;
        log.error('independent review failed', { ...diagnostic(),
          ...(flags.toolAttempted && flags.attemptedTools.length ? { attemptedTools: [...flags.attemptedTools] } : {}),
          error: error instanceof Error ? error.stack : String(error),
          code: failure instanceof Error && failure.message.startsWith('REVIEW_') ? failure.message : 'provider_error' });
        return result('check_unknown', 'provider_error', reviewFailureReason(failure, {
          stage: failureStage, model: options.model,
          businessModel: options.businessModel, attemptId,
          privateValues: [candidate.text, candidate.context, ...candidate.authorizationRecords?.map(row => row.quote) ?? []],
        }));
      } finally {
        if (!turn || !reusable || !current()) retire(recoverable, toolAttemptRecoverable);
      }
    })();
    const deadline = new Promise<ReviewResult>(resolve => {
      timer = setTimeout(() => {
        closed = true;
        const expiredStage = [...pendingStages.keys()].join(', ') || 'review_validation';
        if (flags.toolAttempted && !flags.modelChanged && enteredModelResponse && !pendingStages.has('context_compaction')) {
          toolAttemptRecoverable = true;
          closureFailure = reviewPublicFailure(new ReviewFault('REVIEW_TOOL_ATTEMPTED'),
            { ...publicContext, stage: expiredStage });
          publicFailure = closureFailure;
          log.warn('independent review timed out after blocked tool attempt', { ...diagnostic(), direction: candidate.direction,
            attemptedTools: [...flags.attemptedTools],
            usage: credits.snapshot().status, requests: cacheCalls.size });
          retire(false, true);
          resolve(result('check_unknown', 'provider_error', reviewFailureReason(new ReviewFault('REVIEW_TOOL_ATTEMPTED', {
            cause: toolAttemptCause(new Error(`The review deadline expired after ${timeoutMs} ms following a blocked tool attempt.`)),
          }), {
            stage: expiredStage,
            model: options.model, businessModel: options.businessModel, attemptId,
          })));
          return;
        }
        publicFailure = reviewPublicFailure(new ReviewFault('REVIEW_DEADLINE'),
          { ...publicContext, stage: expiredStage });
        log.warn('independent review deadline expired', { ...diagnostic(), direction: candidate.direction,
          usage: credits.snapshot().status, requests: cacheCalls.size });
        retire(true, false);
        resolve(result('check_unknown', 'deadline', reviewFailureReason(new Error('REVIEW_DEADLINE', {
          cause: new Error(`The review deadline expired after ${timeoutMs} ms. No late result can approve or deliver the draft.`),
        }), {
          stage: expiredStage,
          model: options.model, businessModel: options.businessModel, attemptId,
        })));
      }, Math.max(0, deadlineAt - Date.now()));
    });
    let cancel: (() => void) | undefined;
    const canceled = new Promise<ReviewResult>(resolve => {
      cancel = () => {
        closed = true;
        retire(false, false);
        resolve(result('check_unknown', 'deadline', 'The business review turn ended.'));
      };
      options.source?.turn?.signal.addEventListener('abort', cancel, { once: true });
    });
    this.pendingReviews.add(operation);
    void operation.then(
      () => { this.pendingReviews.delete(operation); },
      error => {
        this.pendingReviews.delete(operation);
        log.error('review operation finalization failed', { attemptId, error: String(error) });
      },
    );
    const pending = Promise.race([operation, deadline, canceled]);
    try {
      const settled = await pending;
      const technicalFailure = settled.code !== 'completed'
        && settled.code !== 'invalid_candidate' && recoverable && !this.closing
        && !options.source?.turn?.signal.aborted && !flags.toolAttempted && !flags.modelChanged;
      const outcome = { ...settled, ...(technicalFailure ? { technicalFailure: true } : {}) };
      return turn?.billingAttemptId && turn.billingAttemptId !== attemptId
        ? outcome : { ...outcome, credits: credits.snapshot(), cache: cache() };
    }
    finally {
      if (timer) clearTimeout(timer);
      if (cancel) options.source?.turn?.signal.removeEventListener('abort', cancel);
    }
  }

  private parseJson(text: string): unknown {
    try { return JSON.parse(text); }
    catch { return undefined; }
  }

  private async teardownSession(client: ReviewClient, session: ReviewSession, attemptId: string): Promise<boolean> {
    let confirmed = true;
    const deadline = Date.now() + this.cleanupMs;
    for (const [step, action] of [
      ['abort', () => session.abort()],
      ['disconnect', () => session.disconnect()],
      ['delete', () => client.deleteSession(session.sessionId)],
    ] as const) {
      const started = Date.now();
      log.info('review teardown step started', { attemptId, step, sessionId: session.sessionId });
      try {
        await bounded(action(), Math.max(1, deadline - Date.now()));
        log.info('review teardown step completed', { attemptId, step, sessionId: session.sessionId,
          durationMs: Date.now() - started });
      } catch (error) {
        confirmed = false;
        log.warn('review fork teardown not confirmed', {
          attemptId, step, sessionId: session.sessionId,
          error: error instanceof Error ? error.message : String(error),
        });
      }
    }
    return confirmed;
  }

  private async cleanup(client: ReviewClient | undefined, releaseResources: () => Promise<boolean>, attemptId: string): Promise<boolean> {
    if (!client) return true;
    let forceStopped = false;
    try {
      const confirmed = await bounded((async () => {
        const released = await releaseResources();
        if (forceStopped) return false;
        const errors = await client.stop();
        return released && errors.length === 0;
      })(), this.cleanupMs);
      if (confirmed) return true;
    } catch {
      log.warn('review graceful cleanup deadline or failure', { attemptId });
    }
    forceStopped = true;
    // The owned adapter closes its CLI and retries deletion of its known stores.
    if (!client.forceStop) {
      log.error('review forced cleanup unavailable', { attemptId });
      return false;
    }
    try {
      await bounded(client.forceStop(), this.cleanupMs);
      return true;
    } catch (error) {
      log.error('review forced cleanup not confirmed', { attemptId, error: String(error) });
      return false;
    }
  }
}
