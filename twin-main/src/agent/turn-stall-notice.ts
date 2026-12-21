// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { SessionEvent } from '@microsoft/copilot-sdk';
import type { TurnMeta } from './worker.js';

/** Noise-avoidance delay before surfacing a chat notice for turn-blocking compaction. */
export const TURN_BLOCKING_COMPACTION_NOTICE_DELAY_MS = 30_000;

/** Consecutive main-loop model failures required before surfacing a retry stall notice. */
export const MODEL_RETRY_STALL_NOTICE_THRESHOLD = 2;

const NON_MAIN_FAILURE_INTERACTIONS = new Set([
  'conversation-subagent',
  'conversation-compaction',
  'conversation-background',
  'conversation-sampling',
]);

const TURN_BLOCKING_COMPACTION_TRIGGERS = new Set([
  'context_limit_retry',
  'memory_pressure',
]);

export interface TurnStallNoticeEvent {
  conversationId: string;
  reason: 'compaction' | 'model_retry';
  text: string;
  meta?: TurnMeta;
  trigger?: string;
  attempt?: number;
  statusCode?: number;
}

export interface TurnStallNoticeTrackerDeps {
  onNotice: (notice: TurnStallNoticeEvent) => void | Promise<void>;
  compactionDelayMs?: number;
  retryThreshold?: number;
}

interface ActiveTurnStallState {
  token: number;
  meta?: TurnMeta;
  noticeSent: boolean;
  compacting: boolean;
  compactionTimer?: NodeJS.Timeout;
  consecutiveFailures: number;
}

export function parseSafeHttpStatusCode(value: unknown): number | undefined {
  return typeof value === 'number' && Number.isInteger(value) && value >= 100 && value <= 599
    ? value
    : undefined;
}

export function parseNonNegativeRetryAttempt(value: unknown): number | undefined {
  return typeof value === 'number' && Number.isInteger(value) && value >= 0
    ? value
    : undefined;
}

function hasParentToolCallId(event: SessionEvent): boolean {
  return !!event.data && typeof event.data === 'object'
    && 'parentToolCallId' in event.data
    && typeof (event.data as { parentToolCallId?: unknown }).parentToolCallId === 'string'
    && !!(event.data as { parentToolCallId?: string }).parentToolCallId;
}

/**
 * True when a `model.call_failure` event belongs to the main conversation loop
 * rather than a sub-agent, MCP sampling, or background compaction call.
 */
export function isMainModelFailureEvent(event: SessionEvent): boolean {
  if (event.type !== 'model.call_failure') return false;
  if (event.agentId || hasParentToolCallId(event)) return false;
  const data = event.data as {
    source?: unknown;
    interactionType?: unknown;
    initiator?: unknown;
  } | undefined;
  if (data?.source === 'subagent' || data?.source === 'mcp_sampling') return false;
  if (typeof data?.interactionType === 'string' && NON_MAIN_FAILURE_INTERACTIONS.has(data.interactionType)) {
    return false;
  }
  if (data?.initiator === 'sub-agent' || data?.initiator === 'mcp-sampling') return false;
  return true;
}

/**
 * True when a root `session.compaction_start` event blocks the active turn
 * (explicit `execution: "turn_blocking"` or a blocking trigger such as
 * `context_limit_retry` / `memory_pressure`).
 */
export function isTurnBlockingCompactionEvent(event: SessionEvent): boolean {
  if (event.type !== 'session.compaction_start') return false;
  if (event.agentId || hasParentToolCallId(event)) return false;
  const data = event.data as { trigger?: unknown; execution?: unknown } | undefined;
  if (data?.execution === 'turn_blocking') return true;
  return typeof data?.trigger === 'string' && TURN_BLOCKING_COMPACTION_TRIGGERS.has(data.trigger);
}

/** Safe bounded progress-card status for `session.compaction_start`. */
export function formatCompactionPhaseStatus(data?: { trigger?: unknown }): string {
  return data?.trigger === 'context_limit_retry'
    ? 'Compacting conversation context (context limit retry)…'
    : 'Compacting conversation context…';
}

/** Safe bounded progress-card status for main-loop `model.call_failure` retries. */
export function formatModelRetryPhaseStatus(attempt: number, statusCode?: number): string {
  const safeAttempt = Number.isInteger(attempt) && attempt >= 1 ? attempt : 1;
  const safeStatus = parseSafeHttpStatusCode(statusCode);
  return safeStatus !== undefined
    ? `Retrying model call (attempt ${safeAttempt} · HTTP ${safeStatus})…`
    : `Retrying model call (attempt ${safeAttempt})…`;
}

/** Safe user-visible stall notice (contains only bounded operational state, never raw errors). */
export function formatTurnStallNotice(input: {
  reason: 'compaction' | 'model_retry';
  attempt?: number;
  statusCode?: number;
}): string {
  if (input.reason === 'compaction') {
    return '⏳ Still working — Copilot is compacting conversation context before continuing this turn. If it stays stuck, send `/stop` to cancel this turn or `/restart` to reload the session from disk.';
  }
  const safeAttempt = typeof input.attempt === 'number' && Number.isInteger(input.attempt) && input.attempt >= 1
    ? input.attempt
    : undefined;
  const safeStatus = parseSafeHttpStatusCode(input.statusCode);
  const details = [
    safeAttempt !== undefined ? `attempt ${safeAttempt}` : undefined,
    safeStatus !== undefined ? `HTTP ${safeStatus}` : undefined,
  ].filter(Boolean).join(' · ');
  const suffix = details ? ` (${details})` : '';
  return `⏳ Still working — Copilot is retrying the model call${suffix}. If it stays stuck, send \`/stop\` to cancel this turn or \`/restart\` to reload the session from disk.`;
}

function isMainRecoveryProgressEvent(event: SessionEvent): boolean {
  if (event.agentId || hasParentToolCallId(event)) return false;
  if (event.type === 'assistant.message'
    || event.type === 'assistant.message_delta'
    || event.type === 'assistant.reasoning'
    || event.type === 'assistant.reasoning_delta') {
    return true;
  }
  if (event.type === 'tool.execution_start') {
    const toolName = (event.data as { toolName?: unknown } | undefined)?.toolName;
    return toolName !== 'record_authorization' && toolName !== 'task_complete';
  }
  if (event.type === 'assistant.usage') {
    const data = event.data as { interactionType?: unknown; finishReason?: unknown } | undefined;
    if (typeof data?.interactionType === 'string' && NON_MAIN_FAILURE_INTERACTIONS.has(data.interactionType)) {
      return false;
    }
    return data?.finishReason !== 'error';
  }
  return false;
}

/**
 * Tracks active turn stalls per conversation and emits at most ONE coalesced
 * user-visible notice per turn when turn-blocking compaction persists or
 * main-loop model calls fail repeatedly.
 */
export class TurnStallNoticeTracker {
  private readonly turns = new Map<string, ActiveTurnStallState>();
  private readonly compactionDelayMs: number;
  private readonly retryThreshold: number;
  private nextToken = 1;
  private disposed = false;

  constructor(private readonly deps: TurnStallNoticeTrackerDeps) {
    this.compactionDelayMs = Math.max(0, deps.compactionDelayMs ?? TURN_BLOCKING_COMPACTION_NOTICE_DELAY_MS);
    this.retryThreshold = Math.max(2, deps.retryThreshold ?? MODEL_RETRY_STALL_NOTICE_THRESHOLD);
  }

  startTurn(conversationId: string, meta?: TurnMeta): void {
    if (this.disposed) return;
    this.endTurn(conversationId);
    this.turns.set(conversationId, {
      token: this.nextToken++,
      meta,
      noticeSent: false,
      compacting: false,
      consecutiveFailures: 0,
    });
  }

  onEvent(conversationId: string, event: SessionEvent): void {
    if (this.disposed) return;
    const state = this.turns.get(conversationId);
    if (!state) return;
    if (event.agentId || hasParentToolCallId(event) || event.type.startsWith('subagent.')) return;

    if (event.type === 'session.error' || event.type === 'session.shutdown') {
      this.endTurn(conversationId);
      return;
    }

    if (event.type === 'session.compaction_start') {
      state.compacting = true;
      if (!state.noticeSent && !state.compactionTimer && isTurnBlockingCompactionEvent(event)) {
        const trigger = typeof (event.data as { trigger?: unknown } | undefined)?.trigger === 'string'
          ? (event.data as { trigger?: string }).trigger
          : undefined;
        const token = state.token;
        const timer = setTimeout(() => {
          const current = this.turns.get(conversationId);
          if (this.disposed || !current || current.token !== token) return;
          current.compactionTimer = undefined;
          if (!current.compacting || current.noticeSent) return;
          current.noticeSent = true;
          this.emitNotice({
            conversationId,
            reason: 'compaction',
            text: formatTurnStallNotice({ reason: 'compaction' }),
            meta: current.meta,
            trigger,
          });
        }, this.compactionDelayMs);
        timer.unref?.();
        state.compactionTimer = timer;
      }
      return;
    }

    if (event.type === 'session.compaction_complete') {
      state.compacting = false;
      if (state.compactionTimer) {
        clearTimeout(state.compactionTimer);
        state.compactionTimer = undefined;
      }
      return;
    }

    if (event.type === 'model.call_failure') {
      if (!isMainModelFailureEvent(event)) return;
      state.consecutiveFailures += 1;
      const data = event.data as { retryAttempt?: unknown; statusCode?: unknown } | undefined;
      const retryAttempt = parseNonNegativeRetryAttempt(data?.retryAttempt);
      const statusCode = parseSafeHttpStatusCode(data?.statusCode);
      const attempt = retryAttempt !== undefined
        ? Math.max(state.consecutiveFailures, retryAttempt + 1)
        : state.consecutiveFailures;
      const persistentRetry = state.consecutiveFailures >= this.retryThreshold
        || (retryAttempt !== undefined && retryAttempt >= this.retryThreshold - 1);
      if (!state.noticeSent && persistentRetry) {
        state.noticeSent = true;
        if (state.compactionTimer) {
          clearTimeout(state.compactionTimer);
          state.compactionTimer = undefined;
        }
        this.emitNotice({
          conversationId,
          reason: 'model_retry',
          text: formatTurnStallNotice({ reason: 'model_retry', attempt, statusCode }),
          meta: state.meta,
          attempt,
          statusCode,
        });
      }
      return;
    }

    if (!state.compacting && isMainRecoveryProgressEvent(event)) {
      state.consecutiveFailures = 0;
    }
  }

  endTurn(conversationId: string): void {
    const state = this.turns.get(conversationId);
    if (!state) return;
    if (state.compactionTimer) clearTimeout(state.compactionTimer);
    this.turns.delete(conversationId);
  }

  stopConversation(conversationId: string): void {
    this.endTurn(conversationId);
  }

  dispose(): void {
    this.disposed = true;
    for (const state of this.turns.values()) {
      if (state.compactionTimer) clearTimeout(state.compactionTimer);
    }
    this.turns.clear();
  }

  private emitNotice(notice: TurnStallNoticeEvent): void {
    try {
      const pending = this.deps.onNotice(notice);
      if (pending && typeof (pending as Promise<unknown>).catch === 'function') {
        void (pending as Promise<unknown>).catch(() => {});
      }
    } catch { /* notice delivery errors must never crash SDK event handling */ }
  }
}
