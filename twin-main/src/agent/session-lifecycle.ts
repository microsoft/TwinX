// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { getLogger } from '../log.js';

const log = getLogger('session-lifecycle');
const RESTORE_WAIT_MS = 20_000;

export interface SessionLifecycleStatus {
  hasSession: boolean;
  hasWorker: boolean;
  idle: boolean;
}

export class SessionLifecycleError<Code extends string = string> extends Error {
  constructor(
    readonly code: Code,
    message: string,
  ) {
    super(message);
    this.name = 'SessionLifecycleError';
  }
}

export type ConversationLifecycleErrorCode =
  | 'CONVERSATION_BUSY'
  | 'NO_CONVERSATION_SESSION';

export class ConversationLifecycleError extends SessionLifecycleError<ConversationLifecycleErrorCode> {
  constructor(code: ConversationLifecycleErrorCode, message: string) {
    super(code, message);
    this.name = 'ConversationLifecycleError';
  }
}

interface KeyState {
  generation: number;
  operation: Promise<unknown> | null;
}

export async function settleLifecycleOperations(operations: Promise<unknown>[]): Promise<void> {
  const outcomes = await Promise.allSettled(operations);
  const errors = outcomes.flatMap(outcome => outcome.status === 'rejected' ? [outcome.reason] : []);
  if (errors.length) {
    const details = errors.map(error => error instanceof Error ? error.message : String(error)).join('; ');
    throw new AggregateError(errors, `Worker lifecycle operation failed; some workers may already be stopped: ${details}`);
  }
}

export interface SuspendedWorkers {
  stopped: number;
  resume: () => Promise<number>;
}

export interface RuntimeRestartLockOptions {
  /** Allow shared CLI runtime restart (which is about to force-stop the CLI)
   *  to preempt per-key restoration fences that already exceeded RESTORE_WAIT_MS.
   *  Active non-restoration maintenance and non-timed-out restorations are never
   *  preempted. */
  preemptTimedOutRestorations?: boolean;
}

/** Per-key maintenance lock plus stale-worker generation guard. */
export class SessionLifecycleCoordinator {
  private readonly states = new Map<string, KeyState>();
  private globalOperation: Promise<unknown> | null = null;
  private readonly restorations = new Map<string, { sessionId?: string; startedAt: number; timedOut: boolean }>();
  constructor(private readonly onSettled?: (succeeded: boolean) => void) {}

  maintenanceSnapshot() {
    return {
      global: this.globalOperation !== null,
      restoring: [...this.restorations].map(([key, state]) => ({ key, ...state })),
    };
  }

  hasMaintenance(): boolean {
    return this.globalOperation !== null || [...this.states.values()].some(state => state.operation !== null);
  }

  /** The per-key fence owns actual initialization/cleanup, not its admission deadline. */
  restore(key: string, sessionId: string | undefined, action: () => Promise<void>): Promise<void> {
    this.assertAllLocked();
    const state = this.state(key);
    if (state.operation) throw new Error('Session restoration is already in progress.');
    const diagnostic = { sessionId, startedAt: Date.now(), timedOut: false };
    this.restorations.set(key, diagnostic);
    log.info('restoration started', { key, ...diagnostic });
    let succeeded = false;
    const operation = Promise.resolve().then(action).then(
      () => {
        succeeded = true;
        log.info('restoration completed', { key, ...diagnostic, elapsedMs: Date.now() - diagnostic.startedAt });
      },
      error => {
        log.error('restoration failed', { key, ...diagnostic, error: error instanceof Error ? error.stack : String(error) });
        throw error;
      },
    ).finally(() => {
      if (state.operation === operation) state.operation = null;
      if (this.restorations.get(key) === diagnostic) this.restorations.delete(key);
      this.onSettled?.(succeeded);
    });
    state.operation = operation;
    return operation;
  }

  /** Release global admission on timeout without releasing unsettled session ownership. */
  waitForRestorations(operations: Promise<unknown>[]): Promise<void> {
    this.assertAllLocked();
    let timer: ReturnType<typeof setTimeout>;
    const deadline = new Promise<never>((_, reject) => {
      timer = setTimeout(() => {
        for (const [key, diagnostic] of this.restorations) {
          diagnostic.timedOut = true;
          log.error('restoration timed out; session remains fenced until completion', { key, ...diagnostic, timeoutMs: RESTORE_WAIT_MS });
        }
        reject(new Error(`Session restoration timed out after ${RESTORE_WAIT_MS}ms (${[...this.restorations.keys()].join(', ')}). These sessions remain in maintenance until restoration settles; unrelated conversations may continue.`));
      }, RESTORE_WAIT_MS);
    });
    return Promise.race([settleLifecycleOperations(operations), deadline]).finally(() => clearTimeout(timer));
  }

  nextGeneration(key: string): number {
    const state = this.state(key);
    state.generation += 1;
    return state.generation;
  }

  invalidate(key: string): void {
    this.state(key).generation += 1;
  }

  invalidateAll(): void {
    for (const state of this.states.values()) state.generation += 1;
  }

  isCurrent(key: string, generation: number): boolean {
    return this.state(key).generation === generation;
  }

  isLocked(key: string): boolean {
    return this.globalOperation !== null || this.state(key).operation !== null;
  }

  assertUnlocked(key: string, error: () => Error): void {
    if (this.isLocked(key)) throw error();
  }

  async wait(key: string): Promise<void> {
    while (true) {
      const operation = this.globalOperation ?? this.state(key).operation;
      if (!operation) return;
      await operation.catch(() => undefined);
    }
  }

  async runExclusive<T>(
    key: string,
    error: () => Error,
    action: () => T | Promise<T>,
  ): Promise<T> {
    const state = this.state(key);
    if (this.globalOperation || state.operation) throw error();
    const operation = Promise.resolve().then(action);
    state.operation = operation;
    let succeeded = false;
    try {
      const result = await operation;
      succeeded = true;
      return result;
    } finally {
      if (state.operation === operation) state.operation = null;
      this.onSettled?.(succeeded);
    }
  }

  /** Clear timed-out restoration fences once all runtime-restart admission
   *  barriers are held and teardown is about to proceed. */
  preemptTimedOutRestorations(): void {
    this.assertAllLocked();
    for (const [key, diagnostic] of [...this.restorations.entries()]) {
      if (!diagnostic.timedOut) continue;
      const state = this.states.get(key);
      log.warn('preempting timed-out restoration fence for shared runtime restart', {
        key,
        ...diagnostic,
      });
      if (state) {
        state.generation += 1;
        state.operation = null;
      }
      this.restorations.delete(key);
    }
  }

  async runAllExclusive<T>(
    error: () => Error,
    action: () => Promise<T>,
    options?: RuntimeRestartLockOptions,
  ): Promise<T> {
    if (this.globalOperation) throw error();
    for (const [key, state] of this.states.entries()) {
      if (!state.operation) continue;
      const diagnostic = this.restorations.get(key);
      if (!(options?.preemptTimedOutRestorations && diagnostic?.timedOut)) {
        throw error();
      }
    }
    const operation = Promise.resolve().then(action);
    this.globalOperation = operation;
    let succeeded = false;
    try {
      const result = await operation;
      succeeded = true;
      return result;
    } finally {
      if (this.globalOperation === operation) this.globalOperation = null;
      this.onSettled?.(succeeded);
    }
  }

  assertAllLocked(): void {
    if (!this.globalOperation) throw new Error('Runtime restart requires the global admission barrier.');
  }

  private state(key: string): KeyState {
    let state = this.states.get(key);
    if (!state) {
      state = { generation: 0, operation: null };
      this.states.set(key, state);
    }
    return state;
  }
}
