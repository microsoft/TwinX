// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import {
  Message,
  Role,
  Task as TaskCodec,
  TaskState,
  type Task,
} from '@a2a-js/sdk';
import { errorMessage } from './errors.js';
import { errorFields, peerLog } from './log.js';
import type { DurableTask, PeerStore, RelayDeliveryClient, WorkerHealth } from './types.js';

export interface TaskWorkerOptions {
  maxAttempts: number;
  baseRetryMs: number;
  maxRetryMs: number;
  pollMs: number;
  batchSize: number;
  leaseMs: number;
  intervalMs: number;
  idleIntervalMs?: number;
  startupGraceMs?: number;
  stallThresholdMs?: number;
  now?: () => number;
}

const DEFAULT_IDLE_INTERVAL_MS = 10_000;
const DEFAULT_STARTUP_GRACE_MS = 60_000;
const DEFAULT_STALL_THRESHOLD_MS = 120_000;

const TERMINAL = new Set([
  TaskState.TASK_STATE_COMPLETED,
  TaskState.TASK_STATE_FAILED,
  TaskState.TASK_STATE_CANCELED,
  TaskState.TASK_STATE_REJECTED,
]);

export class TaskWorker {
  private readonly now: () => number;
  private readonly idleIntervalMs: number;
  private readonly startupGraceMs: number;
  private readonly stallThresholdMs: number;
  private timer?: NodeJS.Timeout;
  private active = false;
  private running = false;
  private nudged = false;
  private currentDelayMs: number;
  private readonly idleWaiters = new Set<() => void>();
  private firstTick = true;
  private firstTickCompleted = false;
  private generation = 0;
  private startedAtMs?: number;
  private lastProgressAtMs?: number;
  private currentOperation?: string;

  constructor(
    private readonly store: PeerStore,
    private readonly delivery: RelayDeliveryClient,
    private readonly options: TaskWorkerOptions,
  ) {
    this.now = options.now ?? Date.now;
    this.idleIntervalMs = Math.max(options.intervalMs, options.idleIntervalMs ?? DEFAULT_IDLE_INTERVAL_MS);
    this.currentDelayMs = options.intervalMs;
    this.startupGraceMs = options.startupGraceMs ?? DEFAULT_STARTUP_GRACE_MS;
    this.stallThresholdMs = options.stallThresholdMs ?? DEFAULT_STALL_THRESHOLD_MS;
  }

  start(): void {
    if (this.active) return;
    this.active = true;
    this.nudged = false;
    this.currentDelayMs = this.options.intervalMs;
    this.generation += 1;
    this.firstTick = true;
    this.firstTickCompleted = false;
    this.lastProgressAtMs = undefined;
    this.startedAtMs = this.now();
    peerLog.info('peer-task-worker', 'worker.started', {
      intervalMs: this.options.intervalMs,
      idleIntervalMs: this.idleIntervalMs,
      batchSize: this.options.batchSize,
    });
    void this.runTick(this.generation);
  }

  nudge(): void {
    if (!this.active) return;
    this.currentDelayMs = this.options.intervalMs;
    if (this.running) {
      this.nudged = true;
      return;
    }
    if (this.timer) {
      clearTimeout(this.timer);
      this.timer = undefined;
    }
    void this.runTick(this.generation);
  }

  stop(): void {
    this.active = false;
    this.nudged = false;
    if (this.timer) clearTimeout(this.timer);
    this.timer = undefined;
    this.generation += 1;
    this.startedAtMs = undefined;
    this.lastProgressAtMs = undefined;
    this.firstTickCompleted = false;
  }

  private scheduleNext(generation: number, delayMs: number): void {
    if (!this.active || this.generation !== generation) return;
    if (this.timer) clearTimeout(this.timer);
    this.timer = setTimeout(() => {
      this.timer = undefined;
      void this.runTick(generation);
    }, delayMs);
    this.timer.unref();
  }

  getHealth(): WorkerHealth {
    if (this.startedAtMs === undefined) {
      return {
        started: false,
        ready: false,
        running: this.running,
        healthy: true,
        stalled: false,
      };
    }
    const nowMs = this.now();
    const referenceMs = this.lastProgressAtMs ?? this.startedAtMs;
    const thresholdMs = this.lastProgressAtMs !== undefined
      ? this.stallThresholdMs
      : this.startupGraceMs;
    const idleMs = Math.max(0, nowMs - referenceMs);
    const stalled = idleMs > thresholdMs;
    const healthy = !stalled;
    return {
      started: true,
      ready: this.firstTickCompleted && healthy,
      running: this.running,
      healthy,
      stalled,
      startedAtMs: this.startedAtMs,
      ...(this.lastProgressAtMs !== undefined ? { lastProgressAtMs: this.lastProgressAtMs } : {}),
      ...(stalled ? { stalledMs: idleMs } : {}),
    };
  }

  async drain(): Promise<void> {
    if (this.running) await new Promise<void>(resolve => this.idleWaiters.add(resolve));
  }

  async tick(): Promise<number> {
    if (this.running) return 0;
    this.running = true;
    const generation = this.generation;
    const firstTick = this.firstTick;
    this.firstTick = false;
    const startedAtMs = this.now();
    this.currentOperation = 'list-due';
    if (firstTick) {
      peerLog.info('peer-task-worker', 'worker.first-tick.started', {});
    }
    const slowTimer = setTimeout(() => {
      peerLog.warn('peer-task-worker', 'worker.tick.slow', {
        latencyMs: this.now() - startedAtMs,
        operation: this.currentOperation ?? 'unknown',
      });
    }, Math.max(this.options.intervalMs * 10, 10_000));
    slowTimer.unref();
    try {
      const candidates = await this.store.listDueTasks(this.now(), this.options.batchSize);
      if (this.generation === generation && this.startedAtMs !== undefined) {
        this.lastProgressAtMs = this.now();
        this.firstTickCompleted = true;
      }
      if (firstTick) {
        peerLog.info('peer-task-worker', 'worker.first-tick.completed', {
          latencyMs: this.now() - startedAtMs,
          candidateCount: candidates.length,
        });
      }
      for (const candidate of candidates) {
        this.currentOperation = 'process-task';
        await this.process(candidate);
        if (this.generation === generation && this.startedAtMs !== undefined) {
          this.lastProgressAtMs = this.now();
        }
      }
      return candidates.length;
    } finally {
      clearTimeout(slowTimer);
      this.currentOperation = undefined;
      this.running = false;
      for (const resolve of this.idleWaiters) resolve();
      this.idleWaiters.clear();
    }
  }

  private async process(candidate: DurableTask): Promise<void> {
    const nowMs = this.now();
    const claimed = await this.store.claimTask(
      candidate,
      nowMs,
      nowMs + this.options.leaseMs,
    );
    if (!claimed) return;
    const context = {
      taskId: claimed.taskId,
      executionTaskId: claimed.executionTaskId,
      messageId: claimed.submissionMessageId,
      requestId: claimed.requestId,
      correlationId: claimed.contextId,
      senderBotId: claimed.senderBotId,
      targetBotId: claimed.targetBotId,
      scopeId: claimed.scopeId,
      attemptNumber: claimed.attemptCount,
    };
    peerLog.info('peer-task-worker', 'task.action.started', context);
    try {
      if (nowMs >= claimed.expiresAtMs) {
        await this.finishAsFailed(claimed, 'task delivery expired');
        return;
      }
      const target = await this.store.getBot(claimed.targetBotId);
      if (!target) throw new Error('target bot is no longer registered');
      const sender = claimed.executionTaskId ? undefined : await this.store.getBot(claimed.senderBotId);
      if (!claimed.executionTaskId && !claimed.payloadJson) {
        await this.finishAsFailed(claimed, 'CONTENT_UNAVAILABLE');
        peerLog.warn('peer-task-worker', 'task.content-unavailable', { ...context, decision: 'do-not-reexecute' });
        return;
      }
      const destination = claimed.executionTaskId
        ? await this.delivery.getTask(target.homeRelayUrl, claimed.executionTaskId)
        : await this.delivery.startTask(
            target.homeRelayUrl,
            Message.fromJSON(JSON.parse(claimed.payloadJson)),
            {
              senderBotId: claimed.senderBotId,
              ...(sender?.ownerOid ? { senderOwnerOid: sender.ownerOid } : {}),
              targetBotId: claimed.targetBotId,
              scopeId: claimed.scopeId,
              requestId: claimed.requestId,
              centralTaskId: claimed.taskId,
              attemptNumber: claimed.attemptCount,
            },
          );
      const mapped = this.mapDestinationTask(claimed, destination);
      const terminal = TERMINAL.has(mapped.status?.state ?? TaskState.TASK_STATE_UNSPECIFIED);
      await this.store.updateTask(claimed.key, claimed.revision, {
        taskJson: JSON.stringify(TaskCodec.toJSON(mapped)),
        executionTaskId: destination.id,
        deliveryStatus: terminal ? 'terminal' : 'tracking',
        updatedAtMs: this.now(),
        nextActionAtMs: terminal ? claimed.expiresAtMs : this.now() + this.options.pollMs,
        leaseUntilMs: 0,
        lastError: undefined,
        attemptCount: 0,
      });
      peerLog.info('peer-task-worker', 'task.state.observed', {
        ...context,
        executionTaskId: destination.id,
        taskState: TaskState[mapped.status?.state ?? TaskState.TASK_STATE_UNSPECIFIED],
        terminal,
      });
    } catch (error) {
      const finalAttempt = claimed.attemptCount >= this.options.maxAttempts;
      if (finalAttempt || this.now() >= claimed.expiresAtMs) {
        await this.finishAsFailed(claimed, errorMessage(error));
      } else {
        const delay = Math.min(
          this.options.baseRetryMs * 2 ** Math.min(claimed.attemptCount - 1, 10),
          this.options.maxRetryMs,
        );
        await this.store.updateTask(claimed.key, claimed.revision, {
          deliveryStatus: claimed.executionTaskId ? 'tracking' : 'pending',
          updatedAtMs: this.now(),
          nextActionAtMs: this.now() + delay,
          leaseUntilMs: 0,
          lastError: errorMessage(error).slice(0, 2_048),
        });
      }
      peerLog.error('peer-task-worker', 'task.action.failed', {
        ...context,
        finalAttempt,
        ...errorFields(error),
      });
    }
  }

  private mapDestinationTask(record: DurableTask, destination: Task): Task {
    const rewrite = (message: Message | undefined): Message | undefined =>
      message
        ? {
            ...message,
            taskId: record.taskId,
            contextId: record.contextId,
          }
        : undefined;
    return {
      ...destination,
      id: record.taskId,
      contextId: record.contextId,
      status: destination.status
        ? { ...destination.status, message: rewrite(destination.status.message) }
        : undefined,
      history: destination.history.map((message) => rewrite(message)!),
      metadata: {
        ...(destination.metadata ?? {}),
        'twin.peer.executionTaskId': destination.id,
      },
    };
  }

  private async finishAsFailed(record: DurableTask, reason: string): Promise<void> {
    const task = TaskCodec.fromJSON(JSON.parse(record.taskJson));
    task.status = {
      state: TaskState.TASK_STATE_FAILED,
      timestamp: new Date(this.now()).toISOString(),
      message: {
        messageId: `${record.taskId}-failed`,
        contextId: record.contextId,
        taskId: record.taskId,
        role: Role.ROLE_AGENT,
        parts: [{
          content: { $case: 'text', value: `Task failed: ${reason.slice(0, 500)}` },
          metadata: undefined,
          filename: '',
          mediaType: 'text/plain',
        }],
        metadata: undefined,
        extensions: [],
        referenceTaskIds: [],
      },
    };
    await this.store.updateTask(record.key, record.revision, {
      taskJson: JSON.stringify(TaskCodec.toJSON(task)),
      deliveryStatus: 'failed',
      updatedAtMs: this.now(),
      nextActionAtMs: record.expiresAtMs + 1,
      leaseUntilMs: 0,
      lastError: reason.slice(0, 2_048),
    });
  }

  private async runTick(generation: number): Promise<void> {
    let nextDelayMs = this.options.intervalMs;
    try {
      const processed = await this.tick();
      if (this.generation !== generation) return;
      if (this.nudged) {
        this.nudged = false;
        this.currentDelayMs = this.options.intervalMs;
        nextDelayMs = 0;
      } else if (processed > 0) {
        this.currentDelayMs = this.options.intervalMs;
        nextDelayMs = this.currentDelayMs;
      } else {
        nextDelayMs = this.currentDelayMs;
        this.currentDelayMs = Math.min(this.idleIntervalMs, this.currentDelayMs * 2);
      }
    } catch (error) {
      if (this.generation !== generation) return;
      this.nudged = false;
      this.currentDelayMs = this.options.intervalMs;
      nextDelayMs = this.options.intervalMs;
      peerLog.error('peer-task-worker', 'tick.failed', errorFields(error));
    }
    this.scheduleNext(generation, nextDelayMs);
  }
}
