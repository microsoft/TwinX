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
import type { DurableTask, PeerStore, RelayDeliveryClient } from './types.js';

export interface TaskWorkerOptions {
  maxAttempts: number;
  baseRetryMs: number;
  maxRetryMs: number;
  pollMs: number;
  batchSize: number;
  leaseMs: number;
  intervalMs: number;
  now?: () => number;
}

const TERMINAL = new Set([
  TaskState.TASK_STATE_COMPLETED,
  TaskState.TASK_STATE_FAILED,
  TaskState.TASK_STATE_CANCELED,
  TaskState.TASK_STATE_REJECTED,
]);

export class TaskWorker {
  private readonly now: () => number;
  private timer?: NodeJS.Timeout;
  private running = false;
  private readonly idleWaiters = new Set<() => void>();
  private firstTick = true;

  constructor(
    private readonly store: PeerStore,
    private readonly delivery: RelayDeliveryClient,
    private readonly options: TaskWorkerOptions,
  ) {
    this.now = options.now ?? Date.now;
  }

  start(): void {
    if (this.timer) return;
    this.timer = setInterval(() => void this.runTick(), this.options.intervalMs);
    this.timer.unref();
    peerLog.info('peer-task-worker', 'worker.started', {
      intervalMs: this.options.intervalMs,
      batchSize: this.options.batchSize,
    });
    void this.runTick();
  }

  stop(): void {
    if (this.timer) clearInterval(this.timer);
    this.timer = undefined;
  }

  async drain(): Promise<void> {
    if (this.running) await new Promise<void>(resolve => this.idleWaiters.add(resolve));
  }

  async tick(): Promise<void> {
    if (this.running) return;
    this.running = true;
    const firstTick = this.firstTick;
    this.firstTick = false;
    const startedAtMs = this.now();
    if (firstTick) {
      peerLog.info('peer-task-worker', 'worker.first-tick.started', {});
    }
    const slowTimer = setTimeout(() => {
      peerLog.warn('peer-task-worker', 'worker.tick.slow', {
        latencyMs: this.now() - startedAtMs,
      });
    }, Math.max(this.options.intervalMs * 10, 10_000));
    slowTimer.unref();
    try {
      const candidates = await this.store.listDueTasks(this.now(), this.options.batchSize);
      if (firstTick) {
        peerLog.info('peer-task-worker', 'worker.first-tick.completed', {
          latencyMs: this.now() - startedAtMs,
          candidateCount: candidates.length,
        });
      }
      for (const candidate of candidates) await this.process(candidate);
    } finally {
      clearTimeout(slowTimer);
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

  private async runTick(): Promise<void> {
    try {
      await this.tick();
    } catch (error) {
      peerLog.error('peer-task-worker', 'tick.failed', errorFields(error));
    }
  }
}
