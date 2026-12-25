// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { Message } from '@a2a-js/sdk';
import { errorMessage } from './errors.js';
import { errorFields, peerLog } from './log.js';
import type {
  DurableMessage,
  PeerStore,
  RelayDeliveryClient,
  WorkerHealth,
} from './types.js';

export interface RetryWorkerOptions {
  maxAttempts: number;
  baseRetryMs: number;
  maxRetryMs: number;
  batchSize: number;
  leaseMs: number;
  intervalMs: number;
  startupGraceMs?: number;
  stallThresholdMs?: number;
  now?: () => number;
}

const DEFAULT_STARTUP_GRACE_MS = 60_000;
const DEFAULT_STALL_THRESHOLD_MS = 120_000;

export class RetryWorker {
  private readonly now: () => number;
  private readonly startupGraceMs: number;
  private readonly stallThresholdMs: number;
  private timer?: NodeJS.Timeout;
  private running = false;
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
    private readonly options: RetryWorkerOptions,
  ) {
    this.now = options.now ?? Date.now;
    this.startupGraceMs = options.startupGraceMs ?? DEFAULT_STARTUP_GRACE_MS;
    this.stallThresholdMs = options.stallThresholdMs ?? DEFAULT_STALL_THRESHOLD_MS;
  }

  start(): void {
    if (this.timer) return;
    this.generation += 1;
    this.firstTick = true;
    this.firstTickCompleted = false;
    this.lastProgressAtMs = undefined;
    this.startedAtMs = this.now();
    this.timer = setInterval(() => void this.runTick(), this.options.intervalMs);
    this.timer.unref();
    peerLog.info('peer-retry', 'worker.started', {
      intervalMs: this.options.intervalMs,
      batchSize: this.options.batchSize,
    });
    void this.runTick();
  }

  stop(): void {
    if (this.timer) clearInterval(this.timer);
    this.timer = undefined;
    this.generation += 1;
    this.startedAtMs = undefined;
    this.lastProgressAtMs = undefined;
    this.firstTickCompleted = false;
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

  async tick(): Promise<void> {
    if (this.running) return;
    this.running = true;
    const generation = this.generation;
    const firstTick = this.firstTick;
    this.firstTick = false;
    const startedAtMs = this.now();
    this.currentOperation = 'list-due';
    if (firstTick) {
      peerLog.info('peer-retry', 'worker.first-tick.started', {});
    }
    const slowTimer = setTimeout(() => {
      peerLog.warn('peer-retry', 'worker.tick.slow', {
        latencyMs: this.now() - startedAtMs,
        operation: this.currentOperation ?? 'unknown',
      });
    }, Math.max(this.options.intervalMs * 10, 10_000));
    slowTimer.unref();
    try {
      const candidates = await this.store.listDueMessages(
        this.now(),
        this.options.batchSize,
      );
      if (this.generation === generation && this.startedAtMs !== undefined) {
        this.lastProgressAtMs = this.now();
        this.firstTickCompleted = true;
      }
      if (firstTick) {
        peerLog.info('peer-retry', 'worker.first-tick.completed', {
          latencyMs: this.now() - startedAtMs,
          candidateCount: candidates.length,
        });
      }
      for (const candidate of candidates) {
        this.currentOperation = 'process-message';
        await this.process(candidate);
        if (this.generation === generation && this.startedAtMs !== undefined) {
          this.lastProgressAtMs = this.now();
        }
      }
    } finally {
      clearTimeout(slowTimer);
      this.currentOperation = undefined;
      this.running = false;
      for (const resolve of this.idleWaiters) resolve();
      this.idleWaiters.clear();
    }
  }

  private async process(candidate: DurableMessage): Promise<void> {
    let nowMs = this.now();
    const context = {
      messageId: candidate.messageId,
      requestId: candidate.requestId ?? candidate.messageId,
      correlationId: candidate.contextId,
      senderBotId: candidate.senderBotId,
      targetBotId: candidate.targetBotId,
      scopeId: candidate.scopeId,
    };
    if (candidate.expiresAtMs <= nowMs) {
      await this.store.expireMessage(candidate.key, nowMs);
      peerLog.warn('peer-retry', 'delivery.expired', {
        ...context,
        attemptNumber: candidate.attemptCount,
        deliveryState: 'expired',
      });
      return;
    }
    if (candidate.attemptCount >= this.options.maxAttempts) {
      await this.store.finishAttempt(candidate.key, candidate.attemptCount, {
        status: 'failed',
        completedAtMs: nowMs,
        nextAttemptAtMs: nowMs,
        error: candidate.lastError ?? 'maximum delivery attempts reached',
      });
      peerLog.warn('peer-retry', 'delivery.max-attempts', {
        ...context,
        attemptNumber: candidate.attemptCount,
        deliveryState: 'failed',
      });
      return;
    }
    const claimed = await this.store.beginAttempt(
      candidate,
      nowMs,
      nowMs + this.options.leaseMs,
    );
    if (!claimed) return;
    const attemptStartedAtMs = this.now();
    peerLog.info('peer-retry', 'delivery.claimed', {
      ...context,
      attemptNumber: claimed.attemptCount,
      deliveryState: 'delivering',
    });
    if (claimed.expiresAtMs <= this.now()) {
      await this.store.finishAttempt(claimed.key, claimed.attemptCount, {
        status: 'expired',
        completedAtMs: this.now(),
        nextAttemptAtMs: this.now(),
        error: 'message expired before delivery',
      });
      peerLog.warn('peer-retry', 'delivery.expired-after-claim', {
        ...context,
        attemptNumber: claimed.attemptCount,
        deliveryState: 'expired',
      });
      return;
    }
    if (!claimed.payloadJson) {
      await this.store.finishAttempt(claimed.key, claimed.attemptCount, {
        status: 'failed', completedAtMs: this.now(), nextAttemptAtMs: this.now(),
        error: 'CONTENT_UNAVAILABLE',
      });
      peerLog.warn('peer-retry', 'delivery.content-unavailable', { ...context, deliveryState: 'failed' });
      return;
    }

    try {
      const target = await this.store.getBot(claimed.targetBotId);
      if (!target) throw new Error('target bot is no longer registered');
      const sender = await this.store.getBot(claimed.senderBotId);
      await this.delivery.send(
        target.homeRelayUrl,
        Message.fromJSON(JSON.parse(claimed.payloadJson)),
        {
          senderBotId: claimed.senderBotId,
          ...(sender?.ownerOid ? { senderOwnerOid: sender.ownerOid } : {}),
          targetBotId: claimed.targetBotId,
          scopeId: claimed.scopeId,
          requestId: claimed.requestId ?? claimed.messageId,
          attemptNumber: claimed.attemptCount,
        },
      );
      nowMs = this.now();
      await this.store.finishAttempt(claimed.key, claimed.attemptCount, {
        status: 'delivered',
        completedAtMs: nowMs,
        nextAttemptAtMs: nowMs,
        deliveredAtMs: nowMs,
      });
      peerLog.info('peer-retry', 'delivery.transitioned', {
        ...context,
        attemptNumber: claimed.attemptCount,
        deliveryState: 'delivered',
        latencyMs: this.now() - attemptStartedAtMs,
      });
    } catch (error) {
      nowMs = this.now();
      const finalAttempt = claimed.attemptCount >= this.options.maxAttempts;
      const expired = nowMs >= claimed.expiresAtMs;
      const delay = this.backoff(claimed.attemptCount);
      const nextAttemptAtMs = Math.min(nowMs + delay, claimed.expiresAtMs);
      const deliveryState = expired ? 'expired' : finalAttempt ? 'failed' : 'pending';
      await this.store.finishAttempt(claimed.key, claimed.attemptCount, {
        status: deliveryState,
        completedAtMs: nowMs,
        nextAttemptAtMs,
        error: errorMessage(error).slice(0, 2_048),
      });
      peerLog.error('peer-retry', 'delivery.transitioned', {
        ...context,
        attemptNumber: claimed.attemptCount,
        deliveryState,
        nextAttemptAtMs,
        latencyMs: this.now() - attemptStartedAtMs,
        ...errorFields(error),
      });
    }
  }

  private backoff(attemptNumber: number): number {
    const exponent = Math.min(Math.max(attemptNumber - 1, 0), 30);
    return Math.min(
      this.options.baseRetryMs * 2 ** exponent,
      this.options.maxRetryMs,
    );
  }

  private async runTick(): Promise<void> {
    try {
      await this.tick();
    } catch (error) {
      peerLog.error('peer-retry', 'tick.failed', errorFields(error));
    }
  }
}
