// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { Message } from '@a2a-js/sdk';
import { errorMessage } from './errors.js';
import { errorFields, peerLog } from './log.js';
import type {
  DurableMessage,
  PeerStore,
  RelayDeliveryClient,
} from './types.js';

export interface RetryWorkerOptions {
  maxAttempts: number;
  baseRetryMs: number;
  maxRetryMs: number;
  batchSize: number;
  leaseMs: number;
  intervalMs: number;
  now?: () => number;
}

export class RetryWorker {
  private readonly now: () => number;
  private timer?: NodeJS.Timeout;
  private running = false;
  private readonly idleWaiters = new Set<() => void>();

  constructor(
    private readonly store: PeerStore,
    private readonly delivery: RelayDeliveryClient,
    private readonly options: RetryWorkerOptions,
  ) {
    this.now = options.now ?? Date.now;
  }

  start(): void {
    if (this.timer) return;
    this.timer = setInterval(() => void this.runTick(), this.options.intervalMs);
    this.timer.unref();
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
    try {
      const candidates = await this.store.listDueMessages(
        this.now(),
        this.options.batchSize,
      );
      for (const candidate of candidates) {
        await this.process(candidate);
      }
    } finally {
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
