// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { getLogger, type Logger } from './log.js';
import { isWithinWorkingHours, type ResolvedWorkingHoursConfig } from './working-hours.js';
import type { ClaimedWorkingHoursBatch, WorkingHoursQueueRepo } from './repo/working-hours-queue.js';

const SCAN_INTERVAL_MS = 30_000;
const DEFAULT_CONCURRENCY = 2;

export interface WorkingHoursScannerOptions {
  queue: WorkingHoursQueueRepo;
  getConfig: () => ResolvedWorkingHoursConfig;
  isRelayConnected: () => boolean;
  processBatch: (batch: ClaimedWorkingHoursBatch) => Promise<'done' | 'requeued' | void>;
  now?: () => number;
  intervalMs?: number;
  concurrency?: number;
}

/** Single non-reentrant lightweight scanner for working-hours held work,
 *  modeled on ScheduleScanner without going through fireSchedule(). Re-scans
 *  on startup, reconnect, and configuration change; DB is the sole source of
 *  truth for pending items. */
export class WorkingHoursScanner {
  lastUpdateActivityAt = Date.now();
  private timer: NodeJS.Timeout | null = null;
  private scanning = false;
  private rescanRequested = false;
  private readonly activeConversations = new Set<string>();
  private readonly inflight = new Set<Promise<void>>();
  private readonly flog: Logger;
  private readonly now: () => number;
  private readonly intervalMs: number;
  private readonly concurrency: number;

  constructor(private readonly opts: WorkingHoursScannerOptions) {
    this.flog = getLogger('working-hours-scanner', { pid: process.pid });
    this.now = opts.now ?? (() => Date.now());
    this.intervalMs = opts.intervalMs ?? SCAN_INTERVAL_MS;
    this.concurrency = Math.max(1, Math.min(opts.concurrency ?? DEFAULT_CONCURRENCY, 3));
  }

  start(): void {
    if (this.timer) return;
    this.timer = setInterval(() => {
      void this.scan('interval');
    }, this.intervalMs);
    this.timer.unref();
    this.flog.info('scanner started', { intervalMs: this.intervalMs, concurrency: this.concurrency });
    void this.scan('startup');
  }

  stop(): void {
    if (this.timer) clearInterval(this.timer);
    this.timer = null;
  }

  isBusy(): boolean {
    return this.scanning || this.inflight.size > 0;
  }

  triggerScan(reason: 'startup' | 'reconnect' | 'config-change' | 'manual'): Promise<void> {
    return this.scan(reason);
  }

  async scan(reason: string): Promise<void> {
    if (this.scanning) {
      this.rescanRequested = true;
      return;
    }
    this.scanning = true;
    try {
      do {
        this.rescanRequested = false;
        await this.drainOnce(reason);
      } while (this.rescanRequested);
    } finally {
      this.scanning = false;
    }
  }

  private async drainOnce(reason: string): Promise<void> {
    const now = this.now();
    const expired = this.opts.queue.expireStale(now);
    if (expired > 0) {
      this.flog.info('expired stale queued items', { expired, reason });
    }
    const resolved = this.opts.getConfig();
    if (!isWithinWorkingHours(resolved, now)) return;

    const launchNext = (): boolean => {
      if (this.inflight.size >= this.concurrency) return false;
      const checkNow = this.now();
      if (!isWithinWorkingHours(this.opts.getConfig(), checkNow)) return false;
      const batch = this.opts.queue.claimNextWorkUnit({
        nowMs: checkNow,
        excludeConversations: this.activeConversations,
        includeOutbound: this.opts.isRelayConnected(),
      });
      if (!batch) return false;

      this.lastUpdateActivityAt = checkNow;
      this.activeConversations.add(batch.conversationId);
      const ids = batch.rows.map(r => r.id);
      const task = (async () => {
        try {
          const outcome = await this.opts.processBatch(batch);
          if (outcome === 'requeued') {
            this.opts.queue.requeueBeforeAttempt(ids);
          } else {
            this.opts.queue.markDone(ids, this.now());
          }
        } catch (err) {
          const message = err instanceof Error ? err.message : String(err);
          this.opts.queue.markNeedsOwner(ids, message, this.now());
          this.flog.error('claimed working-hours batch failed; flagged for owner', {
            conversationId: batch.conversationId,
            direction: batch.direction,
            count: ids.length,
            err: err instanceof Error ? err.stack : message,
          });
        } finally {
          this.activeConversations.delete(batch.conversationId);
          this.lastUpdateActivityAt = this.now();
        }
      })();
      this.inflight.add(task);
      void task.finally(() => { this.inflight.delete(task); });
      return true;
    };

    while (launchNext()) { /* fill up to concurrency */ }
    while (this.inflight.size > 0) {
      await Promise.race(this.inflight);
      while (launchNext()) { /* refill freed slots */ }
    }
  }
}
