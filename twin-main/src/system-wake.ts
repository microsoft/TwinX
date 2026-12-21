// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Lightweight sleep / hibernation wake detector based on wall-clock and
// monotonic timer drift. Pure Node stdlib, unref'd interval so it never
// blocks process exit, and exposes `checkNow()` so callers like the schedule
// scanner can force a check before acting if their timer fires first on wake.

import { performance } from 'node:perf_hooks';
import { getLogger, type Logger } from './log.js';

export const DEFAULT_WAKE_CHECK_INTERVAL_MS = 10_000;
export const DEFAULT_WAKE_JUMP_THRESHOLD_MS = 60_000;

export interface SystemWakeEvent {
  at: number;
  wallElapsedMs: number;
  monotonicElapsedMs: number;
  jumpMs: number;
}

export interface SystemWakeDetectorOptions {
  checkIntervalMs?: number;
  jumpThresholdMs?: number;
  now?: () => number;
  monotonicNow?: () => number;
  onWake?: (event: SystemWakeEvent) => void;
}

export class SystemWakeDetector {
  private readonly checkIntervalMs: number;
  private readonly jumpThresholdMs: number;
  private readonly now: () => number;
  private readonly monotonicNow: () => number;
  private readonly listeners = new Set<(event: SystemWakeEvent) => void>();
  private readonly log: Logger;
  private timer: NodeJS.Timeout | null = null;
  private running = false;
  private lastWallAt = 0;
  private lastMonotonicAt = 0;

  constructor(opts: SystemWakeDetectorOptions = {}) {
    this.checkIntervalMs = Math.max(1_000, opts.checkIntervalMs ?? DEFAULT_WAKE_CHECK_INTERVAL_MS);
    this.jumpThresholdMs = Math.max(this.checkIntervalMs * 2, opts.jumpThresholdMs ?? DEFAULT_WAKE_JUMP_THRESHOLD_MS);
    this.now = opts.now ?? Date.now;
    this.monotonicNow = opts.monotonicNow ?? (() => performance.now());
    this.log = getLogger('wake', { pid: process.pid });
    if (opts.onWake) this.listeners.add(opts.onWake);
  }

  subscribe(listener: (event: SystemWakeEvent) => void): () => void {
    this.listeners.add(listener);
    return () => { this.listeners.delete(listener); };
  }

  start(): void {
    if (this.running) return;
    this.running = true;
    this.lastWallAt = this.now();
    this.lastMonotonicAt = this.monotonicNow();
    this.timer = setInterval(() => { this.checkNow(); }, this.checkIntervalMs);
    this.timer.unref();
  }

  stop(): void {
    this.running = false;
    if (this.timer) clearInterval(this.timer);
    this.timer = null;
  }

  /**
   * Check for a sleep/hibernation timer jump right now. Safe to call from
   * another timer (such as `ScheduleScanner.tick`) to prevent timer-ordering
   * races right after OS resume.
   */
  checkNow(): SystemWakeEvent | null {
    if (!this.running) return null;
    const at = this.now();
    const monotonicAt = this.monotonicNow();
    const wallElapsedMs = at - this.lastWallAt;
    const monotonicElapsedMs = monotonicAt - this.lastMonotonicAt;
    this.lastWallAt = at;
    this.lastMonotonicAt = monotonicAt;

    const jumpMs = Math.max(wallElapsedMs, monotonicElapsedMs);
    if (!Number.isFinite(jumpMs) || jumpMs < this.jumpThresholdMs) return null;

    const event: SystemWakeEvent = {
      at,
      wallElapsedMs,
      monotonicElapsedMs,
      jumpMs,
    };
    this.log.warn('system wake/clock jump detected', {
      wallElapsedMs: Math.round(wallElapsedMs),
      monotonicElapsedMs: Math.round(monotonicElapsedMs),
      jumpMs: Math.round(jumpMs),
      thresholdMs: this.jumpThresholdMs,
    });
    for (const listener of [...this.listeners]) {
      try {
        listener(event);
      } catch (err) {
        this.log.warn('wake listener threw', {
          err: err instanceof Error ? err.message : String(err),
        });
      }
    }
    return event;
  }
}
