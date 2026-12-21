// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { PresenceStateRow } from '../registry/backend.js';
import type { PresenceEvent } from '../registry/presence-history.js';
import { randomUUID } from 'node:crypto';
import { log } from '../shared/log.js';

export const PRESENCE_STARTUP_GRACE_MS = 300_000;
export const PRESENCE_ONLINE_MS = 10_000;
export const PRESENCE_OFFLINE_MS = 60_000;
const MAX_SEND_ATTEMPTS = 3;
const DELIVERY_TTL_MS = 600_000;

export type PresenceSendResult =
  | { kind: 'sent'; messageId: string }
  | { kind: 'skipped'; reason: string }
  | { kind: 'failed'; code: string; retryAfterMs?: number };

interface Delivery {
  state: PresenceStateRow;
  generation: number;
  attempts: number;
  nextAt: number;
  suppressionReason?: string;
}

interface Observation {
  confirmed?: PresenceStateRow;
  connectionId?: string;
  registered: boolean;
  retryAt?: number;
  connectedSince: number | null;
  disconnectedSince: number | null;
  generation: number;
  mutedThrough: number;
  delivery?: Delivery;
  busy: boolean;
  pending?: { event: PresenceEvent; observedAt: number; generation: number };
}

interface PresenceOptions {
  startedAt: number;
  initial: PresenceStateRow[];
  save: (row: PresenceEvent) => Promise<void | boolean>;
  /** Evaluate target and gates even when delivery is suppressed; only this callback may send. */
  send: (row: PresenceStateRow, isCurrent: () => boolean, suppressionReason?: string) => Promise<PresenceSendResult>;
  now?: () => number;
}

/** One latest baseline per bot; transport observations and delivery attempts stay in memory. */
export class PresenceNotifications {
  private readonly observations = new Map<string, Observation>();
  private readonly now: () => number;
  private readonly graceUntil: number;
  private mutedThrough = -Infinity;
  private stopped = false;
  private graceEnded = false;
  private timer?: NodeJS.Timeout;

  constructor(private readonly options: PresenceOptions) {
    this.now = options.now ?? Date.now;
    this.graceUntil = options.startedAt + PRESENCE_STARTUP_GRACE_MS;
    log.info('[presence] startup protection', {
      phase: 'active', reason: 'startup_grace', startedAt: options.startedAt,
      graceUntil: this.graceUntil, startupGraceMs: PRESENCE_STARTUP_GRACE_MS,
    });
    this.restoreBaseline(options.initial);
  }

  /** Load durable state without replacing transport timing captured during async initialization. */
  restoreBaseline(rows: PresenceStateRow[]): void {
    if (this.stopped) return;
    if (this.timer) throw new Error('Presence baseline must be loaded before evaluation starts');
    for (const row of rows) {
      const observed = this.observations.get(row.botAppId);
      if (observed) {
        if (!observed.confirmed || row.confirmedAt > observed.confirmed.confirmedAt) observed.confirmed = row;
        continue;
      }
      this.observations.set(row.botAppId, {
        confirmed: row, registered: false, connectedSince: null, disconnectedSince: null,
        generation: 0, mutedThrough: -Infinity, busy: false,
      });
    }
  }

  start(): void {
    if (this.timer || this.stopped) return;
    this.timer = setInterval(() => { void this.tick(); }, 1_000);
    this.timer.unref();
  }

  stop(): void {
    if (this.stopped) return;
    this.stopped = true;
    log.info('[presence] evaluation stopped', { reason: 'relay_shutdown', stoppedAt: this.now() });
    if (this.timer) clearInterval(this.timer);
    for (const [botAppId, observation] of this.observations) {
      observation.generation++;
      if (observation.delivery) {
        log.info('[presence] delivery cancelled', { botAppId, reason: 'relay_shutdown' });
      }
      observation.delivery = undefined;
    }
  }

  observe(botAppId: string, connected: boolean, connectionId?: string, baseline?: PresenceStateRow): void {
    if (this.stopped) return;
    const now = this.now();
    let observation = this.observations.get(botAppId);
    if (!observation) {
      observation = {
        registered: false, connectedSince: null, disconnectedSince: null, generation: 0,
        mutedThrough: -Infinity, busy: false,
      };
      this.observations.set(botAppId, observation);
    }
    if (connected) {
      if (observation.connectedSince === null || observation.connectionId !== connectionId) {
        observation.registered = connectionId === undefined;
      }
      if (baseline && baseline.connectionId === connectionId) {
        observation.registered = true;
        if (baseline.confirmedAt > 0) observation.confirmed = baseline;
      }
    } else if (connectionId !== undefined && observation.connectionId !== connectionId) return;
    if ((observation.connectedSince !== null) === connected && observation.connectionId === connectionId) return;
    if (observation.connectionId !== connectionId) observation.pending = undefined;
    observation.connectionId = connectionId;
    observation.retryAt = undefined;
    observation.generation++;
    if (observation.delivery) {
      log.info('[presence] delivery cancelled', { botAppId, reason: 'state_changed' });
    }
    observation.delivery = undefined;
    if (connected) {
      observation.connectedSince = now;
    } else {
      // A reconnect shorter than ten seconds does not erase the failure window.
      if (observation.connectedSince !== null && now - observation.connectedSince >= PRESENCE_ONLINE_MS) {
        observation.disconnectedSince = null;
      }
      observation.connectedSince = null;
      observation.disconnectedSince ??= now;
    }
    log.info('[presence] transport observed', {
      botAppId, connected, previousState: observation.confirmed?.state ?? 'unknown', observedAt: now,
      disconnectedSince: observation.disconnectedSince, startupProtectionActive: now < this.graceUntil,
    });
  }

  /** Invalidates in-flight work synchronously, before a control request returns. */
  settingsChanged(botAppId?: string): void {
    const now = this.now();
    log.info('[presence] settings changed', {
      ...(botAppId ? { botAppId } : {}), scope: botAppId ? 'bot' : 'admin',
      reason: 'settings_changed', observedAt: now, observationContinues: true,
    });
    if (botAppId === undefined) this.mutedThrough = now;
    for (const [id, observation] of this.observations) {
      if (botAppId !== undefined && botAppId !== id) continue;
      observation.mutedThrough = now;
      observation.generation++;
      if (observation.delivery) {
        log.info('[presence] delivery cancelled', { botAppId: id, reason: 'settings_changed' });
      }
      observation.delivery = undefined;
    }
  }

  async tick(): Promise<void> {
    if (this.stopped) return;
    if (!this.graceEnded && this.now() >= this.graceUntil) {
      this.graceEnded = true;
      log.info('[presence] startup protection', { phase: 'ended', graceUntil: this.graceUntil, observedAt: this.now() });
    }
    await Promise.all([...this.observations].map(async ([botAppId, observation]) => {
      if (observation.busy || this.now() < (observation.retryAt ?? 0)) return;
      observation.busy = true;
      try {
        await this.evaluate(botAppId, observation);
      } catch (error) {
        // A failed baseline write is retried by the next tick, never announced as saved.
        log.error('[presence] evaluation failed', {
          botAppId, err: error instanceof Error ? error.stack : String(error),
        });
      } finally {
        observation.busy = false;
      }
    }));
  }

  private async evaluate(botAppId: string, observation: Observation): Promise<void> {
    // Restored history and unregistered sockets cannot authorize notifications.
    if (!observation.registered) return;
    const now = this.now();
    let next: PresenceStateRow['state'] | undefined;
    let observedAt = now;
    if (observation.connectedSince !== null && now - observation.connectedSince >= PRESENCE_ONLINE_MS) {
      next = 'online';
      observedAt = observation.connectedSince;
      observation.disconnectedSince = null;
    } else if (observation.connectedSince === null && observation.disconnectedSince !== null
      && now - observation.disconnectedSince >= PRESENCE_OFFLINE_MS && observation.confirmed) {
      next = 'offline';
      observedAt = observation.disconnectedSince;
    }
    // Observe stability during startup, but never replace the durable comparison baseline.
    if (now < this.graceUntil || this.stopped) return;
    // Finish a partially persisted transition before recording its successor.
    if (observation.pending) {
      next = observation.pending.event.state;
      observedAt = observation.pending.observedAt;
    }
    if (next && next !== observation.confirmed?.state) {
      const generation = observation.pending?.generation ?? observation.generation;
      const previousState = observation.confirmed?.state ?? 'unknown';
      const row = observation.pending?.event ?? {
        botAppId, state: next, confirmedAt: now, previousState, id: randomUUID(),
        ...(observation.connectionId ? { connectionId: observation.connectionId } : {}),
        ...(next === 'offline' ? { disconnectedAt: observedAt } : {}),
      };
      observation.pending = { event: row, observedAt, generation };
      const saved = await this.options.save(row);
      if (saved === false) {
        if (observation.generation === generation) {
          observation.pending = undefined;
          observation.delivery = undefined;
          observation.retryAt = this.now() + PRESENCE_OFFLINE_MS;
        }
        return;
      }
      if (observation.generation !== generation && observation.connectionId !== row.connectionId) {
        if (observation.pending?.event === row) observation.pending = undefined;
        return;
      }
      observation.confirmed = row;
      observation.pending = undefined;
      log.info('[presence] confirmed', {
        botAppId, previousState, state: next, observedAt, confirmedAt: row.confirmedAt,
        stableForMs: now - observedAt, startupProtectionActive: false, persisted: true, persistedAt: now,
      });
      if (!this.stopped) {
        observation.delivery = {
          state: row, generation: observation.generation, attempts: 0, nextAt: now,
          suppressionReason: generation !== observation.generation ? 'state_changed'
            : observedAt <= Math.max(this.mutedThrough, observation.mutedThrough) ? 'settings_changed' : undefined,
        };
      }
    }
    const delivery = observation.delivery;
    if (!delivery || now < delivery.nextAt) return;
    const isCurrent = () => !this.stopped && observation.delivery === delivery
      && observation.generation === delivery.generation
      && observation.confirmed === delivery.state
      && (observation.connectedSince !== null) === (delivery.state.state === 'online');
    if (!isCurrent() || now - delivery.state.confirmedAt >= DELIVERY_TTL_MS) {
      log.info('[presence] delivery cancelled', {
        botAppId, reason: !isCurrent() ? 'state_changed' : 'delivery_expired',
      });
      observation.delivery = undefined;
      return;
    }
    delivery.attempts++;
    let result: PresenceSendResult;
    try {
      result = await this.options.send(delivery.state, isCurrent, delivery.suppressionReason);
    } catch (error) {
      // Unknown delivery outcome is not safe to retry.
      log.error('[presence] send outcome unknown', {
        botAppId, err: error instanceof Error ? error.stack : String(error),
      });
      if (observation.delivery === delivery) observation.delivery = undefined;
      return;
    }
    if (!isCurrent()) return;
    if (result.kind === 'failed' && result.retryAfterMs !== undefined
      && delivery.attempts < MAX_SEND_ATTEMPTS) {
      delivery.nextAt = this.now() + Math.max(1_000, result.retryAfterMs);
      log.info('[presence] retry scheduled', {
        botAppId, state: delivery.state.state, attempt: delivery.attempts, nextAt: delivery.nextAt, code: result.code,
      });
    } else {
      observation.delivery = undefined;
    }
  }
}
