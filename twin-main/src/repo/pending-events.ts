// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// pending_events — exact-id durable index for inbound messages whose Copilot
// turn has not reached local finalization.
//
// Lifecycle:
//   1. Orchestrator.handle inserts a row with admission_state='queued'.
//   2. Rejected worker admission fails the event and removes its exact row.
//   3. Before SDK submission, the admission fence marks admission_state='admitted'.
//   4. One turn boundary deletes every exact id consumed by that turn.
//   5. On process restart, active/unknown/ordinary leftovers are canceled and
//      never replayed; only provably unadmitted coalescable schedule successors
//      may be recovered.

import type { Database } from 'better-sqlite3';

export type PendingAdmissionState = 'queued' | 'admitted' | 'unknown';

export interface PendingEventRow {
  eventId: string;
  conversationId: string;
  enqueuedAt: number;
  attempts: number;
  lastError: string | null;
  admissionState: PendingAdmissionState;
  admittedAt: number | null;
  coalesceKey: string | null;
}

export interface EnqueuePendingOptions {
  admissionState?: PendingAdmissionState;
  coalesceKey?: string | null;
}

const SELECT_PENDING = `
  event_id as eventId, conversation_id as conversationId,
  enqueued_at as enqueuedAt, attempts, last_error as lastError,
  admission_state as admissionState, admitted_at as admittedAt,
  coalesce_key as coalesceKey
`;

export class PendingEventsRepo {
  constructor(private readonly db: Database) {}

  enqueue(eventId: string, conversationId: string, opts?: EnqueuePendingOptions): void {
    const now = Date.now();
    const admissionState = opts?.admissionState ?? 'queued';
    const coalesceKey = opts?.coalesceKey ?? null;
    this.db
      .prepare(
        `INSERT OR IGNORE INTO pending_events (
            event_id, conversation_id, enqueued_at, admission_state, admitted_at, coalesce_key)
         VALUES (?, ?, ?, ?, NULL, ?)`,
      )
      .run(eventId, conversationId, now, admissionState, coalesceKey);
  }

  get(eventId: string): PendingEventRow | null {
    const row = this.db
      .prepare(`SELECT ${SELECT_PENDING} FROM pending_events WHERE event_id = ?`)
      .get(eventId) as PendingEventRow | undefined;
    return row ?? null;
  }

  /** Persist the admission fence before SDK submission. */
  markAdmitted(eventIds: string[], admittedAt = Date.now()): number {
    const unique = Array.from(new Set(eventIds));
    if (unique.length === 0) return 0;
    const placeholders = unique.map(() => '?').join(',');
    return this.db
      .prepare(
        `UPDATE pending_events
            SET admission_state = 'admitted',
                admitted_at = COALESCE(admitted_at, ?)
          WHERE event_id IN (${placeholders})
            AND (admission_state != 'admitted' OR admitted_at IS NULL)`,
      )
      .run(admittedAt, ...unique).changes;
  }

  /** Atomically persist and verify the admission fence before SDK submission.
   *  Every existing `pending_events` row in `eventIds` must be fenced as
   *  `'admitted'`, and every id in `requiredIds` (e.g. recoverable coalescable
   *  inputs) must be present and fenced. */
  ensureAdmitted(eventIds: string[], requiredIds: string[] = [], admittedAt = Date.now()): boolean {
    const unique = Array.from(new Set(eventIds));
    const required = Array.from(new Set(requiredIds));
    if (unique.length === 0 && required.length === 0) return true;
    const all = Array.from(new Set([...unique, ...required]));
    const allPlaceholders = all.map(() => '?').join(',');
    return this.db.transaction(() => {
      this.db
        .prepare(
          `UPDATE pending_events
              SET admission_state = 'admitted',
                  admitted_at = COALESCE(admitted_at, ?)
            WHERE event_id IN (${allPlaceholders})
              AND (admission_state != 'admitted' OR admitted_at IS NULL)`,
        )
        .run(admittedAt, ...all);
      const unfenced = (
        this.db
          .prepare(
            `SELECT COUNT(*) as n
               FROM pending_events
              WHERE event_id IN (${allPlaceholders})
                AND (admission_state != 'admitted' OR admitted_at IS NULL)`,
          )
          .get(...all) as { n: number }
      ).n;
      if (unfenced !== 0) return false;
      if (required.length === 0) return true;
      const reqPlaceholders = required.map(() => '?').join(',');
      const fencedRequired = (
        this.db
          .prepare(
            `SELECT COUNT(*) as n
               FROM pending_events
              WHERE event_id IN (${reqPlaceholders})
                AND admission_state = 'admitted'
                AND admitted_at IS NOT NULL`,
          )
          .get(...required) as { n: number }
      ).n;
      return fencedRequired === required.length;
    })();
  }

  /**
   * Pop the oldest pending event for a conversation. Used by the worker when
   * the SDK iterator emits a 'result' message.
   */
  dequeueOldest(conversationId: string): PendingEventRow | null {
    const row = this.db
      .prepare(
        `SELECT ${SELECT_PENDING}
           FROM pending_events
          WHERE conversation_id = ?
          ORDER BY enqueued_at ASC
          LIMIT 1`,
      )
      .get(conversationId) as PendingEventRow | undefined;
    if (!row) return null;
    this.db.prepare(`DELETE FROM pending_events WHERE event_id = ?`).run(row.eventId);
    return row;
  }

  /** Delete the exact inbound rows one Copilot turn consumed. A steering turn
   * may consume an opener plus several immediate messages before one idle. */
  deleteByIds(eventIds: string[]): number {
    if (eventIds.length === 0) return 0;
    const placeholders = eventIds.map(() => '?').join(',');
    return this.db
      .prepare(`DELETE FROM pending_events WHERE event_id IN (${placeholders})`)
      .run(...eventIds).changes;
  }

  eventIds(conversationId: string): string[] {
    return (
      this.db
        .prepare(
          `SELECT event_id as eventId
             FROM pending_events
            WHERE conversation_id = ?
            ORDER BY enqueued_at ASC`,
        )
        .all(conversationId) as Array<{ eventId: string }>
    ).map((row) => row.eventId);
  }

  /** All pending events grouped by conversation, used on startup boot reconciliation. */
  listGroupedByConversation(): Map<string, PendingEventRow[]> {
    const rows = this.db
      .prepare(
        `SELECT ${SELECT_PENDING}
           FROM pending_events
          ORDER BY enqueued_at ASC, rowid ASC`,
      )
      .all() as PendingEventRow[];

    const map = new Map<string, PendingEventRow[]>();
    for (const r of rows) {
      const arr = map.get(r.conversationId) ?? [];
      arr.push(r);
      map.set(r.conversationId, arr);
    }
    return map;
  }

  depth(conversationId: string): number {
    const row = this.db
      .prepare(`SELECT COUNT(*) as n FROM pending_events WHERE conversation_id = ?`)
      .get(conversationId) as { n: number };
    return row.n;
  }

  /** Distinct conversations that still have queued (not-yet-processed) events,
   *  each with its queue depth. Backs the workload/idle-restart snapshot's
   *  "queued but not started" signal without materialising every pending row. */
  conversationsWithPending(): Array<{ conversationId: string; depth: number }> {
    return this.db
      .prepare(
        `SELECT conversation_id as conversationId, COUNT(*) as depth
           FROM pending_events
          GROUP BY conversation_id`,
      )
      .all() as Array<{ conversationId: string; depth: number }>;
  }

  incrementAttempts(eventId: string, errorMessage: string | null): void {
    this.db
      .prepare(
        `UPDATE pending_events
            SET attempts = attempts + 1,
                last_error = ?
          WHERE event_id = ?`,
      )
      .run(errorMessage, eventId);
  }
}
