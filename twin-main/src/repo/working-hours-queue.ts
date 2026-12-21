// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { createHash, randomUUID } from 'node:crypto';
import type Database from 'better-sqlite3';
import { stripAttachmentTokens } from '../working-hours.js';

export const WORKING_HOURS_PER_SENDER_LIMIT = 20;
export const WORKING_HOURS_PER_BOT_LIMIT = 500;
export const WORKING_HOURS_TTL_MS = 7 * 24 * 60 * 60 * 1000;

export type WorkingHoursQueueDirection = 'inbound' | 'outbound';
export type WorkingHoursSourceType =
  | 'teams'
  | 'peer_message'
  | 'peer_task'
  | 'reply'
  | 'edit'
  | 'card'
  | 'peer_task_result';
export type WorkingHoursQueueStatus =
  | 'queued'
  | 'claimed'
  | 'done'
  | 'expired'
  | 'needs_owner'
  | 'dropped';

export interface WorkingHoursQueueRow {
  id: string;
  idempotencyKey: string;
  payloadHash: string;
  direction: WorkingHoursQueueDirection;
  sourceType: WorkingHoursSourceType;
  conversationId: string;
  senderKey: string;
  actorName: string | null;
  status: WorkingHoursQueueStatus;
  payloadJson: string;
  createdAt: number;
  expiresAt: number;
  claimedAt: number | null;
  completedAt: number | null;
  errorText: string | null;
}

export interface EnqueueWorkingHoursInput {
  idempotencyKey: string;
  direction: WorkingHoursQueueDirection;
  sourceType: WorkingHoursSourceType;
  conversationId: string;
  senderKey: string;
  actorName?: string | null;
  payload: unknown;
  nowMs?: number;
  ttlMs?: number;
  perSenderLimit?: number;
  perBotLimit?: number;
}

export interface EnqueueWorkingHoursResult {
  status: 'enqueued' | 'duplicate';
  row: WorkingHoursQueueRow;
  droppedIds: string[];
}

export interface ClaimedWorkingHoursBatch {
  conversationId: string;
  direction: WorkingHoursQueueDirection;
  rows: WorkingHoursQueueRow[];
  droppedCount: number;
}

export interface WorkingHoursQueueSummary {
  queued: number;
  queuedInbound: number;
  queuedOutbound: number;
  claimed: number;
  needsOwner: number;
  expired: number;
  dropped: number;
}

export class WorkingHoursConflictError extends Error {
  readonly code = 'WORKING_HOURS_IDEMPOTENCY_CONFLICT';
  constructor(idempotencyKey: string) {
    super(`Idempotency key conflict with different payload: ${idempotencyKey}`);
    this.name = 'WorkingHoursConflictError';
  }
}

export function buildWorkingHoursIdempotencyKey(parts: {
  targetBotId: string;
  sourceType: WorkingHoursSourceType;
  conversationId: string;
  senderKey: string;
  messageId: string;
}): string {
  return [
    parts.targetBotId.trim().toLowerCase() || 'local',
    parts.sourceType,
    parts.conversationId,
    parts.senderKey,
    parts.messageId,
  ].join('|');
}

function stableStringify(value: unknown): string {
  if (Array.isArray(value)) return `[${value.map(stableStringify).join(',')}]`;
  if (value && typeof value === 'object') {
    const entries = Object.entries(value as Record<string, unknown>)
      .filter(([, v]) => v !== undefined)
      .sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0));
    return `{${entries.map(([k, v]) => `${JSON.stringify(k)}:${stableStringify(v)}`).join(',')}}`;
  }
  return JSON.stringify(value);
}

function hashPayload(sanitizedPayload: unknown): { json: string; hash: string } {
  const json = stableStringify(sanitizedPayload);
  const hash = createHash('sha256').update(json).digest('hex');
  return { json, hash };
}

interface RawRow {
  id: string;
  idempotency_key: string;
  payload_hash: string;
  direction: WorkingHoursQueueDirection;
  source_type: WorkingHoursSourceType;
  conversation_id: string;
  sender_key: string;
  actor_name: string | null;
  status: WorkingHoursQueueStatus;
  payload_json: string;
  created_at: number;
  expires_at: number;
  claimed_at: number | null;
  completed_at: number | null;
  error_text: string | null;
}

function mapRow(r: RawRow): WorkingHoursQueueRow {
  return {
    id: r.id,
    idempotencyKey: r.idempotency_key,
    payloadHash: r.payload_hash,
    direction: r.direction,
    sourceType: r.source_type,
    conversationId: r.conversation_id,
    senderKey: r.sender_key,
    actorName: r.actor_name,
    status: r.status,
    payloadJson: r.payload_json,
    createdAt: r.created_at,
    expiresAt: r.expires_at,
    claimedAt: r.claimed_at,
    completedAt: r.completed_at,
    errorText: r.error_text,
  };
}

export class WorkingHoursQueueRepo {
  constructor(private readonly db: Database.Database) {}

  enqueue(input: EnqueueWorkingHoursInput): EnqueueWorkingHoursResult {
    const now = input.nowMs ?? Date.now();
    const ttlMs = input.ttlMs ?? WORKING_HOURS_TTL_MS;
    const perSenderLimit = input.perSenderLimit ?? WORKING_HOURS_PER_SENDER_LIMIT;
    const perBotLimit = input.perBotLimit ?? WORKING_HOURS_PER_BOT_LIMIT;
    const sanitized = stripAttachmentTokens(input.payload);
    const { json: payloadJson, hash: payloadHash } = hashPayload(sanitized);

    return this.db.transaction((): EnqueueWorkingHoursResult => {
      this.db.prepare(`
        UPDATE working_hours_queue
           SET status = 'expired', completed_at = ?
         WHERE status = 'queued' AND expires_at <= ?
      `).run(now, now);

      const existing = this.db.prepare(
        'SELECT * FROM working_hours_queue WHERE idempotency_key = ?',
      ).get(input.idempotencyKey) as RawRow | undefined;

      if (existing) {
        if (existing.payload_hash !== payloadHash) {
          throw new WorkingHoursConflictError(input.idempotencyKey);
        }
        return { status: 'duplicate', row: mapRow(existing), droppedIds: [] };
      }

      const id = `whq_${randomUUID()}`;
      const expiresAt = now + ttlMs;
      this.db.prepare(`
        INSERT INTO working_hours_queue (
          id, idempotency_key, payload_hash, direction, source_type,
          conversation_id, sender_key, actor_name, status, payload_json,
          created_at, expires_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, 'queued', ?, ?, ?)
      `).run(
        id,
        input.idempotencyKey,
        payloadHash,
        input.direction,
        input.sourceType,
        input.conversationId,
        input.senderKey,
        input.actorName ?? null,
        payloadJson,
        now,
        expiresAt,
      );

      const droppedIds: string[] = [];

      if (input.direction === 'inbound' && perSenderLimit > 0) {
        const senderCount = (this.db.prepare(`
          SELECT COUNT(*) AS cnt FROM working_hours_queue
           WHERE status = 'queued' AND direction = 'inbound' AND sender_key = ?
        `).get(input.senderKey) as { cnt: number }).cnt;
        const overflow = senderCount - perSenderLimit;
        if (overflow > 0) {
          const victims = this.db.prepare(`
            SELECT id FROM working_hours_queue
             WHERE status = 'queued' AND direction = 'inbound' AND sender_key = ?
             ORDER BY created_at ASC, rowid ASC
             LIMIT ?
          `).all(input.senderKey, overflow) as Array<{ id: string }>;
          for (const v of victims) {
            this.db.prepare(`
              UPDATE working_hours_queue
                 SET status = 'dropped', completed_at = ?, error_text = 'per_sender_overflow'
               WHERE id = ?
            `).run(now, v.id);
            droppedIds.push(v.id);
          }
        }
      }

      if (perBotLimit > 0) {
        const botCount = (this.db.prepare(`
          SELECT COUNT(*) AS cnt FROM working_hours_queue WHERE status = 'queued'
        `).get() as { cnt: number }).cnt;
        const overflow = botCount - perBotLimit;
        if (overflow > 0) {
          const victims = this.db.prepare(`
            SELECT id FROM working_hours_queue
             WHERE status = 'queued'
             ORDER BY created_at ASC, rowid ASC
             LIMIT ?
          `).all(overflow) as Array<{ id: string }>;
          for (const v of victims) {
            this.db.prepare(`
              UPDATE working_hours_queue
                 SET status = 'dropped', completed_at = ?, error_text = 'per_bot_overflow'
               WHERE id = ?
            `).run(now, v.id);
            droppedIds.push(v.id);
          }
        }
      }

      const inserted = this.db.prepare('SELECT * FROM working_hours_queue WHERE id = ?').get(id) as RawRow;
      return { status: 'enqueued', row: mapRow(inserted), droppedIds };
    })();
  }

  expireStale(nowMs = Date.now()): number {
    const info = this.db.prepare(`
      UPDATE working_hours_queue
         SET status = 'expired', completed_at = ?
       WHERE status = 'queued' AND expires_at <= ?
    `).run(nowMs, nowMs);
    return info.changes;
  }

  /** Crash recovery: items that were already claimed before a crash are NEVER
   *  retried automatically — flag them for the owner instead. */
  reconcileInterruptedOnBoot(nowMs = Date.now()): number {
    const info = this.db.prepare(`
      UPDATE working_hours_queue
         SET status = 'needs_owner',
             completed_at = ?,
             error_text = COALESCE(error_text, 'Interrupted while in progress before completion; not retried automatically.')
       WHERE status = 'claimed'
    `).run(nowMs);
    return info.changes;
  }

  /** Atomically claim the next ready work unit across conversations ordered
   *  FIFO by each conversation group's oldest queued item.
   *  - Outbound items are claimed one at a time (skipped when `includeOutbound` is false).
   *  - Peer Tasks and unidentified (`unknown:*`) senders are claimed individually.
   *  - Ordinary inbound items (`teams`, `peer_message`) for the picked
   *    conversation coalesce ONLY across consecutive queued rows with the same
   *    `sender_key` and `source_type` in strict chronological order so distinct
   *    callers or provenances never merge into one turn. Any unreported `dropped`
   *    markers for that conversation and sender are counted and finalized in the
   *    same transaction. */
  claimNextWorkUnit(opts: {
    nowMs?: number;
    excludeConversations?: ReadonlySet<string>;
    includeOutbound?: boolean;
  } = {}): ClaimedWorkingHoursBatch | null {
    const now = opts.nowMs ?? Date.now();
    const exclude = opts.excludeConversations ?? new Set<string>();
    const includeOutbound = opts.includeOutbound !== false;

    return this.db.transaction((): ClaimedWorkingHoursBatch | null => {
      this.db.prepare(`
        UPDATE working_hours_queue
           SET status = 'expired', completed_at = ?
         WHERE status = 'queued' AND expires_at <= ?
      `).run(now, now);

      const dirFilter = includeOutbound ? '' : "AND direction = 'inbound'";
      const candidates = this.db.prepare(`
        SELECT conversation_id, MIN(created_at) AS oldest_at, MIN(rowid) AS oldest_rowid
          FROM working_hours_queue
         WHERE status = 'queued' AND expires_at > ? ${dirFilter}
         GROUP BY conversation_id
         ORDER BY oldest_at ASC, oldest_rowid ASC
      `).all(now) as Array<{ conversation_id: string }>;

      const picked = candidates.find(c => !exclude.has(c.conversation_id));
      if (!picked) return null;

      const convRows = this.db.prepare(`
        SELECT * FROM working_hours_queue
         WHERE conversation_id = ? AND status = 'queued' AND expires_at > ? ${dirFilter}
         ORDER BY created_at ASC, rowid ASC
      `).all(picked.conversation_id, now) as RawRow[];

      if (convRows.length === 0) return null;
      const first = convRows[0]!;

      // Claim outbound items individually (preserves exact delivery order and
      // lets held results from an earlier turn deliver before new inbound work).
      if (first.direction === 'outbound') {
        const res = this.db.prepare(`
          UPDATE working_hours_queue
             SET status = 'claimed', claimed_at = ?
           WHERE id = ? AND status = 'queued'
        `).run(now, first.id);
        if (res.changes !== 1) return null;
        return {
          conversationId: picked.conversation_id,
          direction: 'outbound',
          rows: [mapRow({ ...first, status: 'claimed', claimed_at: now })],
          droppedCount: 0,
        };
      }

      // Claim Peer Tasks and unidentified senders individually. Ordinary inbound
      // items (`teams`, `peer_message`) coalesce only across consecutive queued
      // rows from the same sender_key and source_type so different callers or
      // provenances never merge and strict chronological order is preserved.
      let batchRaw: RawRow[];
      if (first.source_type === 'peer_task' || first.sender_key.startsWith('unknown:')) {
        batchRaw = [first];
      } else {
        batchRaw = [first];
        for (let i = 1; i < convRows.length; i++) {
          const next = convRows[i]!;
          if (
            next.direction !== 'inbound'
            || next.source_type !== first.source_type
            || next.sender_key !== first.sender_key
          ) {
            break;
          }
          batchRaw.push(next);
        }
      }

      const ids = batchRaw.map(r => r.id);
      const placeholders = ids.map(() => '?').join(',');
      this.db.prepare(`
        UPDATE working_hours_queue
           SET status = 'claimed', claimed_at = ?
         WHERE id IN (${placeholders}) AND status = 'queued'
      `).run(now, ...ids);

      const droppedRows = this.db.prepare(`
        SELECT id FROM working_hours_queue
         WHERE conversation_id = ? AND status = 'dropped' AND direction = 'inbound'
           AND sender_key = ?
      `).all(picked.conversation_id, first.sender_key) as Array<{ id: string }>;
      if (droppedRows.length > 0) {
        const dPlaceholders = droppedRows.map(() => '?').join(',');
        this.db.prepare(`
          UPDATE working_hours_queue
             SET status = 'done', error_text = COALESCE(error_text, 'overflow') || ':surfaced'
           WHERE id IN (${dPlaceholders})
        `).run(...droppedRows.map(d => d.id));
      }

      return {
        conversationId: picked.conversation_id,
        direction: 'inbound',
        rows: batchRaw.map(r => mapRow({ ...r, status: 'claimed', claimed_at: now })),
        droppedCount: droppedRows.length,
      };
    })();
  }

  markDone(ids: string[], nowMs = Date.now()): number {
    if (ids.length === 0) return 0;
    const placeholders = ids.map(() => '?').join(',');
    return this.db.prepare(`
      UPDATE working_hours_queue
         SET status = 'done', completed_at = ?
       WHERE id IN (${placeholders}) AND status = 'claimed'
    `).run(nowMs, ...ids).changes;
  }

  /** Return claimed items back to queued ONLY when a pre-execution window check
   *  closed before any SDK submission or outbound delivery was attempted. */
  requeueBeforeAttempt(ids: string[]): number {
    if (ids.length === 0) return 0;
    const placeholders = ids.map(() => '?').join(',');
    return this.db.prepare(`
      UPDATE working_hours_queue
         SET status = 'queued', claimed_at = NULL
       WHERE id IN (${placeholders}) AND status = 'claimed'
    `).run(...ids).changes;
  }

  markNeedsOwner(ids: string[], errorText: string, nowMs = Date.now()): number {
    if (ids.length === 0) return 0;
    const placeholders = ids.map(() => '?').join(',');
    return this.db.prepare(`
      UPDATE working_hours_queue
         SET status = 'needs_owner', completed_at = ?, error_text = ?
       WHERE id IN (${placeholders}) AND status = 'claimed'
    `).run(nowMs, errorText.slice(0, 1000), ...ids).changes;
  }

  dismissNeedsOwner(id: string, nowMs = Date.now()): boolean {
    return this.db.prepare(`
      UPDATE working_hours_queue
         SET status = 'done', completed_at = ?, error_text = COALESCE(error_text, '') || ' [dismissed by owner]'
       WHERE id = ? AND status = 'needs_owner'
    `).run(nowMs, id).changes > 0;
  }

  hasQueuedPeerTask(taskId: string): boolean {
    const rows = this.db.prepare(`
      SELECT payload_json FROM working_hours_queue
       WHERE direction = 'inbound' AND source_type = 'peer_task' AND status = 'queued'
    `).all() as Array<{ payload_json: string }>;
    for (const r of rows) {
      try {
        const parsed = JSON.parse(r.payload_json) as { task?: { taskId?: string } };
        if (parsed.task?.taskId === taskId) return true;
      } catch { /* ignore */ }
    }
    return false;
  }

  cancelQueuedPeerTask(taskId: string, conversationId: string, nowMs = Date.now()): boolean {
    const rows = this.db.prepare(`
      SELECT id, payload_json FROM working_hours_queue
       WHERE conversation_id = ? AND direction = 'inbound' AND source_type = 'peer_task' AND status = 'queued'
    `).all(conversationId) as Array<{ id: string; payload_json: string }>;
    for (const r of rows) {
      try {
        const parsed = JSON.parse(r.payload_json) as { task?: { taskId?: string } };
        if (parsed.task?.taskId === taskId) {
          const changed = this.db.prepare(`
            UPDATE working_hours_queue
               SET status = 'done', completed_at = ?, error_text = 'canceled_before_execution'
             WHERE id = ? AND status = 'queued'
          `).run(nowMs, r.id).changes;
          if (changed > 0) return true;
        }
      } catch { /* ignore */ }
    }
    return false;
  }

  get(id: string): WorkingHoursQueueRow | undefined {
    const row = this.db.prepare('SELECT * FROM working_hours_queue WHERE id = ?').get(id) as RawRow | undefined;
    return row ? mapRow(row) : undefined;
  }

  list(opts: { statuses?: WorkingHoursQueueStatus[]; limit?: number } = {}): WorkingHoursQueueRow[] {
    const limit = Math.max(1, Math.min(opts.limit ?? 100, 500));
    if (opts.statuses && opts.statuses.length > 0) {
      const placeholders = opts.statuses.map(() => '?').join(',');
      const rows = this.db.prepare(`
        SELECT * FROM working_hours_queue
         WHERE status IN (${placeholders})
         ORDER BY created_at ASC, rowid ASC
         LIMIT ?
      `).all(...opts.statuses, limit) as RawRow[];
      return rows.map(mapRow);
    }
    const rows = this.db.prepare(`
      SELECT * FROM working_hours_queue
       ORDER BY created_at DESC, rowid DESC
       LIMIT ?
    `).all(limit) as RawRow[];
    return rows.map(mapRow);
  }

  summary(nowMs = Date.now()): WorkingHoursQueueSummary {
    this.expireStale(nowMs);
    const counts = this.db.prepare(`
      SELECT status, direction, COUNT(*) AS cnt
        FROM working_hours_queue
       GROUP BY status, direction
    `).all() as Array<{ status: WorkingHoursQueueStatus; direction: WorkingHoursQueueDirection; cnt: number }>;
    const out: WorkingHoursQueueSummary = {
      queued: 0,
      queuedInbound: 0,
      queuedOutbound: 0,
      claimed: 0,
      needsOwner: 0,
      expired: 0,
      dropped: 0,
    };
    for (const row of counts) {
      if (row.status === 'queued') {
        out.queued += row.cnt;
        if (row.direction === 'inbound') out.queuedInbound += row.cnt;
        else out.queuedOutbound += row.cnt;
      } else if (row.status === 'claimed') {
        out.claimed += row.cnt;
      } else if (row.status === 'needs_owner') {
        out.needsOwner += row.cnt;
      } else if (row.status === 'expired') {
        out.expired += row.cnt;
      } else if (row.status === 'dropped') {
        out.dropped += row.cnt;
      }
    }
    return out;
  }
}
