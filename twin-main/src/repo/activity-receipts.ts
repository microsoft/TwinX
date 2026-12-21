// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { randomUUID } from 'node:crypto';
import type { Database } from 'better-sqlite3';
import type { ActivityEvent } from '../relay/client.js';

/** One per bot database. Only IDs and timestamps belong here, never activity bodies or tokens. */
export class ActivityReceipts {
  readonly storeId: string;
  private readonly pending = new Map<string, Promise<void>>();
  private readonly unrecorded = new Set<string>();
  private pruneAt = 0;

  constructor(private readonly db: Database, private readonly bot: string) {
    // A different laptop (or a fresh database) cannot deduplicate an ambiguous delivery.
    const row = db.prepare("SELECT activity_id FROM seen_activities WHERE activity_id GLOB 'store:*' LIMIT 1")
      .get() as { activity_id: string } | undefined;
    this.storeId = row ? row.activity_id.slice('store:'.length) : randomUUID();
    if (!row) db.prepare('INSERT INTO seen_activities (activity_id, seen_at) VALUES (?, 0)').run(`store:${this.storeId}`);
  }

  async admit(a: ActivityEvent, handle: () => void | Promise<void>): Promise<void> {
    const conversation = a.activity.conversation as { tenantId?: string; id?: string } | undefined;
    // Reactions and membership events can share the original message ID.
    const key = JSON.stringify([this.bot, conversation?.tenantId, conversation?.id, a.activity.type,
      a.activity.type === 'message' ? a.id : a.deliveryId]);
    const active = this.pending.get(key);
    if (active) return active;
    const now = Date.now();
    if (now >= this.pruneAt) {
      // Outlive the Relay's ten-minute replay window.
      this.db.prepare('DELETE FROM seen_activities WHERE seen_at > 0 AND seen_at < ?').run(now - 86_400_000);
      this.pruneAt = now + 3_600_000;
    }
    if (this.db.prepare('SELECT 1 FROM seen_activities WHERE activity_id = ?').get(key)) return;
    const admission = Promise.resolve().then(() => {
      if (!this.unrecorded.has(key)) return handle();
    }).then(() => this.record(key));
    this.pending.set(key, admission);
    try { await admission; } finally { this.pending.delete(key); }
  }

  private record(key: string): void {
    try {
      this.db.prepare('INSERT INTO seen_activities (activity_id, seen_at) VALUES (?, ?)').run(key, Date.now());
      this.unrecorded.delete(key);
    } catch (error) {
      // Admission already succeeded. Retry just the receipt write if the Relay reconnects.
      if (!this.unrecorded.has(key)) {
        this.unrecorded.add(key);
        setTimeout(() => this.unrecorded.delete(key), 600_000).unref();
      }
      throw error;
    }
  }
}
