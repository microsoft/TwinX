// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { odata, type TableClient } from '@azure/data-tables';
import type { DurableMessage } from './types.js';
import { peerLog } from './log.js';

type Schedule = Pick<DurableMessage, 'key' | 'messageId' | 'status' | 'attemptCount' | 'nextAttemptAtMs' | 'leaseUntilMs'>;
const partitionKey = 'active';
const timeKey = (ms: number) => String(ms).padStart(16, '0');
const dueAt = (m: Schedule) => m.status === 'pending' ? m.nextAttemptAtMs
  : m.status === 'delivering' ? m.leaseUntilMs : undefined;
function pointer(m: Schedule) {
  const at = dueAt(m);
  return at === undefined ? undefined : {
    partitionKey, rowKey: `${timeKey(at)}-${m.key}-${m.status}-${m.attemptCount}`, messageId: m.messageId,
  };
}

export class MessageDue {
  private resumeAfter?: string;
  constructor(private readonly table: TableClient) {}

  async initialize(messages: TableClient) {
    await this.table.createTable();
    const marker = { partitionKey: 'metadata', rowKey: 'backfill-v1' };
    try { await this.table.getEntity(marker.partitionKey, marker.rowKey); return; }
    catch (e) { if ((e as { statusCode?: number }).statusCode !== 404) throw e; }
    await this.backfill(messages);
    await this.table.upsertEntity(marker, 'Replace');
  }

  async sync(next: Schedule, previous?: Schedule): Promise<void> {
    const current = pointer(next);
    if (current) await this.table.upsertEntity(current, 'Replace');
    const old = previous && pointer(previous);
    if (old && old.rowKey !== current?.rowKey) await this.remove(old.rowKey);
  }

  private async remove(key: string) {
    try { await this.table.deleteEntity(partitionKey, key); }
    catch (e) { if ((e as { statusCode?: number }).statusCode !== 404) throw e; }
  }

  async list(now: number, limit: number, get: (id: string) => Promise<DurableMessage | undefined>) {
    let filter = odata`PartitionKey eq ${partitionKey} and RowKey lt ${timeKey(now + 1)}`;
    if (this.resumeAfter) filter += odata` and RowKey gt ${this.resumeAfter}`;
    const { value: page } = await this.table.listEntities<{messageId: string}>({
      queryOptions: { filter, select: ['RowKey', 'messageId'] },
    }).byPage({ maxPageSize: limit }).next();
    const due: DurableMessage[] = [];
    let cleanupFailed = false;
    for (const row of page ?? []) {
      const m = await get(row.messageId);
      if (m && pointer(m)?.rowKey === row.rowKey) due.push(m);
      else if (row.rowKey) {
        // A crash between the authoritative transition and pointer maintenance.
        try {
          if (m) await this.sync(m);
          await this.remove(row.rowKey);
        } catch (error) {
          cleanupFailed = true;
          peerLog.error('peer-storage', 'messages.due-cleanup-failed', {
            rowKey: row.rowKey, statusCode: (error as {statusCode?: number})?.statusCode,
          });
        }
      }
    }
    // Let later work through if an undeletable page keeps occupying the head.
    this.resumeAfter = cleanupFailed && page?.length === limit ? page.at(-1)?.rowKey : undefined;
    return due;
  }

  private async backfill(messages: TableClient) {
    let records = 0;
    const pages = messages.listEntities<{
      key: string; messageId: string; status: 'pending' | 'delivering'; attemptCount: number;
      nextAttemptAt: Date; leaseUntil: Date;
    }>({ queryOptions: {
      filter: "RowKey eq 'message' and (status eq 'pending' or status eq 'delivering')",
      select: ['key','messageId','status','attemptCount','nextAttemptAt','leaseUntil'],
    } }).byPage({ maxPageSize: 100 });
    for await (const page of pages) {
      for (const m of page) {
        await this.sync({ ...m, nextAttemptAtMs: m.nextAttemptAt.getTime(), leaseUntilMs: m.leaseUntil.getTime() });
        records++;
      }
    }
    return records;
  }
}
