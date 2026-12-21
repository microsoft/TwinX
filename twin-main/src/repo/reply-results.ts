// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { Database } from 'better-sqlite3';
import { z } from 'zod';
import { createHash } from 'node:crypto';

const ResultBlocks = z.array(z.union([z.string(), z.object({
  card: z.record(z.string(), z.unknown()), fallbackText: z.string(),
})])).min(1);
type StoredResult = {
  result_id: string; conversation_id: string; origin_event_id: string; occurred_at: number;
} & ({ blocks_json: string; error_code: null } | { blocks_json: null; error_code: 'RESULT_TOO_LARGE' });
const Identity = z.string().min(1).max(4096);
export class ReplyResultError extends Error {
  constructor(readonly code: string, message: string) { super(message); this.name = 'ReplyResultError'; }
}
export class ReplyResultsRepo {
  constructor(private readonly db: Database, private readonly now: () => number = Date.now) {}

  private read(row: StoredResult | undefined) {
    if (row?.error_code) throw new ReplyResultError(row.error_code, 'The completed reply exceeds 100 blocks or 1,000,000 UTF-8 JSON bytes.');
    if (!row) return null;
    return {
      schemaVersion: 1, resultId: row.result_id, conversationId: row.conversation_id,
      originEventId: row.origin_event_id, blocks: ResultBlocks.parse(JSON.parse(row.blocks_json)), occurredAt: row.occurred_at,
    };
  }

  recordResult(conversationId: string, originEventId: string, blocks: unknown[]) {
    Identity.parse(conversationId); Identity.parse(originEventId);
    const json = JSON.stringify(ResultBlocks.parse(blocks));
    const errorCode = blocks.length > 100 || Buffer.byteLength(json) > 1_000_000 ? 'RESULT_TOO_LARGE' : null;
    const stored = errorCode ? null : json;
    const resultId = `result_${createHash('sha256').update(JSON.stringify([conversationId, originEventId])).digest('hex')}`;
    this.db.transaction(() => {
      const existing = this.db.prepare('SELECT blocks_json, error_code FROM reply_results WHERE result_id = ?').get(resultId) as StoredResult | undefined;
      if (existing && (existing.blocks_json !== stored || existing.error_code !== errorCode)) {
        throw new ReplyResultError('RESULT_CONFLICT', 'This turn already has a different result');
      }
      if (!existing) this.db.prepare('INSERT INTO reply_results(result_id, conversation_id, origin_event_id, blocks_json, error_code, occurred_at) VALUES (?, ?, ?, ?, ?, ?)')
        .run(resultId, conversationId, originEventId, stored, errorCode, this.now());
    })();
    if (errorCode) throw new ReplyResultError(errorCode, 'The completed reply exceeds 100 blocks or 1,000,000 UTF-8 JSON bytes.');
    return resultId;
  }

  result(conversationId: string, resultId?: string) {
    Identity.parse(conversationId);
    if (resultId !== undefined) Identity.parse(resultId);
    const row = (resultId !== undefined
      ? this.db.prepare('SELECT * FROM reply_results WHERE conversation_id = ? AND result_id = ?').get(conversationId, resultId)
      : this.db.prepare('SELECT * FROM reply_results WHERE conversation_id = ? ORDER BY sequence DESC LIMIT 1').get(conversationId)) as StoredResult | undefined;
    return this.read(row);
  }

  resultForOrigin(conversationId: string, originEventId: string) {
    Identity.parse(conversationId);
    Identity.parse(originEventId);
    const row = this.db.prepare(
      'SELECT * FROM reply_results WHERE conversation_id = ? AND origin_event_id = ?',
    ).get(conversationId, originEventId) as StoredResult | undefined;
    // Recorded messages alone do not prove successful turn completion.
    return this.read(row);
  }
}
