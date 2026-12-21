// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// test_chat_events — transcript for a sandbox chat. Mirrors EventsRepo shape
// but lives in its own table so production queries never see test data.

import type { Database } from 'better-sqlite3';
import { randomUUID } from 'node:crypto';
import { MESSAGE_PREVIEW_ORDER, MESSAGE_PREVIEW_WHERE } from './message-preview.js';

export type TestChatEventSource = 'user' | 'bot' | 'system' | 'twin-subagent' | 'subagent' | 'schedule';
export type TestChatActorKind = 'user' | 'bot' | 'system' | 'subagent';
export type TestChatEventKind =
  | 'message'
  | 'botPosted'
  | 'botFiltered'
  | 'newSession'
  | 'edit'
  | 'reaction'
  | 'subagentDispatched'
  | 'subagentReplied'
  | 'subagentFailed'
  | 'system';

export interface TestChatEventRow {
  id: string;
  testChatId: string;
  ts: number;
  source: TestChatEventSource;
  actorKind: TestChatActorKind;
  actorName: string | null;
  kind: TestChatEventKind;
  text: string | null;
  rawJson: string;
}

export interface AppendTestChatEventInput {
  testChatId: string;
  ts?: number;
  source: TestChatEventSource;
  actorKind: TestChatActorKind;
  actorName?: string;
  kind: TestChatEventKind;
  text?: string;
  raw?: unknown;
}

export const TEST_CHAT_NEW_SESSION_BOUNDARY_TEXT =
  'New Copilot session started — the model will not remember earlier context. Test-chat history remains unchanged.';

export class TestChatEventsRepo {
  constructor(private readonly db: Database) {}

  append(input: AppendTestChatEventInput): TestChatEventRow {
    const id = `tce_${randomUUID()}`;
    const ts = input.ts ?? Date.now();
    const rawJson = JSON.stringify(input.raw ?? {});
    this.db
      .prepare(
        `INSERT INTO test_chat_events (id, test_chat_id, ts, source, actor_kind, actor_name, kind, text, raw_json)
         VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)`,
      )
      .run(
        id,
        input.testChatId,
        ts,
        input.source,
        input.actorKind,
        input.actorName ?? null,
        input.kind,
        input.text ?? null,
        rawJson,
      );
    return {
      id,
      testChatId: input.testChatId,
      ts,
      source: input.source,
      actorKind: input.actorKind,
      actorName: input.actorName ?? null,
      kind: input.kind,
      text: input.text ?? null,
      rawJson,
    };
  }

  /** Atomically clear the persisted SDK session id and append the durable
   *  transcript boundary. The old transcript is deliberately untouched. */
  appendNewSessionBoundary(
    testChatId: string,
    previousSdkSessionId: string | null,
  ): TestChatEventRow {
    const id = `tce_${randomUUID()}`;
    const ts = Date.now();
    const rawJson = JSON.stringify({
      previousSdkSessionId,
      modelContextReset: true,
      historyPreserved: true,
    });
    const run = this.db.transaction(() => {
      const updated = this.db
        .prepare(
          `UPDATE test_chats
              SET sdk_session_id = NULL, last_event_at = ?
            WHERE id = ?`,
        )
        .run(ts, testChatId);
      if (updated.changes !== 1) {
        throw new Error(`unknown test chat ${testChatId}`);
      }
      this.db
        .prepare(
          `INSERT INTO test_chat_events
             (id, test_chat_id, ts, source, actor_kind, actor_name, kind, text, raw_json)
           VALUES (?, ?, ?, 'system', 'system', 'Twin', 'newSession', ?, ?)`,
        )
        .run(id, testChatId, ts, TEST_CHAT_NEW_SESSION_BOUNDARY_TEXT, rawJson);
    });
    run();
    return {
      id,
      testChatId,
      ts,
      source: 'system',
      actorKind: 'system',
      actorName: 'Twin',
      kind: 'newSession',
      text: TEST_CHAT_NEW_SESSION_BOUNDARY_TEXT,
      rawJson,
    };
  }

  recent(testChatId: string, limit = 200): TestChatEventRow[] {
    return this.db
      .prepare(
        `SELECT id, test_chat_id as testChatId, ts, source,
                actor_kind as actorKind, actor_name as actorName,
                kind, text, raw_json as rawJson
           FROM test_chat_events
          WHERE test_chat_id = ?
          ORDER BY ts DESC
          LIMIT ?`,
      )
      .all(testChatId, limit) as TestChatEventRow[];
  }

  countByTestChat(testChatId: string): number {
    const row = this.db
      .prepare(`SELECT COUNT(*) as n FROM test_chat_events WHERE test_chat_id = ?`)
      .get(testChatId) as { n: number };
    return row.n;
  }

  latestMessages(testChatIds: string[]): Array<{
    testChatId: string;
    ts: number;
    actorKind: TestChatEventRow['actorKind'];
    actorName: string | null;
    text: string | null;
  }> {
    if (testChatIds.length === 0) return [];
    const placeholders = testChatIds.map(() => '?').join(', ');
    return this.db.prepare(
      `SELECT testChatId, ts, actorKind, actorName, text
         FROM (
           SELECT test_chat_id as testChatId, ts,
                  CASE
                    WHEN source = 'bot' THEN 'bot'
                    WHEN source = 'user' THEN 'user'
                    ELSE actor_kind
                  END as actorKind,
                  actor_name as actorName, text,
                  ROW_NUMBER() OVER (
                    PARTITION BY test_chat_id
                    ORDER BY ${MESSAGE_PREVIEW_ORDER}
                  ) as rn
             FROM test_chat_events
            WHERE test_chat_id IN (${placeholders})
              AND ${MESSAGE_PREVIEW_WHERE}
         )
        WHERE rn = 1`,
    ).all(...testChatIds) as Array<{
      testChatId: string;
      ts: number;
      actorKind: TestChatEventRow['actorKind'];
      actorName: string | null;
      text: string | null;
    }>;
  }

  /** Events for one UTC calendar day (key = "YYYY-MM-DD"). Chronological
   *  order. Mirrors EventsRepo.byDay so the conversation detail page can
   *  use the same logic for both production and test branches. */
  byDay(testChatId: string, day: string): TestChatEventRow[] {
    const range = utcDayRangeMs(day);
    if (!range) return [];
    return this.db
      .prepare(
        `SELECT id, test_chat_id as testChatId, ts, source,
                actor_kind as actorKind, actor_name as actorName,
                kind, text, raw_json as rawJson
           FROM test_chat_events
          WHERE test_chat_id = ? AND ts >= ? AND ts < ?
          ORDER BY ts ASC`,
      )
      .all(testChatId, range.startMs, range.endMs) as TestChatEventRow[];
  }

  daysWithEvents(testChatId: string): Array<{ day: string; count: number }> {
    return this.db
      .prepare(
        `SELECT strftime('%Y-%m-%d', ts / 1000, 'unixepoch') as day,
                COUNT(*) as count
           FROM test_chat_events
          WHERE test_chat_id = ?
          GROUP BY day
          ORDER BY day DESC`,
      )
      .all(testChatId) as Array<{ day: string; count: number }>;
  }
}

function utcDayRangeMs(day: string): { startMs: number; endMs: number } | null {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(day);
  if (!m) return null;
  const startMs = Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]));
  if (!Number.isFinite(startMs)) return null;
  return { startMs, endMs: startMs + 24 * 60 * 60 * 1000 };
}
