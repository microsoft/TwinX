// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// conversation_sessions table — @microsoft/copilot-sdk session id per conversation.
//
// Lets us resume the prior Copilot session on worker restart instead of starting
// fresh every time. The on-disk session state is owned by the Copilot CLI
// (~/.copilot/session-state/<id>/), so this column just records the opaque id.
// The column name is `main_session_id` for historical reasons; the value is
// a Copilot SDK sessionId.

import type { Database } from 'better-sqlite3';
import { randomUUID } from 'node:crypto';
import type { ContextTierLevel, ReasoningEffortLevel } from '../agent-files/index.js';
import type { EventRow } from './events.js';

export const CONVERSATION_NEW_SESSION_BOUNDARY_TEXT =
  'New Copilot session started — the model will not remember earlier context. Conversation history remains unchanged.';

export interface PendingModelSelection {
  model: string | null;
  reasoningEffort: ReasoningEffortLevel | null;
  contextTier: ContextTierLevel | null;
}

export interface PendingSessionModel extends PendingModelSelection {
  conversationId: string;
  updatedAt: number;
}

export interface ResetConversationSessionResult {
  previousSdkSessionId: string | null;
  boundaryEvent: EventRow;
}

export interface SessionRow {
  conversationId: string;
  mainSessionId: string;
  createdAt: number;
  messageCount: number;
  totalInputTokens: number;
  totalOutputTokens: number;
  compactedAt: number | null;
}

export interface RecentSessionRow extends SessionRow {
  latestActivityAt: number;
}

export interface ActiveDiagnosticTaskRow {
  callId: string;
  conversationId: string;
  sessionId: string;
  createdAt: number;
}

export const RECENT_SESSION_WARMUP_WINDOW_MS = 24 * 60 * 60 * 1000;
export const RECENT_SESSION_WARMUP_LIMIT = 5;

export class SessionsRepo {
  constructor(private readonly db: Database) {}

  /**
   * Enumerate every conv ↔ SDK session binding twin-main currently owns.
   * Used by boot-time SDK transcript repair to know which on-disk session
   * directories (`~/.copilot/session-state/<id>/`) are safe to touch —
   * any session NOT returned here belongs to some other Copilot CLI
   * client and must be left alone.
   */
  listAll(): SessionRow[] {
    return this.db
      .prepare(
        `SELECT conversation_id as conversationId, main_session_id as mainSessionId,
                created_at as createdAt, message_count as messageCount,
                total_input_tokens as totalInputTokens,
                total_output_tokens as totalOutputTokens,
                compacted_at as compactedAt
           FROM conversation_sessions
          WHERE main_session_id IS NOT NULL`,
      )
      .all() as SessionRow[];
  }

  /** Most recently active persisted SDK sessions. Activity includes both the
   * conversation registry timestamp and appended event rows so inbound and
   * synthetic/bot activity participate in the same ordering. */
  listRecentlyActive(
    cutoff: number,
    limit = RECENT_SESSION_WARMUP_LIMIT,
  ): RecentSessionRow[] {
    return this.db
      .prepare(
        `WITH event_activity AS (
           SELECT conversation_id, MAX(ts) AS latest_event_at
             FROM events
            GROUP BY conversation_id
         )
         SELECT cs.conversation_id as conversationId,
                cs.main_session_id as mainSessionId,
                cs.created_at as createdAt,
                cs.message_count as messageCount,
                cs.total_input_tokens as totalInputTokens,
                cs.total_output_tokens as totalOutputTokens,
                cs.compacted_at as compactedAt,
                MAX(COALESCE(c.last_event_at, 0), COALESCE(ea.latest_event_at, 0))
                  as latestActivityAt
           FROM conversation_sessions cs
           JOIN conversations c ON c.id = cs.conversation_id
           LEFT JOIN event_activity ea ON ea.conversation_id = cs.conversation_id
          WHERE cs.main_session_id IS NOT NULL
            AND cs.conversation_id NOT LIKE '19:%@thread.tacv2'
            AND MAX(COALESCE(c.last_event_at, 0), COALESCE(ea.latest_event_at, 0)) >= ?
          ORDER BY latestActivityAt DESC, cs.conversation_id ASC
          LIMIT ?`,
      )
      .all(cutoff, limit) as RecentSessionRow[];
  }

  get(conversationId: string): SessionRow | null {
    const row = this.db
      .prepare(
        `SELECT conversation_id as conversationId, main_session_id as mainSessionId,
                created_at as createdAt, message_count as messageCount,
                total_input_tokens as totalInputTokens,
                total_output_tokens as totalOutputTokens,
                compacted_at as compactedAt
           FROM conversation_sessions
          WHERE conversation_id = ?`,
      )
      .get(conversationId) as SessionRow | undefined;
    return row ?? null;
  }

  private hasActiveDiagnosticTasksTable(): boolean {
    return !!this.db
      .prepare("SELECT 1 FROM sqlite_master WHERE type = 'table' AND name = 'active_diagnostic_tasks'")
      .get();
  }

  getPendingModel(conversationId: string): PendingSessionModel | null {
    const row = this.db
      .prepare(
        `SELECT conversation_id as conversationId, model,
                reasoning_effort as reasoningEffort,
                context_tier as contextTier,
                updated_at as updatedAt
           FROM pending_session_models
          WHERE conversation_id = ?`,
      )
      .get(conversationId) as PendingSessionModel | undefined;
    return row ?? null;
  }

  setPendingModel(conversationId: string, selection: PendingModelSelection): void {
    this.db
      .prepare(
        `INSERT INTO pending_session_models (conversation_id, model, reasoning_effort, context_tier, updated_at)
         VALUES (?, ?, ?, ?, ?)
         ON CONFLICT(conversation_id) DO UPDATE SET
           model = excluded.model,
           reasoning_effort = excluded.reasoning_effort,
           context_tier = excluded.context_tier,
           updated_at = excluded.updated_at`,
      )
      .run(
        conversationId,
        selection.model,
        selection.reasoningEffort,
        selection.contextTier,
        Date.now(),
      );
  }

  private clearPendingModel(conversationId: string): void {
    this.db.prepare('DELETE FROM pending_session_models WHERE conversation_id = ?').run(conversationId);
  }

  /** Insert on first turn; update mainSessionId if the SDK ever rekeys. */
  upsert(conversationId: string, mainSessionId: string, appliedPendingModel = false): void {
    const now = Date.now();
    this.db.transaction(() => {
      this.db
        .prepare(
          `INSERT INTO conversation_sessions (conversation_id, main_session_id, created_at, message_count, total_input_tokens, total_output_tokens)
           VALUES (?, ?, ?, 0, 0, 0)
           ON CONFLICT(conversation_id) DO UPDATE SET
             sdk_model_selected = CASE WHEN main_session_id = excluded.main_session_id THEN sdk_model_selected ELSE 0 END,
             main_session_id = excluded.main_session_id`,
        )
        .run(conversationId, mainSessionId, now);
      if (appliedPendingModel) {
        this.selectNativeModel(conversationId);
        this.clearPendingModel(conversationId);
      }
      if (this.hasActiveDiagnosticTasksTable()) {
        this.db
          .prepare('DELETE FROM active_diagnostic_tasks WHERE conversation_id = ? AND session_id != ?')
          .run(conversationId, mainSessionId);
      }
    })();
  }

  recordActiveDiagnosticTask(conversationId: string, sessionId: string, callId: string): void {
    this.db
      .prepare(
        `INSERT OR IGNORE INTO active_diagnostic_tasks (call_id, conversation_id, session_id, created_at)
         VALUES (?, ?, ?, ?)`,
      )
      .run(callId, conversationId, sessionId, Date.now());
  }

  deleteActiveDiagnosticTask(callId: string): void {
    if (!this.hasActiveDiagnosticTasksTable()) return;
    this.db.prepare('DELETE FROM active_diagnostic_tasks WHERE call_id = ?').run(callId);
  }

  listActiveDiagnosticTasks(conversationId?: string): ActiveDiagnosticTaskRow[] {
    if (!this.hasActiveDiagnosticTasksTable()) return [];
    return this.db
      .prepare(
        `SELECT call_id as callId, conversation_id as conversationId,
                session_id as sessionId, created_at as createdAt
           FROM active_diagnostic_tasks
          WHERE (? IS NULL OR conversation_id = ?)
          ORDER BY created_at ASC, call_id ASC`,
      )
      .all(conversationId ?? null, conversationId ?? null) as ActiveDiagnosticTaskRow[];
  }

  usesNativeModel(conversationId: string): boolean {
    const row = this.db.prepare('SELECT sdk_model_selected AS selected FROM conversation_sessions WHERE conversation_id = ?')
      .get(conversationId) as { selected: number } | undefined;
    return row?.selected === 1;
  }

  selectNativeModel(conversationId: string): void {
    this.db.prepare('UPDATE conversation_sessions SET sdk_model_selected = 1 WHERE conversation_id = ?').run(conversationId);
  }

  selectConfiguredModel(conversationId: string): void {
    this.db.prepare('UPDATE conversation_sessions SET sdk_model_selected = 0 WHERE conversation_id = ?').run(conversationId);
  }

  /** -1 means a saved model change must override the old SDK selection on the next load. */
  markConfiguredModelChanged(conversationId?: string): void {
    this.db.prepare(
      'UPDATE conversation_sessions SET sdk_model_selected = -1 WHERE (? IS NULL OR conversation_id = ?)',
    ).run(conversationId ?? null, conversationId ?? null);
  }

  hasConfiguredModelChange(conversationId: string): boolean {
    const row = this.db.prepare('SELECT sdk_model_selected AS selected FROM conversation_sessions WHERE conversation_id = ?')
      .get(conversationId) as { selected: number } | undefined;
    return row?.selected === -1;
  }

  /** Increment counters after each turn. Best-effort; tests can read aggregates. */
  recordTurn(
    conversationId: string,
    deltaMessages: number,
    deltaInputTokens: number,
    deltaOutputTokens: number,
  ): void {
    this.db
      .prepare(
        `UPDATE conversation_sessions
            SET message_count = message_count + ?,
                total_input_tokens = total_input_tokens + ?,
                total_output_tokens = total_output_tokens + ?
          WHERE conversation_id = ?`,
      )
      .run(deltaMessages, deltaInputTokens, deltaOutputTokens, conversationId);
  }

  /** Atomically remove the current SDK binding and append the durable
   * production transcript boundary. Existing events and pending_events are
   * append-only/untouched; the next worker therefore starts fresh while the
   * Web/DB history remains complete. */
  resetWithNewSessionBoundary(
    conversationId: string,
    fallbackPreviousSdkSessionId: string | null,
  ): ResetConversationSessionResult {
    const run = this.db.transaction((): ResetConversationSessionResult => {
      const current = this.get(conversationId);
      const previousSdkSessionId = current?.mainSessionId ?? fallbackPreviousSdkSessionId;
      const id = `evt_${randomUUID()}`;
      const ts = Date.now();
      const rawJson = JSON.stringify({
        previousSdkSessionId,
        modelContextReset: true,
        historyPreserved: true,
      });

      this.db
        .prepare(`DELETE FROM conversation_sessions WHERE conversation_id = ?`)
        .run(conversationId);
      this.clearPendingModel(conversationId);
      if (this.hasActiveDiagnosticTasksTable()) {
        this.db
          .prepare(`DELETE FROM active_diagnostic_tasks WHERE conversation_id = ?`)
          .run(conversationId);
      }
      this.db.prepare('UPDATE conversations SET session_agent_name = NULL WHERE id = ?').run(conversationId);
      this.db
        .prepare(
          `INSERT INTO events
             (id, conversation_id, ts, source, actor_kind, actor_id, actor_name,
              kind, text, reply_to_event_id, thread_root_id, raw_json, fed_to_model)
           VALUES (?, ?, ?, 'system', 'system', NULL, 'Twin',
                   'newSession', ?, NULL, NULL, ?, 1)`,
        )
        .run(id, conversationId, ts, CONVERSATION_NEW_SESSION_BOUNDARY_TEXT, rawJson);

      return {
        previousSdkSessionId,
        boundaryEvent: {
          id,
          conversationId,
          ts,
          source: 'system',
          actorKind: 'system',
          actorId: null,
          actorName: 'Twin',
          kind: 'newSession',
          text: CONVERSATION_NEW_SESSION_BOUNDARY_TEXT,
          replyToEventId: null,
          threadRootId: null,
          rawJson,
          fedToModel: 1,
          deliveryStatus: null,
        },
      };
    });
    return run();
  }

}
