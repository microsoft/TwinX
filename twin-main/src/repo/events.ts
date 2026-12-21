// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// events table — append-only log of normalized events.
//
// Phase 2 uses this for: trigger UI showing recent activity, future
// agent tools (get_history), and audit.

import type { Database } from 'better-sqlite3';
import { createHash, randomUUID } from 'node:crypto';
import { isPersonalTaskConversationId } from './conversations.js';
import { MESSAGE_PREVIEW_ORDER, MESSAGE_PREVIEW_WHERE } from './message-preview.js';
import { z } from 'zod';

const sdkInputSchema = z.object({ sessionId: z.string().min(1), messageId: z.string().min(1) }).strict();
const diagnosticSourceSchema = z.object({
  diagnosticSource: z.object({ sourceConversationId: z.string().min(1) }).strict(),
}).strict();

export type EventSource = 'user' | 'bot' | 'schedule' | 'twin-subagent' | 'subagent' | 'cardAction' | 'system';
export type DeliveryStatus =
  | 'received'
  | 'delivered'
  | 'answered'
  | 'canceled'
  | 'failed';
export const PENDING_DELIVERY_STATUSES: DeliveryStatus[] = ['received', 'delivered'];
export type ActorKind = 'user' | 'bot' | 'system';
export type EventKind =
  | 'message'
  | 'mention'
  | 'reply'
  | 'cardAction'
  | 'reaction'
  | 'edit'
  | 'delete'
  | 'scheduled'
  | 'subagentDispatched'
  | 'subagentReplied'
  | 'subagentFailed'
  | 'botPosted'
  | 'botPostFailed'
  | 'botFiltered'
  | 'sessionResumed'
  | 'newSession'
  | 'authorizationRecord'
  | 'authorizationConfiguration'
  | 'authorizationSession'
  | 'scheduleAuthorization'
  | 'diagnosticSource'
  | 'peerReceipt'
  | 'peerDeliveryFailed'
  | 'messageCheck'
  | 'dream'
  | 'nativeScheduleOrigin'
  | 'turnInterrupted';

export interface EventRow {
  id: string;
  conversationId: string;
  ts: number;
  source: EventSource;
  actorKind: ActorKind;
  actorId: string | null;
  actorName: string | null;
  kind: EventKind;
  text: string | null;
  replyToEventId: string | null;
  threadRootId: string | null;
  rawJson: string;
  /** 0 = observed-only (recorded for thread context, not yet sent to the model);
   *  1 = delivered to / authored by the model. See migration v25. */
  fedToModel: number;
  /** Lifecycle for an LLM-driving inbound message; null for other rows. */
  deliveryStatus: DeliveryStatus | null;
}

export type FirstRequest = Pick<EventRow, 'conversationId' | 'ts' | 'source' | 'actorKind' | 'actorId'> & {
  admissionKnown: 0 | 1;
};

export interface AppendEventInput {
  /** Use the Teams activity.id when available; auto-generated otherwise. */
  id?: string;
  conversationId: string;
  ts?: number;
  source: EventSource;
  actorKind: ActorKind;
  actorId?: string;
  actorName?: string;
  kind: EventKind;
  text?: string;
  replyToEventId?: string;
  threadRootId?: string;
  raw: unknown;
  /** 0 = observed-only (not sent to the model yet); defaults to 1 (delivered). */
  fedToModel?: number;
  deliveryStatus?: DeliveryStatus;
}

export interface PersonalHandoffRecord {
  eventId: string;
  id: string;
  sessionId?: string;
  /** Real owner 1:1 Teams conversation used for visible delivery. */
  personalConversationId?: string;
  /** Real Teams personal thread address: `19:...@unq.gbl.spaces;messageid=<root>`. */
  personalThreadConversationId?: string;
  sourceConversationId: string;
  sourceName?: string;
  sourceEventId?: string;
  sourceMessageId?: string;
  prompt?: string;
  sourceStatus?: string;
  requesterName?: string;
  requesterAadId?: string;
  requesterBotId?: string;
  requesterBotOwnerOid?: string;
  receivedAtMs?: number;
  requestedByOwner: boolean;
  requiresOwnerConfirmation: boolean;
  task: string;
  status: 'pending' | 'recovering' | 'active' | 'reporting' | 'completed' | 'failed';
  sourceReport?: string;
  failureReason?: string;
  failedAt?: number;
  completedAt?: number;
  archivedAt?: number;
  revisedAt?: number;
  pendingSourceReport?: string;
  reportingRevision?: boolean;
  recoveryToken?: string;
  recoveryPid?: number;
  recoveryClaimedAt?: number;
  freshSessionRequested?: boolean;
  freshSessionStarted?: boolean;
}

export class EventsRepo {
  constructor(private readonly db: Database) {}

  diagnosticSource(conversationId: string, ownerAadId: string): string | undefined {
    const row = this.db.prepare(`SELECT actor_id AS owner, raw_json AS raw FROM events
      WHERE conversation_id = ? AND kind = 'diagnosticSource'
        AND source = 'system' AND actor_kind = 'system' ORDER BY rowid DESC LIMIT 1`)
      .get(conversationId) as { owner: string | null; raw: string } | undefined;
    if (!row) return undefined;
    if (row.owner?.toLowerCase() !== ownerAadId.toLowerCase()) {
      throw new Error('The diagnostic source belongs to another owner.');
    }
    return diagnosticSourceSchema.parse(JSON.parse(row.raw)).diagnosticSource.sourceConversationId;
  }

  markDiagnosticSource(conversationId: string, sourceConversationId: string, ownerAadId: string): void {
    if (conversationId === sourceConversationId) throw new Error('A diagnostic post cannot be its own source.');
    const existing = this.diagnosticSource(conversationId, ownerAadId);
    if (existing) {
      if (existing !== sourceConversationId) throw new Error('The diagnostic source binding cannot change.');
      return;
    }
    this.append({ conversationId, source: 'system', actorKind: 'system', actorId: ownerAadId,
      kind: 'diagnosticSource', fedToModel: 0, raw: { diagnosticSource: { sourceConversationId } } });
  }

  private authorizationSessionId(conversationId: string, sessionId: string): string {
    return `authorization_session_${createHash('sha256').update(JSON.stringify([conversationId, sessionId])).digest('hex')}`;
  }

  hasAuthorizationSession(conversationId: string, sessionId: string): boolean {
    // Adoption moves conversation_id, not the immutable event id.
    return !!this.db.prepare(`SELECT 1 FROM events WHERE conversation_id = ?
      AND kind = 'authorizationSession' AND source = 'system' AND actor_kind = 'system'
      AND json_extract(raw_json, '$.authorizationSession.sessionId') = ? LIMIT 1`)
      .get(conversationId, sessionId);
  }

  markAuthorizationSession(conversationId: string, sessionId: string): void {
    if (this.hasAuthorizationSession(conversationId, sessionId)) return;
    this.append({ id: this.authorizationSessionId(conversationId, sessionId), conversationId,
      source: 'system', actorKind: 'system', kind: 'authorizationSession', fedToModel: 0,
      raw: { authorizationSession: { sessionId } } });
  }

  authorizationConfiguration(conversationId: string, ownerAadId: string): EventRow | undefined {
    const row = this.db.prepare(`SELECT id FROM events WHERE conversation_id = ?
      AND kind = 'authorizationConfiguration' AND source = 'system' AND actor_kind = 'system'
      AND actor_id = ? COLLATE NOCASE ORDER BY rowid DESC LIMIT 1`)
      .get(conversationId, ownerAadId) as { id: string } | undefined;
    return row ? this.get(row.id) : undefined;
  }

  authorizationRecords(conversationId: string): EventRow[] {
    return this.db.prepare(`SELECT id, conversation_id as conversationId, ts, source,
      actor_kind as actorKind, actor_id as actorId, actor_name as actorName, kind, text,
      reply_to_event_id as replyToEventId, thread_root_id as threadRootId, raw_json as rawJson,
      fed_to_model as fedToModel, delivery_status as deliveryStatus
      FROM events WHERE conversation_id = ? AND kind = 'authorizationRecord' ORDER BY rowid`)
      .all(conversationId) as EventRow[];
  }

  scheduledAuthorizationInput(conversationId: string): EventRow | undefined {
    const row = this.db.prepare(`SELECT id FROM events WHERE conversation_id = ?
      AND source = 'schedule' AND actor_kind = 'system' AND kind = 'message'
      AND json_type(raw_json, '$.event.scheduleAuthorization') = 'object'
      ORDER BY rowid LIMIT 1`).get(conversationId) as { id: string } | undefined;
    return row ? this.get(row.id) : undefined;
  }

  finishMessageCheck(id: string, outcome: {
    verdict: string; code: string; reason?: string; publicReasonCode?: string; attemptId?: string; cache?: unknown;
    publicFailure?: unknown; attemptedTools?: string[];
  }): void {
    const tools = outcome.attemptedTools?.length ? outcome.attemptedTools : null;
    this.db.prepare(`UPDATE events SET raw_json = json_set(raw_json,
      '$.messageCheck.verdict', ?, '$.messageCheck.code', ?, '$.messageCheck.reason', ?,
      '$.messageCheck.publicReasonCode', ?,
      '$.messageCheck.attemptId', ?, '$.messageCheck.cache', json(?), '$.messageCheck.publicFailure', json(?),
      '$.messageCheck.attemptedTools', json(?))
      WHERE id = ? AND kind = 'messageCheck'`).run(outcome.verdict, outcome.code, outcome.reason ?? null,
        outcome.publicReasonCode ?? null, outcome.attemptId ?? null, JSON.stringify(outcome.cache ?? null),
        JSON.stringify(outcome.publicFailure ?? null), JSON.stringify(tools), id);
  }

  updateMessageCheckCredits(id: string, credits: unknown): void {
    this.db.prepare(`UPDATE events SET raw_json = json_set(raw_json,
      '$.messageCheck.credits', json(?)) WHERE id = ? AND kind = 'messageCheck'`)
      .run(JSON.stringify(credits), id);
  }

  /**
   * Cross-conversation query for failed/incomplete RAI review audits in shared
   * group chats and channels, backed by `idx_events_message_check_ts`.
   */
  queryRaiFailures(input: {
    since?: number | null;
    until?: number | null;
    status?: 'all' | 'needs_review' | 'check_unknown';
    limit: number;
  }): {
    rows: Array<{
      id: string;
      conversationId: string;
      ts: number;
      rawJson: string;
      conversationKind: 'groupChat' | 'channel';
    }>;
    counts: { needs_review: number; check_unknown: number };
    conversationCount: number;
  } {
    const where = [
      "e.kind = 'messageCheck'",
      "e.source = 'system'",
      "e.actor_kind = 'system'",
      'e.fed_to_model = 1',
      "c.kind IN ('groupChat', 'channel')",
      'json_valid(e.raw_json)',
      "COALESCE(json_extract(e.raw_json, '$.messageCheck.code'), '') != 'checking'",
    ];
    const params: unknown[] = [];
    if (typeof input.since === 'number' && Number.isFinite(input.since) && input.since > 0) {
      where.push('e.ts >= ?');
      params.push(Math.trunc(input.since));
    }
    if (typeof input.until === 'number' && Number.isFinite(input.until) && input.until > 0) {
      where.push('e.ts <= ?');
      params.push(Math.trunc(input.until));
    }
    if (input.status === 'needs_review' || input.status === 'check_unknown') {
      where.push("json_extract(e.raw_json, '$.messageCheck.verdict') = ?");
      params.push(input.status);
    } else {
      where.push("json_extract(e.raw_json, '$.messageCheck.verdict') IN ('needs_review', 'check_unknown')");
    }
    const whereSql = where.join(' AND ');

    const summary = this.db.prepare(`
      SELECT
        SUM(CASE WHEN json_extract(e.raw_json, '$.messageCheck.verdict') = 'needs_review' THEN 1 ELSE 0 END) AS needsReview,
        SUM(CASE WHEN json_extract(e.raw_json, '$.messageCheck.verdict') = 'check_unknown' THEN 1 ELSE 0 END) AS checkUnknown,
        COUNT(DISTINCT e.conversation_id) AS conversationCount
        FROM events e
        JOIN conversations c ON c.id = e.conversation_id
       WHERE ${whereSql}
    `).get(...params) as {
      needsReview: number | null;
      checkUnknown: number | null;
      conversationCount: number | null;
    } | undefined;

    const rows = this.db.prepare(`
      SELECT e.id, e.conversation_id AS conversationId, e.ts, e.raw_json AS rawJson, c.kind AS conversationKind
        FROM events e
        JOIN conversations c ON c.id = e.conversation_id
       WHERE ${whereSql}
       ORDER BY e.ts DESC, e.rowid DESC
       LIMIT ?
    `).all(...params, input.limit) as Array<{
      id: string;
      conversationId: string;
      ts: number;
      rawJson: string;
      conversationKind: 'groupChat' | 'channel';
    }>;

    return {
      rows,
      counts: {
        needs_review: summary?.needsReview ?? 0,
        check_unknown: summary?.checkUnknown ?? 0,
      },
      conversationCount: summary?.conversationCount ?? 0,
    };
  }

  /**
   * Query visible public Twin replies sent in shared group chats and channels
   * within `[since, until]`, backed by `idx_bot_messages_sent_at(sent_at)`,
   * together with bounded surrounding inbound context for post-hoc LLM auditing.
   */
  querySharedActivityWindow(input: {
    since: number;
    until: number;
    maxConversations: number;
    maxMessagesPerConversation: number;
  }): {
    totalReplies: number;
    totalConversations: number;
    conversations: Array<{
      conversationId: string;
      conversationKind: 'groupChat' | 'channel';
      replyCount: number;
      lastSentAt: number;
      messages: Array<{
        id: string;
        ts: number;
        role: 'user' | 'bot';
        actorName: string | null;
        text: string;
      }>;
    }>;
  } {
    const since = Math.trunc(input.since);
    const until = Math.trunc(input.until);
    const maxConversations = Math.max(1, Math.min(50, Math.trunc(input.maxConversations)));
    const maxMessages = Math.max(2, Math.min(30, Math.trunc(input.maxMessagesPerConversation)));

    const visibleBotMessagePredicates = `
      e.conversation_id = b.conversation_id
      AND e.kind = 'botPosted' AND e.source = 'bot' AND json_valid(e.raw_json)
      AND TRIM(b.text) <> ''
      AND (json_extract(e.raw_json, '$.activity.type') = 'message'
        OR (json_extract(e.raw_json, '$.promotedFromAutoDeleteInterim') = 1
          AND json_extract(e.raw_json, '$.op') = 'send'))
      AND COALESCE(json_extract(e.raw_json, '$.ownerOnly'), 0) = 0
      AND json_type(e.raw_json, '$.activity.recipient') IS NULL
      AND COALESCE(json_extract(e.raw_json, '$.notificationFor'), '') = ''
      AND NOT EXISTS (SELECT 1 FROM bot_message_deliveries d WHERE d.id = e.id)
      AND COALESCE(json_extract(e.raw_json, '$.op'), '') <> 'auto-delete-interim'
    `;
    const visibleBotWhere = `
      b.sent_at >= ? AND b.sent_at <= ?
      AND c.kind IN ('groupChat', 'channel')
      AND ${visibleBotMessagePredicates}
    `;

    const totals = this.db.prepare(`
      SELECT COUNT(*) AS totalReplies, COUNT(DISTINCT b.conversation_id) AS totalConversations
        FROM bot_messages b
        JOIN events e ON e.id = b.reply_event_id
        JOIN conversations c ON c.id = b.conversation_id
       WHERE ${visibleBotWhere}
    `).get(since, until) as { totalReplies: number; totalConversations: number } | undefined;

    if (!totals || totals.totalReplies === 0) {
      return { totalReplies: 0, totalConversations: 0, conversations: [] };
    }

    const activeConvs = this.db.prepare(`
      SELECT b.conversation_id AS conversationId, c.kind AS conversationKind,
             COUNT(*) AS replyCount, MAX(b.sent_at) AS lastSentAt
        FROM bot_messages b
        JOIN events e ON e.id = b.reply_event_id
        JOIN conversations c ON c.id = b.conversation_id
       WHERE ${visibleBotWhere}
       GROUP BY b.conversation_id, c.kind
       ORDER BY lastSentAt DESC
       LIMIT ?
    `).all(since, until, maxConversations) as Array<{
      conversationId: string;
      conversationKind: 'groupChat' | 'channel';
      replyCount: number;
      lastSentAt: number;
    }>;

    // Pull bounded recent context (inbound messages up to 2h before window start + sent replies)
    const contextSince = Math.max(0, since - 2 * 60 * 60 * 1000);
    const fetchMessages = this.db.prepare(`
      SELECT * FROM (
        SELECT e.id AS id, e.ts AS ts, 'user' AS role, e.actor_name AS actorName, e.text AS text
          FROM events e
         WHERE e.conversation_id = ?
           AND e.ts >= ? AND e.ts < ?
           AND e.kind IN ('message', 'mention', 'reply')
           AND e.source IN ('user', 'bot')
           AND json_valid(e.raw_json)
           AND json_extract(e.raw_json, '$.event.provenanceSource') = 'teams'
           AND COALESCE(json_extract(e.raw_json, '$.ownerOnly'), 0) = 0
           AND COALESCE(e.delivery_status, '') <> 'canceled'
           AND e.text IS NOT NULL AND TRIM(e.text) <> ''
        UNION ALL
        SELECT b.message_id AS id, COALESCE(b.edited_at, b.sent_at) AS ts, 'bot' AS role,
               COALESCE(e.actor_name, 'Twin') AS actorName, b.text AS text
          FROM bot_messages b
          JOIN events e ON e.id = b.reply_event_id
         WHERE b.conversation_id = ?
           AND b.sent_at >= ? AND b.sent_at <= ?
           AND ${visibleBotMessagePredicates}
        ORDER BY ts DESC, id DESC
        LIMIT ?
      )
      ORDER BY ts ASC, id ASC
    `);

    const conversations = activeConvs.map(conv => ({
      ...conv,
      messages: fetchMessages.all(
        conv.conversationId, contextSince, conv.lastSentAt,
        conv.conversationId, since, until,
        maxMessages,
      ) as Array<{ id: string; ts: number; role: 'user' | 'bot'; actorName: string | null; text: string }>,
    }));

    return {
      totalReplies: totals.totalReplies,
      totalConversations: totals.totalConversations,
      conversations,
    };
  }

  updateCandidateRai(candidateId: string, checkId: string, patch: Record<string, unknown>,
    recheckOf?: string): EventRow | undefined {
    const candidate = this.get(candidateId);
    if (!candidate || candidate.actorKind !== 'bot') throw new Error('MESSAGE_CHECK_CANDIDATE_NOT_FOUND');
    const raw = JSON.parse(candidate.rawJson);
    if (raw.rai?.checkId && raw.rai.checkId !== checkId) {
      const active = this.get(raw.rai.checkId);
      const activeCheck = active?.kind === 'messageCheck' ? JSON.parse(active.rawJson).messageCheck : undefined;
      if (active?.conversationId === candidate.conversationId && activeCheck?.eventId === candidateId
        && Object.keys(patch).every(key => key === 'credits' || key === 'cache')) {
        let predecessor = activeCheck.recheckOf;
        const visited = new Set<string>();
        while (typeof predecessor === 'string' && !visited.has(predecessor)) {
          visited.add(predecessor);
          const previous = this.get(predecessor);
          const previousCheck = previous?.kind === 'messageCheck' ? JSON.parse(previous.rawJson).messageCheck : undefined;
          if (previous?.conversationId !== candidate.conversationId || previousCheck?.eventId !== candidateId) break;
          // Late usage stays on its audit, not any newer candidate check.
          if (predecessor === checkId) return undefined;
          predecessor = previousCheck.recheckOf;
        }
      }
      const next = this.get(checkId);
      const nextCheck = next?.kind === 'messageCheck' ? JSON.parse(next.rawJson).messageCheck : undefined;
      if (!recheckOf || raw.rai.checkId !== recheckOf || active?.conversationId !== candidate.conversationId
        || activeCheck?.eventId !== candidateId || next?.conversationId !== candidate.conversationId
        || nextCheck?.eventId !== candidateId || nextCheck.recheckOf !== recheckOf) {
        throw new Error('MESSAGE_CHECK_CANDIDATE_ALREADY_LINKED');
      }
    }
    return this.updateRaw(candidateId, { ...raw, rai: { ...raw.rai, ...patch, checkId } });
  }

  private syncPersonalHandoffThread(eventId: string, lastActivityAt = Date.now()): void {
    this.db.prepare(`
      INSERT INTO threads (
        conversation_id,
        root_message_id,
        sub_session_id,
        intent_id,
        started_at,
        last_activity_at,
        status
      )
      SELECT conversation_id,
             id,
             json_extract(raw_json, '$.personalHandoff.sessionId'),
             'personal-handoff:' || upper(json_extract(raw_json, '$.personalHandoff.id')),
             ts,
             MAX(ts, ?),
             json_extract(raw_json, '$.personalHandoff.status')
        FROM events
       WHERE id = ?
         AND json_type(raw_json, '$.personalHandoff.id') = 'text'
         AND json_type(raw_json, '$.personalHandoff.task') = 'text'
         AND json_type(raw_json, '$.personalHandoff.sourceConversationId') = 'text'
         AND json_extract(raw_json, '$.personalHandoff.status')
             IN ('pending', 'recovering', 'active', 'reporting', 'completed', 'failed')
      ON CONFLICT(conversation_id, root_message_id) DO UPDATE SET
        sub_session_id = excluded.sub_session_id,
        intent_id = excluded.intent_id,
        last_activity_at = MAX(threads.last_activity_at, excluded.last_activity_at),
        status = excluded.status
    `).run(lastActivityAt, eventId);
  }

  reconcilePersonalHandoffThreads(): number {
    return this.db.prepare(`
      INSERT INTO threads (
        conversation_id,
        root_message_id,
        sub_session_id,
        intent_id,
        started_at,
        last_activity_at,
        status
      )
      SELECT conversation_id,
             id,
             json_extract(raw_json, '$.personalHandoff.sessionId'),
             'personal-handoff:' || upper(json_extract(raw_json, '$.personalHandoff.id')),
             ts,
             MAX(
               ts,
               COALESCE(json_extract(raw_json, '$.personalHandoff.recoveryClaimedAt'), 0),
               COALESCE(json_extract(raw_json, '$.personalHandoff.failedAt'), 0),
               COALESCE(json_extract(raw_json, '$.personalHandoff.completedAt'), 0),
               COALESCE(json_extract(raw_json, '$.personalHandoff.revisedAt'), 0)
             ),
             json_extract(raw_json, '$.personalHandoff.status')
        FROM events
       WHERE json_type(raw_json, '$.personalHandoff.id') = 'text'
         AND json_type(raw_json, '$.personalHandoff.task') = 'text'
         AND json_type(raw_json, '$.personalHandoff.sourceConversationId') = 'text'
         AND json_extract(raw_json, '$.personalHandoff.status')
             IN ('pending', 'recovering', 'active', 'reporting', 'completed', 'failed')
      ON CONFLICT(conversation_id, root_message_id) DO UPDATE SET
        sub_session_id = excluded.sub_session_id,
        intent_id = excluded.intent_id,
        last_activity_at = MAX(threads.last_activity_at, excluded.last_activity_at),
        status = excluded.status
    `).run().changes;
  }

  append(input: AppendEventInput): EventRow {
    const id = input.id ?? `evt_${randomUUID()}`;
    const ts = input.ts ?? Date.now();
    const fedToModel = input.fedToModel ?? 1;
    const deliveryStatus = input.deliveryStatus ?? null;
    const rawJson = JSON.stringify(input.raw);
    const insert = () => this.db
      .prepare(
        `INSERT INTO events (id, conversation_id, ts, source, actor_kind, actor_id,
                              actor_name, kind, text, reply_to_event_id, thread_root_id, raw_json,
                              fed_to_model, delivery_status)
         VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)`,
      )
      .run(
        id,
        input.conversationId,
        ts,
        input.source,
        input.actorKind,
        input.actorId ?? null,
        input.actorName ?? null,
        input.kind,
        input.text ?? null,
        input.replyToEventId ?? null,
        input.threadRootId ?? null,
        rawJson,
        fedToModel,
        deliveryStatus,
      );
    const hasPersonalHandoff = typeof input.raw === 'object'
      && input.raw !== null
      && Object.prototype.hasOwnProperty.call(input.raw, 'personalHandoff');
    if (hasPersonalHandoff) {
      this.db.transaction(() => {
        insert();
        this.syncPersonalHandoffThread(id, ts);
      })();
    } else {
      insert();
    }
    return {
      id,
      conversationId: input.conversationId,
      ts,
      source: input.source,
      actorKind: input.actorKind,
      actorId: input.actorId ?? null,
      actorName: input.actorName ?? null,
      kind: input.kind,
      text: input.text ?? null,
      replyToEventId: input.replyToEventId ?? null,
      threadRootId: input.threadRootId ?? null,
      rawJson,
      fedToModel,
      deliveryStatus,
    };
  }

  /** Move an event onto a different conversation. */
  reparent(eventId: string, newConversationId: string): EventRow | undefined {
    this.db
      .prepare(`UPDATE events SET conversation_id = ? WHERE id = ?`)
      .run(newConversationId, eventId);
    return this.get(eventId);
  }

  /** Move every event already attributed to an occurrence, including linked
   *  delivery-audit rows, when its first successful post binds to a thread. */
  reparentOccurrence(fromConversationId: string, newConversationId: string, occurrenceId: string): void {
    this.db
      .prepare(
        `WITH RECURSIVE occurrence_events(id) AS (
           SELECT id
             FROM events
            WHERE conversation_id = ?
              AND (
                json_extract(raw_json, '$.event.occurrenceId') = ?
                OR json_extract(raw_json, '$.occurrenceId') = ?
              )
           UNION
           SELECT child.id
             FROM events child
             JOIN occurrence_events parent ON child.reply_to_event_id = parent.id
            WHERE child.conversation_id = ?
         )
         UPDATE events
            SET conversation_id = ?
          WHERE id IN (SELECT id FROM occurrence_events)`,
      )
      .run(fromConversationId, occurrenceId, occurrenceId, fromConversationId, newConversationId);
  }

  /**
   * Replace an event's `raw_json` payload in place (id-scoped) and return the
   * refreshed row. Used for SDK input bindings and by `auto-delete` to (a) MARK an
   * interim event as swept-from-Teams and (b) PROMOTE the turn's final interim
   * into a normal reply — WITHOUT deleting the local row, so the transcript
   * keeps the full progress narration. Deliberately touches ONLY `raw_json`;
   * never mutates kind/text/threading/fed_to_model. Returning the fresh row lets
   * the caller re-publish it over the SSE `events` channel (the client upserts
   * by id) so the Web UI reflects the new tag immediately. */
  updateRaw(eventId: string, raw: unknown): EventRow | undefined {
    this.db
      .prepare(`UPDATE events SET raw_json = ? WHERE id = ?`)
      .run(JSON.stringify(raw), eventId);
    return this.get(eventId);
  }

  bindSdkInput(conversationId: string, eventId: string, sessionId: string, messageId: string): void {
    const input = sdkInputSchema.parse({ sessionId, messageId });
    this.db.transaction(() => {
      const row = this.get(eventId);
      const previous = this.getBySdkInput(conversationId, sessionId, messageId);
      if (!row || row.conversationId !== conversationId || row.kind !== 'message'
        || previous && previous.id !== eventId) throw new Error('SDK input does not belong to this original event.');
      const raw = JSON.parse(row.rawJson);
      const inputs = z.array(sdkInputSchema).parse(raw.sdkInputs ?? []);
      if (!inputs.some(item => item.sessionId === sessionId && item.messageId === messageId)) inputs.push(input);
      this.updateRaw(eventId, { ...raw, sdkInputs: inputs });
    })();
  }

  getBySdkInput(conversationId: string, sessionId: string, messageId: string): EventRow | undefined {
    const input = sdkInputSchema.parse({ sessionId, messageId });
    const rows = this.db.prepare(`SELECT DISTINCT e.id FROM events e, json_each(e.raw_json, '$.sdkInputs') i
      WHERE e.conversation_id = ? AND json_extract(i.value, '$.sessionId') = ?
      AND json_extract(i.value, '$.messageId') = ?`).all(conversationId, input.sessionId, input.messageId) as { id: string }[];
    if (rows.length > 1) throw new Error('SDK input has more than one original event.');
    const row = rows[0] ? this.get(rows[0].id) : undefined;
    if (row && row.kind !== 'message') throw new Error('SDK input does not refer to an original message.');
    return row;
  }

  peerSessionEvents(conversationId: string, sessionId: string, kind: 'input' | 'receipt'): EventRow[] {
    const path = kind === 'input' ? '$.peerInputDelivery.sessionId' : '$.peerReceipt.parentSessionId';
    const rows = this.db.prepare(`SELECT id FROM events WHERE conversation_id = ? AND kind = ?
      AND json_extract(raw_json, ?) = ? ORDER BY rowid`)
      .all(conversationId, kind === 'input' ? 'message' : 'peerReceipt', path, sessionId) as { id: string }[];
    return rows.map(row => this.get(row.id)!);
  }

  hasPersonalHandoffId(conversationId: string, handoffId: string): boolean {
    const row = this.db.prepare(`
      SELECT 1
        FROM events
       WHERE (
         conversation_id = ?
         OR json_extract(raw_json, '$.personalHandoff.personalConversationId') = ?
         OR (
           json_type(raw_json, '$.personalHandoff.personalConversationId') IS NULL
           AND instr(conversation_id, ? || ';messageid=') = 1
         )
       )
         AND upper(COALESCE(
           json_extract(raw_json, '$.personalHandoff.id'),
           json_extract(raw_json, '$.event.personalHandoffId'),
           ''
         )) = ?
       LIMIT 1
    `).get(conversationId, conversationId, conversationId, handoffId.toUpperCase());
    return !!row;
  }

  bindPersonalHandoffSession(
    eventId: string,
    handoff: Pick<
      PersonalHandoffRecord,
      'id' | 'sessionId' | 'sourceConversationId' | 'requestedByOwner'
      | 'requiresOwnerConfirmation' | 'task'
    >,
    recoveryToken: string,
  ): EventRow | undefined {
    const changed = this.db.prepare(`
      UPDATE events
         SET raw_json = json_remove(
           json_set(
             raw_json,
             '$.personalHandoff.id', ?,
             '$.personalHandoff.sessionId', ?,
             '$.personalHandoff.sourceConversationId', ?,
             '$.personalHandoff.requestedByOwner', json(?),
             '$.personalHandoff.requiresOwnerConfirmation', json(?),
             '$.personalHandoff.task', ?,
             '$.personalHandoff.status', 'active'
           ),
           '$.personalHandoff.recoveryToken',
           '$.personalHandoff.recoveryPid',
           '$.personalHandoff.recoveryClaimedAt'
         )
       WHERE id = ?
         AND json_extract(raw_json, '$.personalHandoff.recoveryToken') = ?
    `).run(
      handoff.id.toUpperCase(),
      handoff.sessionId,
      handoff.sourceConversationId,
      handoff.requestedByOwner ? 'true' : 'false',
      handoff.requiresOwnerConfirmation ? 'true' : 'false',
      handoff.task,
      eventId,
      recoveryToken,
    ).changes;
    if (changed !== 1) return undefined;
    this.syncPersonalHandoffThread(eventId);
    return this.get(eventId);
  }

  pendingPersonalHandoffs(): Array<PersonalHandoffRecord & {
    targetConversationId: string;
    threadConversationId: string;
  }> {
    const rows = this.db.prepare(`
      SELECT id AS eventId, conversation_id AS threadConversationId, raw_json AS rawJson
        FROM events
       WHERE json_extract(raw_json, '$.personalHandoff.status') IN ('pending', 'recovering')
       ORDER BY ts ASC, id ASC
    `).all() as Array<{ eventId: string; threadConversationId: string; rawJson: string }>;
    return rows.map((row) => {
      const handoff = JSON.parse(row.rawJson).personalHandoff as Omit<PersonalHandoffRecord, 'eventId'>;
      return {
        eventId: row.eventId,
        threadConversationId: row.threadConversationId,
        targetConversationId: handoff.personalConversationId ?? row.threadConversationId,
        ...handoff,
      };
    });
  }

  /** An undefined conversation selects one global page for the Console task board. */
  listPersonalHandoffs(
    conversationId: string | undefined,
    includeCompleted = false,
    limit = 6,
  ): Array<PersonalHandoffRecord & {
    targetConversationId: string;
    threadConversationId: string;
    createdAt: number;
  }> {
    const rows = this.db.prepare(`
      SELECT e.id AS eventId, e.conversation_id AS threadConversationId, e.ts AS createdAt,
             e.raw_json AS rawJson
        FROM events e
        JOIN threads t
          ON t.conversation_id = e.conversation_id
         AND t.root_message_id = e.id
         AND t.intent_id = 'personal-handoff:'
             || upper(json_extract(e.raw_json, '$.personalHandoff.id'))
       WHERE e.id IN (
         SELECT root_message_id FROM threads WHERE intent_id GLOB 'personal-handoff:*'
       )
         AND (
           ? IS NULL
           OR e.conversation_id = ?
           OR json_extract(e.raw_json, '$.personalHandoff.personalConversationId') = ?
         )
         AND json_type(e.raw_json, '$.personalHandoff.id') = 'text'
         AND json_type(e.raw_json, '$.personalHandoff.task') = 'text'
         AND json_type(e.raw_json, '$.personalHandoff.sourceConversationId') = 'text'
         AND json_extract(e.raw_json, '$.personalHandoff.status')
             IN ('pending', 'recovering', 'active', 'reporting', 'completed', 'failed')
         AND (
           ? = 1
           OR (
             COALESCE(json_extract(e.raw_json, '$.personalHandoff.status'), 'active') != 'completed'
             AND json_type(e.raw_json, '$.personalHandoff.archivedAt') IS NULL
           )
         )
       ORDER BY e.ts DESC, e.id DESC
       LIMIT ?
    `).all(
      conversationId ?? null,
      conversationId ?? null,
      conversationId ?? null,
      includeCompleted ? 1 : 0,
      Math.max(1, Math.min(conversationId === undefined ? 100 : 50, Math.trunc(limit))),
    ) as Array<{
      eventId: string;
      threadConversationId: string;
      createdAt: number;
      rawJson: string;
    }>;
    return rows.map((row) => {
      const handoff = JSON.parse(row.rawJson).personalHandoff as Omit<PersonalHandoffRecord, 'eventId'>;
      return {
        eventId: row.eventId,
        targetConversationId: handoff.personalConversationId ?? row.threadConversationId,
        threadConversationId: row.threadConversationId,
        createdAt: row.createdAt,
        ...handoff,
      };
    });
  }

  personalHandoffByEventId(
    eventId: string,
  ): (PersonalHandoffRecord & {
    targetConversationId: string;
    threadConversationId: string;
    createdAt: number;
  }) | undefined {
    const row = this.db.prepare(`
      SELECT e.id AS eventId, e.conversation_id AS threadConversationId, e.ts AS createdAt,
             e.raw_json AS rawJson
        FROM events e
        JOIN threads t
          ON t.conversation_id = e.conversation_id
         AND t.root_message_id = e.id
         AND t.intent_id = 'personal-handoff:'
             || upper(json_extract(e.raw_json, '$.personalHandoff.id'))
       WHERE e.id = ?
         AND json_type(e.raw_json, '$.personalHandoff.id') = 'text'
         AND json_type(e.raw_json, '$.personalHandoff.task') = 'text'
         AND json_type(e.raw_json, '$.personalHandoff.sourceConversationId') = 'text'
         AND json_extract(e.raw_json, '$.personalHandoff.status')
             IN ('pending', 'recovering', 'active', 'reporting', 'completed', 'failed')
    `).get(eventId) as {
      eventId: string;
      threadConversationId: string;
      createdAt: number;
      rawJson: string;
    } | undefined;
    if (!row) return undefined;
    const handoff = JSON.parse(row.rawJson).personalHandoff as Omit<PersonalHandoffRecord, 'eventId'>;
    return {
      eventId: row.eventId,
      targetConversationId: handoff.personalConversationId ?? row.threadConversationId,
      threadConversationId: row.threadConversationId,
      createdAt: row.createdAt,
      ...handoff,
    };
  }

  archivePersonalHandoff(eventId: string): boolean {
    return this.setPersonalHandoffArchived(eventId, true);
  }

  setPersonalHandoffArchived(eventId: string, archived: boolean): boolean {
    const changed = this.db.prepare(`
      UPDATE events
         SET raw_json = CASE
           WHEN ? = 1 THEN json_set(raw_json, '$.personalHandoff.archivedAt', ?)
           ELSE json_remove(raw_json, '$.personalHandoff.archivedAt')
         END
       WHERE id = ?
         AND json_type(raw_json, '$.personalHandoff.id') = 'text'
         AND (
           (? = 1 AND json_type(raw_json, '$.personalHandoff.archivedAt') IS NULL)
           OR (? = 0 AND json_type(raw_json, '$.personalHandoff.archivedAt') IS NOT NULL)
         )
    `).run(
      archived ? 1 : 0,
      Date.now(),
      eventId,
      archived ? 1 : 0,
      archived ? 1 : 0,
    ).changes === 1;
    if (changed) this.syncPersonalHandoffThread(eventId);
    return changed;
  }

  personalHandoffDeliveryRoute(threadConversationId: string): {
    personalConversationId: string;
    personalThreadConversationId?: string;
  } | undefined {
    const row = this.db.prepare(`
      SELECT json_extract(raw_json, '$.personalHandoff.personalConversationId') AS personalConversationId,
             json_extract(raw_json, '$.personalHandoff.personalThreadConversationId') AS personalThreadConversationId
        FROM events
       WHERE conversation_id = ?
         AND json_type(raw_json, '$.personalHandoff.id') = 'text'
       ORDER BY ts DESC, id DESC
       LIMIT 1
    `).get(threadConversationId) as {
      personalConversationId: string | null;
      personalThreadConversationId: string | null;
    } | undefined;
    const personalConversationId = row?.personalConversationId
      ?? /^(a:.+);messageid=\d+$/.exec(threadConversationId)?.[1];
    if (!personalConversationId) return undefined;
    const personalThreadConversationId = row?.personalThreadConversationId;
    return {
      personalConversationId,
      ...(personalThreadConversationId
        ? { personalThreadConversationId }
        : {}),
    };
  }

  findPersonalHandoffByTeamsThread(
    teamsThreadConversationId: string,
    personalConversationId?: string,
  ): {
    id: string;
    threadConversationId: string;
  } | undefined {
    const rootMessageId = /;messageid=(\d+)$/.exec(teamsThreadConversationId)?.[1] ?? '';
    return this.db.prepare(`
      SELECT upper(json_extract(raw_json, '$.personalHandoff.id')) AS id,
             conversation_id AS threadConversationId
        FROM events
       WHERE (
         json_extract(raw_json, '$.personalHandoff.personalThreadConversationId') = ?
         OR (
           json_type(raw_json, '$.personalHandoff.personalThreadConversationId') IS NULL
           AND ? != ''
           AND ? != ''
           AND conversation_id = ? || ';messageid=' || ?
         )
       )
         AND json_type(raw_json, '$.personalHandoff.id') = 'text'
       ORDER BY ts DESC, id DESC
       LIMIT 1
    `).get(
      teamsThreadConversationId,
      rootMessageId,
      personalConversationId ?? '',
      personalConversationId ?? '',
      rootMessageId,
    ) as {
      id: string;
      threadConversationId: string;
    } | undefined;
  }

  listPersonalHandoffTurns(
    conversationId: string,
    handoffId: string,
    limit = 100,
  ): EventRow[] {
    return this.db.prepare(`
      SELECT id, conversation_id as conversationId, ts, source,
             actor_kind as actorKind, actor_id as actorId, actor_name as actorName,
             kind, text, reply_to_event_id as replyToEventId,
             thread_root_id as threadRootId, raw_json as rawJson,
             fed_to_model as fedToModel, delivery_status as deliveryStatus
        FROM events
       WHERE conversation_id = ?
         AND upper(COALESCE(json_extract(raw_json, '$.event.personalHandoffId'), '')) = ?
       ORDER BY ts ASC, id ASC
       LIMIT ?
    `).all(
      conversationId,
      handoffId.toUpperCase(),
      Math.max(1, Math.min(500, Math.trunc(limit))),
    ) as EventRow[];
  }

  claimPersonalHandoffRecovery(
    eventId: string,
    token: string,
    pid: number,
    expectedToken?: string,
  ): boolean {
    const changed = this.db.prepare(`
      UPDATE events
         SET raw_json = json_set(
           raw_json,
           '$.personalHandoff.status', 'recovering',
           '$.personalHandoff.recoveryToken', ?,
           '$.personalHandoff.recoveryPid', ?,
           '$.personalHandoff.recoveryClaimedAt', ?
         )
       WHERE id = ?
         AND (
           json_extract(raw_json, '$.personalHandoff.status') = 'pending'
           OR (
             json_extract(raw_json, '$.personalHandoff.status') = 'recovering'
             AND json_extract(raw_json, '$.personalHandoff.recoveryToken') = ?
           )
         )
    `).run(token, pid, Date.now(), eventId, expectedToken ?? '').changes === 1;
    if (changed) this.syncPersonalHandoffThread(eventId);
    return changed;
  }

  releasePersonalHandoffRecovery(eventId: string, token: string): boolean {
    const changed = this.db.prepare(`
      UPDATE events
         SET raw_json = json_remove(
           json_set(raw_json, '$.personalHandoff.status', 'pending'),
           '$.personalHandoff.recoveryToken',
           '$.personalHandoff.recoveryPid',
           '$.personalHandoff.recoveryClaimedAt'
         )
       WHERE id = ?
         AND json_extract(raw_json, '$.personalHandoff.status') = 'recovering'
         AND json_extract(raw_json, '$.personalHandoff.recoveryToken') = ?
    `).run(eventId, token).changes === 1;
    if (changed) this.syncPersonalHandoffThread(eventId);
    return changed;
  }

  markPersonalHandoffFreshSessionStarted(
    eventId: string,
    recoveryToken: string,
  ): EventRow | undefined {
    const changed = this.db.prepare(`
      UPDATE events
         SET raw_json = json_set(
           raw_json,
           '$.personalHandoff.freshSessionStarted',
           json('true')
         )
       WHERE id = ?
         AND json_extract(raw_json, '$.personalHandoff.status') = 'recovering'
         AND json_extract(raw_json, '$.personalHandoff.recoveryToken') = ?
         AND json_extract(raw_json, '$.personalHandoff.freshSessionRequested') = 1
    `).run(eventId, recoveryToken).changes;
    return changed === 1 ? this.get(eventId) : undefined;
  }

  failPersonalHandoff(eventId: string, reason: string, recoveryToken?: string): boolean {
    const changed = this.db.prepare(`
      UPDATE events
         SET raw_json = json_set(
           raw_json,
           '$.personalHandoff.status', 'failed',
           '$.personalHandoff.failureReason', ?,
           '$.personalHandoff.failedAt', ?
         )
       WHERE id = ?
         AND json_extract(raw_json, '$.personalHandoff.status') IN ('pending', 'recovering')
         AND (
           ? IS NULL
           OR json_extract(raw_json, '$.personalHandoff.recoveryToken') = ?
         )
    `).run(
      reason,
      Date.now(),
      eventId,
      recoveryToken ?? null,
      recoveryToken ?? null,
    ).changes === 1;
    if (changed) this.syncPersonalHandoffThread(eventId);
    return changed;
  }

  bindPersonalHandoffSourceMessage(
    eventId: string,
    sourceMessageId: string,
    recoveryToken?: string,
  ): EventRow | undefined {
    const changed = this.db.prepare(`
      UPDATE events
         SET raw_json = json_set(raw_json, '$.personalHandoff.sourceMessageId', ?)
       WHERE id = ?
         AND COALESCE(json_extract(raw_json, '$.personalHandoff.id'), '') != ''
         AND (
           ? IS NULL
           OR json_extract(raw_json, '$.personalHandoff.recoveryToken') = ?
         )
    `).run(sourceMessageId, eventId, recoveryToken ?? null, recoveryToken ?? null).changes;
    return changed === 1 ? this.get(eventId) : undefined;
  }

  findPersonalHandoffBySession(
    conversationId: string,
    sessionId: string,
  ): PersonalHandoffRecord | undefined {
    const row = this.db.prepare(`
      SELECT id AS eventId, raw_json AS rawJson
        FROM events
       WHERE conversation_id = ?
         AND json_extract(raw_json, '$.personalHandoff.sessionId') = ?
         AND COALESCE(json_extract(raw_json, '$.personalHandoff.sourceConversationId'), '') != ''
       ORDER BY ts DESC, id DESC
       LIMIT 1
    `).get(conversationId, sessionId) as { eventId: string; rawJson: string } | undefined;
    if (!row) return undefined;
    const handoff = JSON.parse(row.rawJson).personalHandoff as Omit<PersonalHandoffRecord, 'eventId'>;
    return { eventId: row.eventId, ...handoff };
  }

  findPersonalHandoffById(
    conversationId: string,
    handoffId: string,
  ): PersonalHandoffRecord | undefined {
    const row = this.db.prepare(`
      SELECT id AS eventId, raw_json AS rawJson
        FROM events
       WHERE (
         conversation_id = ?
         OR json_extract(raw_json, '$.personalHandoff.personalConversationId') = ?
         OR (
           json_type(raw_json, '$.personalHandoff.personalConversationId') IS NULL
           AND instr(conversation_id, ? || ';messageid=') = 1
         )
       )
         AND upper(COALESCE(json_extract(raw_json, '$.personalHandoff.id'), '')) = ?
       ORDER BY ts DESC, id DESC
       LIMIT 1
    `).get(conversationId, conversationId, conversationId, handoffId.toUpperCase()) as
      { eventId: string; rawJson: string } | undefined;
    if (!row) return undefined;
    const handoff = JSON.parse(row.rawJson).personalHandoff as Omit<PersonalHandoffRecord, 'eventId'>;
    return { eventId: row.eventId, ...handoff };
  }

  claimPersonalHandoffReport(
    eventId: string,
    sourceReport: string,
    revision: boolean,
  ): boolean {
    const changed = this.db.prepare(`
      UPDATE events
         SET raw_json = json_set(
           raw_json,
           '$.personalHandoff.status', 'reporting',
           '$.personalHandoff.pendingSourceReport', ?,
           '$.personalHandoff.reportingRevision', json(?),
           '$.personalHandoff.reportingAt', ?
         )
       WHERE id = ?
         AND COALESCE(json_extract(raw_json, '$.personalHandoff.status'), 'active') = ?
    `).run(
      sourceReport,
      revision ? 'true' : 'false',
      Date.now(),
      eventId,
      revision ? 'completed' : 'active',
    ).changes === 1;
    if (changed) this.syncPersonalHandoffThread(eventId);
    return changed;
  }

  releasePersonalHandoffReport(
    eventId: string,
    sourceReport: string,
    revision: boolean,
  ): boolean {
    const changed = this.db.prepare(`
      UPDATE events
         SET raw_json = json_remove(
           json_set(raw_json, '$.personalHandoff.status', ?),
           '$.personalHandoff.pendingSourceReport',
           '$.personalHandoff.reportingRevision',
           '$.personalHandoff.reportingAt'
         )
       WHERE id = ?
         AND json_extract(raw_json, '$.personalHandoff.status') = 'reporting'
         AND json_extract(raw_json, '$.personalHandoff.pendingSourceReport') = ?
    `).run(revision ? 'completed' : 'active', eventId, sourceReport).changes === 1;
    if (changed) this.syncPersonalHandoffThread(eventId);
    return changed;
  }

  finishPersonalHandoffReport(
    eventId: string,
    sourceReport: string,
    revision: boolean,
  ): boolean {
    const timestampField = revision ? '$.personalHandoff.revisedAt' : '$.personalHandoff.completedAt';
    const changed = this.db.prepare(`
      UPDATE events
         SET raw_json = json_remove(
           json_set(
             raw_json,
             '$.personalHandoff.status', 'completed',
             '$.personalHandoff.sourceReport', ?,
             '${timestampField}', ?
           ),
           '$.personalHandoff.pendingSourceReport',
           '$.personalHandoff.reportingRevision',
           '$.personalHandoff.reportingAt'
         )
       WHERE id = ?
         AND json_extract(raw_json, '$.personalHandoff.status') = 'reporting'
         AND json_extract(raw_json, '$.personalHandoff.pendingSourceReport') = ?
         AND json_extract(raw_json, '$.personalHandoff.reportingRevision') = ?
    `).run(
      sourceReport,
      Date.now(),
      eventId,
      sourceReport,
      revision ? 1 : 0,
    ).changes === 1;
    if (changed) this.syncPersonalHandoffThread(eventId);
    return changed;
  }

  findPersonalHandoffSession(
    conversationId: string,
    handoffId: string,
  ): { eventId: string; sessionId: string; threadConversationId: string } | undefined {
    return this.db.prepare(`
      SELECT id AS eventId,
             json_extract(raw_json, '$.personalHandoff.sessionId') AS sessionId,
             conversation_id AS threadConversationId
        FROM events
       WHERE (
         conversation_id = ?
         OR json_extract(raw_json, '$.personalHandoff.personalConversationId') = ?
         OR (
           json_type(raw_json, '$.personalHandoff.personalConversationId') IS NULL
           AND instr(conversation_id, ? || ';messageid=') = 1
         )
       )
         AND upper(COALESCE(
           json_extract(raw_json, '$.personalHandoff.id'),
           json_extract(raw_json, '$.event.personalHandoffId'),
           ''
         )) = ?
         AND COALESCE(json_extract(raw_json, '$.personalHandoff.sessionId'), '') != ''
       ORDER BY ts DESC, id DESC
       LIMIT 1
    `).get(conversationId, conversationId, conversationId, handoffId.toUpperCase()) as
      { eventId: string; sessionId: string; threadConversationId: string } | undefined;
  }

  get(id: string): EventRow | undefined {
    return this.db
      .prepare(
        `SELECT id, conversation_id as conversationId, ts, source,
                actor_kind as actorKind, actor_id as actorId, actor_name as actorName,
                kind, text, reply_to_event_id as replyToEventId,
                thread_root_id as threadRootId, raw_json as rawJson,
                fed_to_model as fedToModel,
                delivery_status as deliveryStatus
           FROM events WHERE id = ?`,
      )
      .get(id) as EventRow | undefined;
  }

  countByConversation(conversationId: string): number {
    const row = this.db
      .prepare(`SELECT COUNT(*) as n FROM events WHERE conversation_id = ?`)
      .get(conversationId) as { n: number };
    return row.n;
  }

  /** Count real inbound Teams user messages (excludes system, schedule, bot, and local web-ui events). */
  countInboundTeamsUserMessages(conversationId: string): number {
    const row = this.db
      .prepare(`
        SELECT COUNT(*) as n FROM events
         WHERE conversation_id = ?
           AND source = 'user'
           AND actor_kind = 'user'
           AND kind = 'message'
           AND (raw_json IS NULL OR NOT json_valid(raw_json)
                OR COALESCE(json_extract(raw_json, '$.event.provenanceSource'), 'teams') = 'teams')
      `)
      .get(conversationId) as { n: number };
    return row.n;
  }

  /** Keep the address and text from the same recorded Teams message, never a local model event. */
  latestTeamsMessage(conversationId: string): { messageId: string; occurredAt: number; text: string | null } | null {
    const row = this.db.prepare(`
      SELECT messageId, occurredAt, text FROM (
        SELECT id AS messageId, ts AS occurredAt, text FROM events
         WHERE conversation_id = ? AND source = 'user' AND actor_kind = 'user' AND kind = 'message'
        UNION ALL
        SELECT message_id AS messageId, sent_at AS occurredAt, text FROM bot_messages
         WHERE conversation_id = ?
      )
      WHERE length(messageId) BETWEEN 1 AND 128 AND messageId NOT GLOB '*[^0-9]*'
      ORDER BY occurredAt DESC, messageId DESC
      LIMIT 1
    `).get(conversationId, conversationId) as { messageId: string; occurredAt: number; text: string | null } | undefined;
    return row ?? null;
  }

  latestPersonalHandoffTeamsMessage(task: Pick<PersonalHandoffRecord, 'personalThreadConversationId'> & {
    threadConversationId: string;
  }): ReturnType<EventsRepo['latestTeamsMessage']> {
    if (!isPersonalTaskConversationId(task.threadConversationId)) {
      const root = /;messageid=(\d+)$/.exec(task.personalThreadConversationId ?? '')?.[1];
      // A shared legacy session cannot prove which task owns its latest reply.
      if (!root || !task.threadConversationId.endsWith(`;messageid=${root}`)) return null;
    }
    return this.latestTeamsMessage(task.threadConversationId);
  }

  latestMessages(conversationIds: string[]): Array<{
    conversationId: string;
    ts: number;
    actorKind: EventRow['actorKind'];
    actorName: string | null;
    text: string | null;
  }> {
    if (conversationIds.length === 0) return [];
    const placeholders = conversationIds.map(() => '?').join(', ');
    return this.db.prepare(
      `SELECT conversationId, ts, actorKind, actorName, text
         FROM (
           SELECT conversation_id as conversationId, ts,
                  CASE
                    WHEN source = 'bot' THEN 'bot'
                    WHEN source = 'user' THEN 'user'
                    ELSE actor_kind
                  END as actorKind,
                  actor_name as actorName, text,
                  ROW_NUMBER() OVER (
                    PARTITION BY conversation_id
                    ORDER BY ${MESSAGE_PREVIEW_ORDER}
                  ) as rn
             FROM events
            WHERE conversation_id IN (${placeholders})
              AND ${MESSAGE_PREVIEW_WHERE}
         )
        WHERE rn = 1`,
    ).all(...conversationIds) as Array<{
      conversationId: string;
      ts: number;
      actorKind: EventRow['actorKind'];
      actorName: string | null;
      text: string | null;
    }>;
  }

  recent(conversationId: string, limit = 50, options: {
    before?: import('./message-cursor.js').MessageCursor; messageHistory?: boolean;
  } = {}): EventRow[] {
    return this.db
      .prepare(
        `SELECT id, conversation_id as conversationId, ts, source,
                actor_kind as actorKind, actor_id as actorId, actor_name as actorName,
                kind, text, reply_to_event_id as replyToEventId,
                thread_root_id as threadRootId, raw_json as rawJson,
                fed_to_model as fedToModel,
                delivery_status as deliveryStatus
           FROM events
          WHERE conversation_id = ?
          ${options.messageHistory ? `AND NOT (kind = 'botPosted' AND COALESCE(json_extract(raw_json, '$.notificationFor'), '') != '')
            AND NOT EXISTS (SELECT 1 FROM bot_message_deliveries WHERE id = events.id)` : ''}
          ${options.before ? 'AND (ts, id) < (?, ?)' : ''}
          ORDER BY ts DESC${options.messageHistory || options.before ? ', id DESC' : ''}
          LIMIT ?`,
      )
      .all(conversationId, ...(options.before ? [options.before.ts, options.before.id] : []), limit) as EventRow[];
  }

  /** Legacy rows without admission evidence prevent selecting a later request as the first. */
  firstRequests(): FirstRequest[] {
    return this.db.prepare(`
      SELECT conversationId, ts, source, actorKind, actorId, admissionKnown FROM (
        SELECT conversation_id AS conversationId, ts, source,
               actor_kind AS actorKind, actor_id AS actorId, rowid AS admissionOrder,
               (delivery_status IS NOT NULL) AS admissionKnown,
               ROW_NUMBER() OVER (PARTITION BY conversation_id ORDER BY rowid) AS position
          FROM events WHERE kind = 'message' AND (
            delivery_status IS NOT NULL OR (
              COALESCE(json_extract(raw_json, '$.observed'), 0) != 1
              AND COALESCE(json_extract(raw_json, '$.event.observeOnly'), 0) != 1
              AND COALESCE(json_extract(raw_json, '$.externalEvent.mode'),
                           json_extract(raw_json, '$.event.externalEvent.mode'), '') != 'context'
            )
          )
      ) WHERE position = 1 ORDER BY admissionOrder
    `).all() as FirstRequest[];
  }

  /**
   * Channel/group messages recorded while the bot was NOT addressed (observed
   * but `fed_to_model = 0`), oldest→newest, capped at `limit` most-recent rows.
   * Returned with the total pending count so a caller can note "(N older
   * omitted)". Used by the orchestrator to flush a thread's un-seen backlog into
   * the model on the next @mention. See migration v25.
   */
  listUndelivered(conversationId: string, limit = 50): { rows: EventRow[]; total: number } {
    // Match JavaScript trim() before counting and limiting; SQLite trims only spaces by default.
    const whitespace = ' \t\n\v\f\r\u00a0\u1680\u2000\u2001\u2002\u2003\u2004\u2005\u2006\u2007\u2008\u2009\u200a\u2028\u2029\u202f\u205f\u3000\ufeff';
    const filter = `conversation_id = ? AND fed_to_model = 0 AND kind = 'message'
      AND TRIM(text, ?) != ''
      AND (delivery_status IS NULL OR delivery_status != 'canceled')`;
    const total = (
      this.db
        .prepare(`SELECT COUNT(*) as n FROM events WHERE ${filter}`)
        .get(conversationId, whitespace) as { n: number }
    ).n;
    const rows = (
      this.db
        .prepare(
          `SELECT id, conversation_id as conversationId, ts, source,
                  actor_kind as actorKind, actor_id as actorId, actor_name as actorName,
                  kind, text, reply_to_event_id as replyToEventId,
                  thread_root_id as threadRootId, raw_json as rawJson,
                  fed_to_model as fedToModel,
                  delivery_status as deliveryStatus
             FROM events
            WHERE ${filter}
            ORDER BY ts DESC
            LIMIT ?`,
        )
        .all(conversationId, whitespace, limit) as EventRow[]
    ).reverse();
    return { rows, total };
  }

  /** Mark specific event rows as fed to the model (idempotent, id-scoped so a
   *  concurrent inbound that arrived AFTER the backlog snapshot is NOT silently
   *  flipped). Returns the number of rows actually transitioned 0→1. */
  markDelivered(ids: string[]): number {
    if (ids.length === 0) return 0;
    const placeholders = ids.map(() => '?').join(',');
    const r = this.db
      .prepare(`UPDATE events SET fed_to_model = 1 WHERE id IN (${placeholders}) AND fed_to_model = 0`)
      .run(...ids);
    return r.changes;
  }

  markDeliveredStatus(ids: string[]): number {
    if (ids.length === 0) return 0;
    const placeholders = ids.map(() => '?').join(',');
    return this.db
      .prepare(
        `UPDATE events SET delivery_status = 'delivered'
          WHERE id IN (${placeholders}) AND delivery_status = 'received'`,
      )
      .run(...ids).changes;
  }

  markAnswered(ids: string[]): number {
    if (ids.length === 0) return 0;
    const placeholders = ids.map(() => '?').join(',');
    return this.db
      .prepare(
        `UPDATE events SET delivery_status = 'answered'
          WHERE id IN (${placeholders})
            AND delivery_status IN ('received', 'delivered')`,
      )
      .run(...ids).changes;
  }

  markFailed(ids: string[]): number {
    if (ids.length === 0) return 0;
    const placeholders = ids.map(() => '?').join(',');
    return this.db
      .prepare(
        `UPDATE events SET delivery_status = 'failed'
          WHERE id IN (${placeholders})
            AND delivery_status IN ('received', 'delivered')`,
      )
      .run(...ids).changes;
  }

  /** Exact-id cancellation also retires pre-v40 NULL rows found in the durable
   * pending_events index on first boot after upgrade. */
  markCanceled(ids: string[]): number {
    if (ids.length === 0) return 0;
    const placeholders = ids.map(() => '?').join(',');
    return this.db
      .prepare(
        `UPDATE events SET delivery_status = 'canceled'
          WHERE id IN (${placeholders})
            AND (delivery_status IS NULL OR delivery_status IN ('received', 'delivered'))`,
      )
      .run(...ids).changes;
  }

  cancelPending(conversationId: string): string[] {
    const rows = this.db
      .prepare(
        `SELECT id FROM events
          WHERE conversation_id = ?
            AND delivery_status IN ('received', 'delivered')`,
      )
      .all(conversationId) as Array<{ id: string }>;
    const ids = rows.map((row) => row.id);
    if (ids.length > 0) this.markCanceled(ids);
    return ids;
  }

  /** Retire an unadmitted queued input that was superseded by a newer successor,
   *  leaving a durable redundant receipt in `raw_json` without touching active/delivered rows. */
  markSuperseded(
    eventId: string,
    receipt: {
      scheduleId: string;
      supersededByEventId: string;
      supersededAt?: number;
      reason?: string;
    },
  ): boolean {
    return this.db.transaction(() => {
      const row = this.db
        .prepare(`SELECT raw_json as rawJson, delivery_status as deliveryStatus FROM events WHERE id = ?`)
        .get(eventId) as { rawJson: string; deliveryStatus: DeliveryStatus | null } | undefined;
      if (!row || row.deliveryStatus !== 'received') return false;
      const raw = JSON.parse(row.rawJson) as Record<string, unknown>;
      const updatedRaw = {
        ...raw,
        coalesced: {
          status: 'superseded',
          reason: receipt.reason ?? 'schedule_latest_successor',
          scheduleId: receipt.scheduleId,
          supersededByEventId: receipt.supersededByEventId,
          supersededAt: receipt.supersededAt ?? Date.now(),
        },
      };
      return this.db
        .prepare(
          `UPDATE events
              SET delivery_status = 'canceled',
                  raw_json = ?
            WHERE id = ? AND delivery_status = 'received'`,
        )
        .run(JSON.stringify(updatedRaw), eventId).changes === 1;
    })();
  }

  cancelAllPending(exceptIds: string[] = []): number {
    if (exceptIds.length === 0) {
      return this.db
        .prepare(
          `UPDATE events SET delivery_status = 'canceled'
            WHERE delivery_status IN ('received', 'delivered')`,
        )
        .run().changes;
    }
    const placeholders = exceptIds.map(() => '?').join(',');
    return this.db
      .prepare(
        `UPDATE events SET delivery_status = 'canceled'
          WHERE delivery_status IN ('received', 'delivered')
            AND id NOT IN (${placeholders})`,
      )
      .run(...exceptIds).changes;
  }

  pendingQueue(conversationId: string): EventRow[] {
    return this.db
      .prepare(
        `SELECT id, conversation_id as conversationId, ts, source,
                actor_kind as actorKind, actor_id as actorId, actor_name as actorName,
                kind, text, reply_to_event_id as replyToEventId,
                thread_root_id as threadRootId, raw_json as rawJson,
                fed_to_model as fedToModel,
                delivery_status as deliveryStatus
           FROM events
          WHERE conversation_id = ?
            AND delivery_status IN ('received', 'delivered')
          ORDER BY ts ASC`,
      )
      .all(conversationId) as EventRow[];
  }

  pendingQueueDepth(conversationId: string): number {
    return (
      this.db
        .prepare(
          `SELECT COUNT(*) as count FROM events
            WHERE conversation_id = ?
              AND delivery_status IN ('received', 'delivered')`,
        )
        .get(conversationId) as { count: number }
    ).count;
  }

  /** Events for one UTC calendar day (key = "YYYY-MM-DD"). Returned in
   *  chronological order. Used by the conversation detail page's "go back
   *  to any date" view — the day key bound is computed in UTC so the same
   *  string always denotes the same window regardless of viewer time zone. */
  byDay(conversationId: string, day: string): EventRow[] {
    const range = utcDayRangeMs(day);
    if (!range) return [];
    return this.db
      .prepare(
        `SELECT id, conversation_id as conversationId, ts, source,
                actor_kind as actorKind, actor_id as actorId, actor_name as actorName,
                kind, text, reply_to_event_id as replyToEventId,
                thread_root_id as threadRootId, raw_json as rawJson,
                fed_to_model as fedToModel,
                delivery_status as deliveryStatus
           FROM events
          WHERE conversation_id = ? AND ts >= ? AND ts < ?
          ORDER BY ts ASC`,
      )
      .all(conversationId, range.startMs, range.endMs) as EventRow[];
  }

  /** Events belonging to one durable schedule occurrence, oldest first.
   *  The triggering inbound stores the key under `raw.event.occurrenceId`;
   *  bot-authored rows store it at `raw.occurrenceId`. The recursive arm also
   *  keeps delivery failures and other reply-linked audit rows with the send
   *  they describe. Old binaries did not stamp bot output; for those rows only,
   *  include bot/audit output until the next inbound turn. */
  byOccurrence(conversationId: string, occurrenceId: string): EventRow[] {
    const rows = this.db
      .prepare(
        `WITH RECURSIVE occurrence_events(id) AS (
           SELECT id
             FROM events
            WHERE conversation_id = ?
              AND (
                json_extract(raw_json, '$.event.occurrenceId') = ?
                OR json_extract(raw_json, '$.occurrenceId') = ?
              )
           UNION
           SELECT child.id
             FROM events child
             JOIN occurrence_events parent ON child.reply_to_event_id = parent.id
            WHERE child.conversation_id = ?
         )
         SELECT id, conversation_id as conversationId, ts, source,
                actor_kind as actorKind, actor_id as actorId, actor_name as actorName,
                kind, text, reply_to_event_id as replyToEventId,
                thread_root_id as threadRootId, raw_json as rawJson,
                fed_to_model as fedToModel,
                delivery_status as deliveryStatus
           FROM events
          WHERE id IN (SELECT id FROM occurrence_events)
          ORDER BY ts ASC`,
      )
      .all(conversationId, occurrenceId, occurrenceId, conversationId) as EventRow[];
    if (rows.some((row) => row.actorKind === 'bot')) return rows;

    const originTs = rows.reduce((min, row) => Math.min(min, row.ts), Number.POSITIVE_INFINITY);
    if (!Number.isFinite(originTs)) return rows;
    const nextInbound = this.db
      .prepare(
        `SELECT MIN(ts) as ts
           FROM events
          WHERE conversation_id = ?
            AND ts > ?
            AND actor_kind != 'bot'
            AND kind IN ('message', 'mention', 'cardAction', 'scheduled')`,
      )
      .get(conversationId, originTs) as { ts: number | null };
    const legacyRows = this.db
      .prepare(
        `SELECT id, conversation_id as conversationId, ts, source,
                actor_kind as actorKind, actor_id as actorId, actor_name as actorName,
                kind, text, reply_to_event_id as replyToEventId,
                thread_root_id as threadRootId, raw_json as rawJson,
                fed_to_model as fedToModel,
                delivery_status as deliveryStatus
           FROM events
          WHERE conversation_id = ?
            AND ts > ?
            AND (? IS NULL OR ts < ?)
            AND kind IN ('botFiltered', 'botPosted', 'botPostFailed')
          ORDER BY ts ASC`,
      )
      .all(conversationId, originTs, nextInbound.ts, nextInbound.ts) as EventRow[];
    const merged = new Map(rows.map((row) => [row.id, row]));
    for (const row of legacyRows) merged.set(row.id, row);
    return [...merged.values()].sort((a, b) => a.ts - b.ts);
  }

  /** Calendar days (UTC) that have at least one event for the conversation,
   *  newest day first, with per-day event count. Cheap range scan — uses
   *  the same SQLite datetime trick we use elsewhere: format ts/1000 as a
   *  date string and group on it. No schema change required. */
  daysWithEvents(conversationId: string): Array<{ day: string; count: number }> {
    return this.db
      .prepare(
        `SELECT strftime('%Y-%m-%d', ts / 1000, 'unixepoch') as day,
                COUNT(*) as count
           FROM events
          WHERE conversation_id = ?
          GROUP BY day
          ORDER BY day DESC`,
      )
      .all(conversationId) as Array<{ day: string; count: number }>;
  }

  /** Most recent user actor in a conversation, with non-null id. Used to
   *  populate Bot Framework's ref.user when sending replies — Teams 1:1
   *  outbound needs Activity.Recipient and we always have it from inbound. */
  lastUserActor(conversationId: string): { id: string; name: string | null } | null {
    const row = this.db
      .prepare(
        `SELECT actor_id as id, actor_name as name
           FROM events
          WHERE conversation_id = ?
            AND actor_kind = 'user'
            AND actor_id IS NOT NULL
          ORDER BY ts DESC
          LIMIT 1`,
      )
      .get(conversationId) as { id: string; name: string | null } | undefined;
    return row ?? null;
  }
}

/** Parse a "YYYY-MM-DD" UTC day key into [startMs, endMs). Returns null
 *  for malformed input so callers degrade to an empty result. */
function utcDayRangeMs(day: string): { startMs: number; endMs: number } | null {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(day);
  if (!m) return null;
  const year = Number(m[1]);
  const month = Number(m[2]);
  const date = Number(m[3]);
  const startMs = Date.UTC(year, month - 1, date);
  if (!Number.isFinite(startMs)) return null;
  return { startMs, endMs: startMs + 24 * 60 * 60 * 1000 };
}
