// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Local bot progression engine: XP settlement, daily UTC caps, infinite level curve,
// base-4 QQ-style icons, 8-tier competitive rank, and one-time silent historical backfill.
//
// Privacy contract: `bot_xp_events` stays strictly local in SQLite. Public/runtime
// snapshots expose only compact aggregate level/rank/XP progress — never actors,
// spaces, conversations, or messages.

import type { Database } from 'better-sqlite3';
import { isPersonalChatScopeId, isPersonalTaskConversationId } from './conversations.js';
import { isTestChatConversationId } from './test-chats.js';

export const PROGRESSION_BACKFILL_VERSION = 1;
export const XP_PER_USER_TURN = 1;
export const XP_PER_PEER_TURN = 2;
export const DAILY_USER_XP_CAP = 10;
export const DAILY_PEER_XP_CAP = 6;
export const DAILY_BOT_XP_CAP = 25;

export type ProgressionSpace = 'personal' | 'groupChat' | 'channel' | 'peer';

export type BotRank =
  | 'Bronze'
  | 'Silver'
  | 'Gold'
  | 'Platinum'
  | 'Diamond'
  | 'Master'
  | 'Grandmaster'
  | 'Challenger';

export interface BotProgressionSnapshot {
  totalXp: number;
  level: number;
  icons: string;
  rank: BotRank;
  xpInLevel: number;
  xpForNextLevel: number;
  todayXp: number;
  dailyCap: number;
  updatedAt: number;
}

export interface XpTurnCandidate {
  eventId: string;
  ts: number;
  space: ProgressionSpace;
  actorKey: string;
  baseXp: number;
  actorCap: number;
}

export interface InboundEventLike {
  id: string;
  conversationId: string;
  ts: number;
  source: string;
  actorKind: string;
  actorId: string | null;
  kind: string;
  rawJson: string;
}

export interface BotProgressionState {
  baseXp: number;
  lastCelebratedLevel: number;
  backfillVersion: number;
  updatedAt: number;
}

export interface RecordTurnResult {
  awardedXp: number;
  previousLevel: number;
  snapshot: BotProgressionSnapshot;
}

export interface BackfillResult {
  ran: boolean;
  processedTurns: number;
  awardedXp: number;
  snapshot: BotProgressionSnapshot;
}

export function utcDayKey(ts: number): string {
  const safeTs = Number.isFinite(ts) ? ts : 0;
  return new Date(safeTs).toISOString().slice(0, 10);
}

/** XP required to advance from `level` to `level + 1`: min((N + 1) * 10, 100). */
export function xpForNextLevel(level: number): number {
  const n = Math.max(0, Math.floor(level));
  return Math.min((n + 1) * 10, 100);
}

export function levelFromTotalXp(totalXp: number): {
  level: number;
  xpInLevel: number;
  xpForNextLevel: number;
} {
  let remaining = Number.isFinite(totalXp) && totalXp > 0 ? Math.floor(totalXp) : 0;
  let level = 0;
  while (level < 10) {
    const needed = xpForNextLevel(level);
    if (remaining < needed) break;
    remaining -= needed;
    level++;
  }
  if (level === 10 && remaining >= 100) {
    const extra = Math.floor(remaining / 100);
    level += extra;
    remaining -= extra * 100;
  }
  return { level, xpInLevel: remaining, xpForNextLevel: xpForNextLevel(level) };
}

/** QQ-style base-4 icons: ⭐=1, 🌙=4, ☀️=16, 👑=64; >3 crowns collapse to `👑×N`. */
export function formatLevelIcons(level: number): string {
  const n = Number.isFinite(level) && level > 0 ? Math.floor(level) : 0;
  if (n === 0) return '';
  const crowns = Math.floor(n / 64);
  const suns = Math.floor((n % 64) / 16);
  const moons = Math.floor((n % 16) / 4);
  const stars = n % 4;
  const tail = '☀️'.repeat(suns) + '🌙'.repeat(moons) + '⭐'.repeat(stars);
  if (crowns > 3) {
    return tail ? `👑×${crowns} ${tail}` : `👑×${crowns}`;
  }
  return '👑'.repeat(crowns) + tail;
}

/** Pure 8-tier English competitive rank mapping derived strictly from level. */
export function rankForLevel(level: number): BotRank {
  const n = Number.isFinite(level) && level > 0 ? Math.floor(level) : 0;
  if (n < 4) return 'Bronze';
  if (n < 8) return 'Silver';
  if (n < 16) return 'Gold';
  if (n < 32) return 'Platinum';
  if (n < 48) return 'Diamond';
  if (n < 64) return 'Master';
  if (n < 128) return 'Grandmaster';
  return 'Challenger';
}

/** Major celebration milestones: Lv.1 (first ⭐), new 🌙 (multiples of 4), new ☀️ (16), new 👑 (64). */
export function isMajorMilestone(level: number): boolean {
  const n = Math.floor(level);
  return n === 1 || (n >= 4 && n % 4 === 0);
}

export function highestMajorMilestone(level: number): number {
  const n = Math.max(0, Math.floor(level));
  if (n === 0) return 0;
  if (n < 4) return 1;
  return Math.floor(n / 4) * 4;
}

export function classifyInboundEventForXp(
  event: InboundEventLike,
  convKind: string | null | undefined,
  selfBotAppId?: string | null,
): XpTurnCandidate | null {
  if (!event || event.kind !== 'message' || !event.id || !event.conversationId) return null;
  if (
    isPersonalTaskConversationId(event.conversationId)
    || isTestChatConversationId(event.conversationId)
    || isPersonalChatScopeId(event.conversationId)
  ) {
    return null;
  }

  let raw: Record<string, unknown> | null = null;
  try {
    const parsed = JSON.parse(event.rawJson);
    if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
      raw = parsed as Record<string, unknown>;
    }
  } catch {
    return null;
  }
  if (!raw) return null;

  const rawProvenance = raw.provenance && typeof raw.provenance === 'object'
    ? (raw.provenance as Record<string, unknown>)
    : null;
  const rawEvent = raw.event && typeof raw.event === 'object'
    ? (raw.event as Record<string, unknown>)
    : null;
  const provenanceSource = typeof rawProvenance?.source === 'string'
    ? rawProvenance.source
    : typeof rawEvent?.provenanceSource === 'string'
      ? rawEvent.provenanceSource
      : null;

  if (provenanceSource === 'teams' && event.actorKind === 'user' && event.source === 'user') {
    if (convKind !== 'personal' && convKind !== 'groupChat' && convKind !== 'channel') {
      return null;
    }
    const actorRaw = (event.actorId ?? (typeof rawEvent?.actorAadId === 'string' ? rawEvent.actorAadId : '')).trim().toLowerCase();
    if (!actorRaw) return null;
    return {
      eventId: event.id,
      ts: event.ts,
      space: convKind,
      actorKey: `user:${actorRaw}`,
      baseXp: XP_PER_USER_TURN,
      actorCap: DAILY_USER_XP_CAP,
    };
  }

  if (provenanceSource === 'bot' && event.actorKind === 'bot') {
    const rawPeer = raw.peer && typeof raw.peer === 'object' ? (raw.peer as Record<string, unknown>) : null;
    const rawPeerTask = raw.peerTask && typeof raw.peerTask === 'object' ? (raw.peerTask as Record<string, unknown>) : null;
    const hasPeerMsg = Boolean(rawPeer && typeof rawPeer.senderBotId === 'string' && rawPeer.senderBotId.trim());
    const hasPeerTask = Boolean(rawPeerTask && typeof rawPeerTask.senderBotId === 'string' && rawPeerTask.senderBotId.trim());
    // Legacy Peer tasks before raw.peerTask still carry actorBotOwnerOid on raw.event,
    // whereas Twin Fleet (bot_messages) admits without actorBotOwnerOid or peer metadata.
    const hasLegacyPeerTask = !hasPeerMsg && !hasPeerTask
      && typeof rawEvent?.actorBotOwnerOid === 'string'
      && rawEvent.actorBotOwnerOid.trim().length > 0;
    if (!hasPeerMsg && !hasPeerTask && !hasLegacyPeerTask) {
      return null;
    }
    const senderBotId = (
      (typeof rawPeer?.senderBotId === 'string' ? rawPeer.senderBotId : '')
      || (typeof rawPeerTask?.senderBotId === 'string' ? rawPeerTask.senderBotId : '')
      || (event.actorId ?? '')
    ).trim().toLowerCase();
    if (!senderBotId) return null;
    if (selfBotAppId && senderBotId === selfBotAppId.trim().toLowerCase()) return null;
    return {
      eventId: event.id,
      ts: event.ts,
      space: 'peer',
      actorKey: `peer:${senderBotId}`,
      baseXp: XP_PER_PEER_TURN,
      actorCap: DAILY_PEER_XP_CAP,
    };
  }

  return null;
}

function parseJsonObject(rawJson: string): Record<string, unknown> | null {
  try {
    const parsed = JSON.parse(rawJson);
    if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
      return parsed as Record<string, unknown>;
    }
  } catch { /* ignore malformed raw_json */ }
  return null;
}

function isUnrelatedBotPost(raw: Record<string, unknown> | null): boolean {
  if (!raw) return false;
  if (typeof raw.notificationFor === 'string' && raw.notificationFor.length > 0) return true;
  if (raw.postedFrom === 'debugSendRawActivity') return true;
  if (raw.operatorMessage !== undefined && raw.operatorMessage !== null) return true;
  if (raw.chatThreadHeader === true || raw.channelPostHeader === true) return true;
  if (typeof raw.occurrenceId === 'string' && raw.occurrenceId.trim().length > 0) return true;
  const delivery = raw.delivery && typeof raw.delivery === 'object'
    ? (raw.delivery as Record<string, unknown>)
    : null;
  if (delivery?.state === 'failed') return true;
  return false;
}

export class BotProgressionRepo {
  constructor(
    private readonly db: Database,
    private readonly now: () => number = Date.now,
  ) {}

  private ensureStateRow(): BotProgressionState {
    const existing = this.db
      .prepare(
        `SELECT base_xp AS baseXp, last_celebrated_level AS lastCelebratedLevel,
                backfill_version AS backfillVersion, updated_at AS updatedAt
           FROM bot_progression WHERE id = 1`,
      )
      .get() as BotProgressionState | undefined;
    if (existing) return existing;
    const nowMs = this.now();
    this.db
      .prepare(
        `INSERT OR IGNORE INTO bot_progression (id, base_xp, last_celebrated_level, backfill_version, updated_at)
         VALUES (1, 0, 0, 0, ?)`,
      )
      .run(nowMs);
    return { baseXp: 0, lastCelebratedLevel: 0, backfillVersion: 0, updatedAt: nowMs };
  }

  getState(): BotProgressionState {
    return this.ensureStateRow();
  }

  private readTotalXp(baseXp: number): number {
    const row = this.db
      .prepare('SELECT COALESCE(SUM(xp), 0) AS sumXp FROM bot_xp_events')
      .get() as { sumXp: number };
    return Math.max(0, baseXp + (row?.sumXp ?? 0));
  }

  private readDayTotalXp(dayUtc: string): number {
    const row = this.db
      .prepare('SELECT COALESCE(SUM(xp), 0) AS sumXp FROM bot_xp_events WHERE day_utc = ?')
      .get(dayUtc) as { sumXp: number };
    return row?.sumXp ?? 0;
  }

  private readDayActorXp(dayUtc: string, actorKey: string): number {
    const row = this.db
      .prepare('SELECT COALESCE(SUM(xp), 0) AS sumXp FROM bot_xp_events WHERE day_utc = ? AND actor_key = ?')
      .get(dayUtc, actorKey) as { sumXp: number };
    return row?.sumXp ?? 0;
  }

  private buildSnapshot(state: BotProgressionState): BotProgressionSnapshot {
    const totalXp = this.readTotalXp(state.baseXp);
    const { level, xpInLevel, xpForNextLevel: nextXp } = levelFromTotalXp(totalXp);
    const todayXp = this.readDayTotalXp(utcDayKey(this.now()));
    return {
      totalXp,
      level,
      icons: formatLevelIcons(level),
      rank: rankForLevel(level),
      xpInLevel,
      xpForNextLevel: nextXp,
      todayXp,
      dailyCap: DAILY_BOT_XP_CAP,
      updatedAt: state.updatedAt,
    };
  }

  snapshot(): BotProgressionSnapshot {
    const state = this.ensureStateRow();
    return this.buildSnapshot(state);
  }

  private insertTurnUnlocked(candidate: XpTurnCandidate): number {
    const existing = this.db
      .prepare('SELECT 1 FROM bot_xp_events WHERE event_id = ?')
      .get(candidate.eventId);
    if (existing) return 0;

    const dayUtc = utcDayKey(candidate.ts);
    const botUsed = this.readDayTotalXp(dayUtc);
    const botRemaining = Math.max(0, DAILY_BOT_XP_CAP - botUsed);
    if (botRemaining <= 0) return 0;

    const actorUsed = this.readDayActorXp(dayUtc, candidate.actorKey);
    const actorRemaining = Math.max(0, candidate.actorCap - actorUsed);
    if (actorRemaining <= 0) return 0;

    const awarded = Math.min(candidate.baseXp, botRemaining, actorRemaining);
    if (awarded <= 0) return 0;

    const info = this.db
      .prepare(
        `INSERT OR IGNORE INTO bot_xp_events (event_id, day_utc, space, actor_key, xp, ts)
         VALUES (?, ?, ?, ?, ?, ?)`,
      )
      .run(candidate.eventId, dayUtc, candidate.space, candidate.actorKey, awarded, candidate.ts);
    return info.changes > 0 ? awarded : 0;
  }

  recordTurn(candidate: XpTurnCandidate): RecordTurnResult {
    return this.db.transaction(() => {
      const state = this.ensureStateRow();
      const prevLevel = levelFromTotalXp(this.readTotalXp(state.baseXp)).level;
      const awardedXp = this.insertTurnUnlocked(candidate);
      let nextState = state;
      if (awardedXp > 0) {
        const updatedAt = this.now();
        this.db.prepare('UPDATE bot_progression SET updated_at = ? WHERE id = 1').run(updatedAt);
        nextState = { ...state, updatedAt };
      }
      return {
        awardedXp,
        previousLevel: prevLevel,
        snapshot: this.buildSnapshot(nextState),
      };
    })();
  }

  /**
   * One-time silent historical backfill from `events` + `bot_messages`.
   * Requires correlated successful delivery receipts (`bot_messages` entry with
   * non-empty `message_id` and no linked `botPostFailed`), excluding failed sends,
   * unacknowledged posts, `<silent/>` turns, and unrelated posts. Sets
   * `backfill_version` and `last_celebrated_level` atomically so historical
   * milestones are never celebrated retroactively.
   */
  backfillFromEvents(selfBotAppId?: string | null): BackfillResult {
    return this.db.transaction(() => {
      const state = this.ensureStateRow();
      if (state.backfillVersion >= PROGRESSION_BACKFILL_VERSION) {
        return {
          ran: false,
          processedTurns: 0,
          awardedXp: 0,
          snapshot: this.buildSnapshot(state),
        };
      }

      const convKinds = new Map<string, string>();
      const convRows = this.db
        .prepare('SELECT id, kind FROM conversations')
        .all() as Array<{ id: string; kind: string }>;
      for (const row of convRows) {
        convKinds.set(row.id, row.kind);
      }

      // Correlated successful Teams delivery receipts recorded only after Relay returns messageId.
      const deliveredBotPostIds = new Set<string>();
      const hasBotMessages = Boolean(
        this.db.prepare("SELECT 1 FROM sqlite_master WHERE type = 'table' AND name = 'bot_messages'").get(),
      );
      if (hasBotMessages) {
        const bmRows = this.db
          .prepare(
            `SELECT reply_event_id AS replyEventId, ref
               FROM bot_messages
              WHERE reply_event_id IS NOT NULL AND reply_event_id != ''
                AND message_id IS NOT NULL AND message_id != ''`,
          )
          .all() as Array<{ replyEventId: string; ref: string | null }>;
        for (const row of bmRows) {
          if (row.ref && (row.ref.startsWith('bot-outgoing:') || row.ref.startsWith('bot-message:'))) {
            continue;
          }
          deliveredBotPostIds.add(row.replyEventId);
        }
      }

      // Linked delivery failures (recordSendFailure writes reply_to_event_id and raw.replyEventId).
      const failedBotPostIds = new Set<string>();
      const failRows = this.db
        .prepare(
          `SELECT reply_to_event_id AS replyToEventId, raw_json AS rawJson
             FROM events
            WHERE kind = 'botPostFailed'`,
        )
        .all() as Array<{ replyToEventId: string | null; rawJson: string }>;
      for (const row of failRows) {
        if (row.replyToEventId) failedBotPostIds.add(row.replyToEventId);
        const raw = parseJsonObject(row.rawJson);
        if (typeof raw?.replyEventId === 'string' && raw.replyEventId) {
          failedBotPostIds.add(raw.replyEventId);
        }
      }

      // Historical turn-grouping evidence (separate from delivery proof):
      // `reply_results` and `user_telemetry` record one row per turn keyed by its
      // opener event ID and completion timestamp (plus execution start when present).
      // They NEVER prove delivery on their own, but they identify recorded turn
      // windows [execStartTs, endTs] so:
      //   1. Mid-turn steered inputs without their own turn record group into the
      //      covering opener turn instead of re-arming pendingCandidate.
      //   2. Queued FIFO inputs that arrive before an earlier turn finishes keep
      //      independent windows ordered by completion (`endTs ASC`), so earlier
      //      deliveries settle the earlier turn and later deliveries settle the next.
      const turnWindowByKey = new Map<string, { startTs?: number; endTs: number }>();
      const recordTurnWindow = (convId: string, eventId: string, endTs: number, startTs?: number) => {
        if (!convId || !eventId || !Number.isFinite(endTs)) return;
        const key = `${convId}\0${eventId}`;
        const prev = turnWindowByKey.get(key);
        const nextEnd = prev ? Math.max(prev.endTs, endTs) : endTs;
        const validStart = typeof startTs === 'number' && Number.isFinite(startTs) ? startTs : undefined;
        const nextStart = prev?.startTs !== undefined && validStart !== undefined
          ? Math.min(prev.startTs, validStart)
          : (prev?.startTs ?? validStart);
        turnWindowByKey.set(key, { ...(nextStart !== undefined ? { startTs: nextStart } : {}), endTs: nextEnd });
      };
      const hasReplyResults = Boolean(
        this.db.prepare("SELECT 1 FROM sqlite_master WHERE type = 'table' AND name = 'reply_results'").get(),
      );
      if (hasReplyResults) {
        const rrRows = this.db
          .prepare(
            `SELECT conversation_id AS convId, origin_event_id AS originId, occurred_at AS occurredAt
               FROM reply_results`,
          )
          .all() as Array<{ convId: string; originId: string; occurredAt: number }>;
        for (const r of rrRows) {
          recordTurnWindow(r.convId, r.originId, r.occurredAt);
        }
      }
      const hasUserTelemetry = Boolean(
        this.db.prepare("SELECT 1 FROM sqlite_master WHERE type = 'table' AND name = 'user_telemetry'").get(),
      );
      if (hasUserTelemetry) {
        const utRows = this.db
          .prepare(
            `SELECT conversation_id AS convId, turn_id AS turnId, started_at AS startedAt, finished_at AS finishedAt
               FROM user_telemetry`,
          )
          .all() as Array<{ convId: string; turnId: string; startedAt: number; finishedAt: number }>;
        for (const r of utRows) {
          recordTurnWindow(r.convId, r.turnId, r.finishedAt, r.startedAt);
        }
      }

      const qualifiedTurns: Array<XpTurnCandidate & { rowid: number }> = [];
      const stmt = this.db.prepare(
        `SELECT rowid, id, conversation_id AS conversationId, ts, source,
                actor_kind AS actorKind, actor_id AS actorId, kind,
                reply_to_event_id AS replyToEventId,
                raw_json AS rawJson, delivery_status AS deliveryStatus
           FROM events
          WHERE kind IN ('message', 'botPosted', 'botFiltered', 'scheduled', 'subagentReplied', 'subagentFailed')
          ORDER BY conversation_id ASC, rowid ASC`,
      );

      type RecordedTurn = {
        opener: (XpTurnCandidate & { rowid: number }) | null;
        execStartTs: number;
        endTs: number;
        rowid: number;
      };

      let currentConvId: string | null = null;
      let eligibleById = new Map<string, XpTurnCandidate & { rowid: number }>();
      let settledIds = new Set<string>();
      let pendingCandidate: (XpTurnCandidate & { rowid: number }) | null = null;
      let turnQueue: RecordedTurn[] = [];

      const pruneEndedTurns = (ts: number) => {
        while (turnQueue.length > 0 && turnQueue[0]!.endTs < ts) {
          turnQueue.shift();
        }
      };
      const enqueueRecordedTurn = (turn: RecordedTurn) => {
        turnQueue.push(turn);
        turnQueue.sort((a, b) => (a.endTs - b.endTs) || (a.execStartTs - b.execStartTs) || (a.rowid - b.rowid));
      };

      type ScanRow = InboundEventLike & {
        rowid: number;
        replyToEventId: string | null;
        deliveryStatus: string | null;
      };

      for (const row of stmt.iterate() as Iterable<ScanRow>) {
        if (row.conversationId !== currentConvId) {
          currentConvId = row.conversationId;
          eligibleById = new Map();
          settledIds = new Set();
          pendingCandidate = null;
          turnQueue = [];
        }

        pruneEndedTurns(row.ts);

        if (
          row.kind === 'botFiltered'
          || row.kind === 'scheduled'
          || row.kind === 'subagentReplied'
          || row.kind === 'subagentFailed'
        ) {
          pendingCandidate = null;
          continue;
        }

        if (row.kind === 'botPosted') {
          // Signal 1 (delivery proof): confirmed bot_messages receipt and no linked botPostFailed.
          if (!deliveredBotPostIds.has(row.id) || failedBotPostIds.has(row.id)) {
            continue;
          }
          const raw = parseJsonObject(row.rawJson);
          if (isUnrelatedBotPost(raw)) {
            pendingCandidate = null;
            continue;
          }
          // Signal 2a (explicit turn correlation): stamped originEventId / replyToEventId.
          const explicitOrigin = (typeof raw?.originEventId === 'string' && raw.originEventId.trim())
            ? raw.originEventId.trim()
            : (typeof row.replyToEventId === 'string' && row.replyToEventId.trim()
              ? row.replyToEventId.trim()
              : null);
          if (explicitOrigin) {
            const matched = eligibleById.get(explicitOrigin);
            pendingCandidate = null;
            if (matched && !settledIds.has(matched.eventId)) {
              settledIds.add(matched.eventId);
              qualifiedTurns.push(matched);
            }
            continue;
          }
          // Signal 2b (recorded historical turn windows in FIFO completion order):
          // attribute to the earliest active turn whose window covers this post.
          const covering = turnQueue.find((t) => t.execStartTs <= row.ts && row.ts <= t.endTs);
          if (covering) {
            if (covering.opener && !settledIds.has(covering.opener.eventId)) {
              settledIds.add(covering.opener.eventId);
              qualifiedTurns.push(covering.opener);
            }
            pendingCandidate = null;
            continue;
          }
          // Signal 2c (unlinked legacy fallback outside any recorded turn window).
          if (pendingCandidate && !settledIds.has(pendingCandidate.eventId)) {
            settledIds.add(pendingCandidate.eventId);
            qualifiedTurns.push(pendingCandidate);
          }
          pendingCandidate = null;
          continue;
        }

        // kind === 'message'
        const raw = parseJsonObject(row.rawJson);
        const ownWindow = turnWindowByKey.get(`${row.conversationId}\0${row.id}`);
        if (raw?.op === 'silent') {
          pendingCandidate = null;
          continue;
        }
        if (row.deliveryStatus !== null && row.deliveryStatus !== 'answered') {
          pendingCandidate = null;
          continue;
        }

        const candidate = classifyInboundEventForXp(row, convKinds.get(row.conversationId), selfBotAppId);
        if (!candidate) {
          // Non-eligible inbound message (e.g. schedule/web-ui/Fleet) owns any subsequent botPosted.
          pendingCandidate = null;
          if (ownWindow) {
            enqueueRecordedTurn({
              opener: null,
              execStartTs: ownWindow.startTs ?? row.ts,
              endTs: ownWindow.endTs,
              rowid: row.rowid,
            });
          }
          continue;
        }

        const entry = { ...candidate, rowid: row.rowid };
        eligibleById.set(entry.eventId, entry);
        if (ownWindow) {
          enqueueRecordedTurn({
            opener: entry,
            execStartTs: ownWindow.startTs ?? row.ts,
            endTs: ownWindow.endTs,
            rowid: row.rowid,
          });
          pendingCandidate = null;
        } else if (turnQueue.some((t) => row.ts <= t.endTs)) {
          // Steered / coalesced input inside an already-open recorded turn window:
          // do not open a new turn or re-arm pendingCandidate.
          continue;
        } else {
          pendingCandidate = entry;
        }
      }

      qualifiedTurns.sort((a, b) => (a.ts - b.ts) || (a.rowid - b.rowid));

      let awardedXp = 0;
      for (const turn of qualifiedTurns) {
        awardedXp += this.insertTurnUnlocked(turn);
      }

      const finalTotalXp = this.readTotalXp(state.baseXp);
      const finalLevel = levelFromTotalXp(finalTotalXp).level;
      const lastCelebratedLevel = Math.max(state.lastCelebratedLevel, finalLevel);
      const updatedAt = this.now();
      this.db
        .prepare(
          `UPDATE bot_progression
              SET backfill_version = ?, last_celebrated_level = ?, updated_at = ?
            WHERE id = 1`,
        )
        .run(PROGRESSION_BACKFILL_VERSION, lastCelebratedLevel, updatedAt);

      const nextState: BotProgressionState = {
        ...state,
        backfillVersion: PROGRESSION_BACKFILL_VERSION,
        lastCelebratedLevel,
        updatedAt,
      };
      return {
        ran: true,
        processedTurns: qualifiedTurns.length,
        awardedXp,
        snapshot: this.buildSnapshot(nextState),
      };
    })();
  }
}
