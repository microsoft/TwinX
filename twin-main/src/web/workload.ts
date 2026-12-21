// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Pure workload aggregation for the public diagnostic endpoint.
//
// `GET /api/twin/workload` reports the broader diagnostic picture: main turns,
// held LOCAL sessions, non-terminal remote rows, schedules, and quiet time.
// The CLI's simpler `--if-idle` gate reads only `counts.mainTurnsInFlight`.
// No repos, no I/O, no clock of its own (the caller passes `now`).
//
// NAMING: "workload", never "busy"/"activity" — "activity" already means Bot
// Framework inbound in this codebase. Do not rename.
//
// Diagnostic callers may exclude conversations or sessions before `idle` is
// computed. The stop/restart CLI deliberately sends no exclusions.

/** A conversation turn that is active (in flight) or queued (pendingDepth > 0).
 *  Produced by `Orchestrator.workloadSnapshot()`. */
export interface WorkloadTurnInput {
  conversationId: string;
  displayName: string | null;
  pendingDepth: number;
  /** True when a worker turn is actively in flight (or a Teams typing pulse is
   *  running) — the strongest "a turn is running right now" signal. */
  inFlight?: boolean;
}

/** A held LOCAL sub-agent session (LocalBackend.listRunning() / listHeld()). */
export interface WorkloadHeldInput {
  sessionId: string;
  status: string;
  cwd: string;
  /** ISO timestamp (HeldSession.createdAt). */
  createdAt: string;
}

/** A non-terminal remote (or local, deduped by sessionId) sub-agent call row
 *  (SubAgentCallsRepo.listActive()). */
export interface WorkloadRemoteInput {
  sessionId: string | null;
  conversationId: string;
  status: string;
  /** ms epoch (SubAgentCallRow.startedAt). */
  startedAt: number;
  machineId: string;
}

/** A schedule row (SchedulesRepo.list()). */
export interface WorkloadScheduleInput {
  id: string;
  displayName: string | null;
  enabled: 0 | 1 | boolean;
  /** ms epoch of the next fire, or null when not scheduled. */
  nextFireAt: number | null;
}

export interface BuildWorkloadInput {
  /** Caller-supplied clock (ms epoch) so the fold is deterministic in tests. */
  now: number;
  turns: WorkloadTurnInput[];
  /** LOCAL held sub-agent sessions — pre-filtered to running by the caller
   *  (listRunning), but we defend by re-checking status === 'running'. */
  heldRunning: WorkloadHeldInput[];
  /** Non-terminal sub-agent call rows (remote + any local ones). Deduped
   *  against `heldRunning` by sessionId so a local dispatch — which writes BOTH
   *  a held session AND a DB row — is never counted twice. */
  remoteActive: WorkloadRemoteInput[];
  schedules: WorkloadScheduleInput[];
  /** Most recent lastEventAt across conversations (ms epoch) or null. */
  maxLastEventAt: number | null;
  excludeConversations?: Iterable<string>;
  excludeSessions?: Iterable<string>;
  /** Include enabled schedules whose nextFireAt is within this many seconds
   *  (default 600). 0 disables the schedule check entirely. */
  scheduleWindowSec?: number;
  /** When > 0, `idle` is also false unless idleMs >= this many seconds (i.e.
   *  "quiet for at least N seconds"). Default 0 = off. */
  idleThresholdSec?: number;
}

export interface WorkloadTurnItem {
  kind: 'turn';
  conversationId: string;
  displayName: string | null;
  pendingDepth: number;
}
export interface WorkloadSubagentItem {
  kind: 'subagent';
  sessionId: string | null;
  cwd: string | null;
  status: string;
  ageMs: number;
}
export interface WorkloadScheduleItem {
  kind: 'schedule';
  id: string;
  displayName: string | null;
  /** nextFireAt - now (negative when overdue-but-not-yet-fired). */
  firesInMs: number;
}
export type WorkloadItem = WorkloadTurnItem | WorkloadSubagentItem | WorkloadScheduleItem;

export interface WorkloadResult {
  idle: boolean;
  idleMs: number | null;
  activeCount: number;
  checkedAt: string;
  counts: { turns: number; mainTurnsInFlight: number; subagents: number; schedulesSoon: number };
  items: WorkloadItem[];
}

const DEFAULT_SCHEDULE_WINDOW_SEC = 600;

function ageMsFromIso(iso: string, now: number): number {
  const t = Date.parse(iso);
  if (Number.isNaN(t)) return 0;
  return Math.max(0, now - t);
}

/**
 * Fold the raw snapshots into a single workload answer. Pure: same inputs →
 * same output. `idle` is true iff `items[]` is empty after exclusions +
 * filters (optionally tightened by `idleThresholdSec`).
 */
export function buildWorkload(input: BuildWorkloadInput): WorkloadResult {
  const now = input.now;
  const excludeConvs = new Set(input.excludeConversations ?? []);
  const excludeSessions = new Set(input.excludeSessions ?? []);
  const scheduleWindowSec = input.scheduleWindowSec ?? DEFAULT_SCHEDULE_WINDOW_SEC;
  const idleThresholdSec = input.idleThresholdSec ?? 0;

  const items: WorkloadItem[] = [];
  let mainTurnsInFlight = 0;

  // ---- turns: active (in flight) or queued (pendingDepth > 0) --------------
  for (const t of input.turns) {
    if (excludeConvs.has(t.conversationId)) continue;
    const depth = t.pendingDepth ?? 0;
    if (!t.inFlight && depth <= 0) continue;
    if (t.inFlight) mainTurnsInFlight += 1;
    items.push({
      kind: 'turn',
      conversationId: t.conversationId,
      displayName: t.displayName ?? null,
      pendingDepth: depth,
    });
  }

  // ---- sub-agents: local held-running first (carry cwd), then remote rows
  //      deduped by sessionId (a local dispatch writes BOTH a held session AND
  //      a subagent_calls row — count it once). -------------------------------
  const seenSessions = new Set<string>();
  for (const h of input.heldRunning) {
    if (h.status !== 'running') continue;
    if (h.sessionId && excludeSessions.has(h.sessionId)) continue;
    items.push({
      kind: 'subagent',
      sessionId: h.sessionId,
      cwd: h.cwd ?? null,
      status: h.status,
      ageMs: ageMsFromIso(h.createdAt, now),
    });
    if (h.sessionId) seenSessions.add(h.sessionId);
  }
  for (const r of input.remoteActive) {
    if (r.sessionId && (seenSessions.has(r.sessionId) || excludeSessions.has(r.sessionId))) continue;
    items.push({
      kind: 'subagent',
      sessionId: r.sessionId,
      cwd: null,
      status: r.status,
      ageMs: Math.max(0, now - (r.startedAt ?? now)),
    });
    if (r.sessionId) seenSessions.add(r.sessionId);
  }

  // ---- schedules about to fire within the window (0 disables) --------------
  if (scheduleWindowSec > 0) {
    const windowMs = scheduleWindowSec * 1000;
    for (const s of input.schedules) {
      const enabled = s.enabled === 1 || s.enabled === true;
      if (!enabled || s.nextFireAt == null) continue;
      const firesInMs = s.nextFireAt - now;
      if (firesInMs > windowMs) continue; // too far out to worry about
      items.push({ kind: 'schedule', id: s.id, displayName: s.displayName ?? null, firesInMs });
    }
  }

  const counts = {
    turns: items.filter((i) => i.kind === 'turn').length,
    mainTurnsInFlight,
    subagents: items.filter((i) => i.kind === 'subagent').length,
    schedulesSoon: items.filter((i) => i.kind === 'schedule').length,
  };

  const idleMs = input.maxLastEventAt != null ? Math.max(0, now - input.maxLastEventAt) : null;

  let idle = items.length === 0;
  if (idle && idleThresholdSec > 0 && idleMs != null && idleMs < idleThresholdSec * 1000) {
    idle = false;
  }

  return {
    idle,
    idleMs,
    activeCount: items.length,
    checkedAt: new Date(now).toISOString(),
    counts,
    items,
  };
}
