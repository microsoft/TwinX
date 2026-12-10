// Diagnostic helpers for `@github/copilot` SDK session-state locks.
//
// The Copilot SDK persists per-session state under
// `~/.copilot/session-state/<sessionId>/`. For each process that touches a
// session it drops a file named `inuse.<PID>.lock` whose CONTENT is just
// the PID as ASCII. The file is NOT a real OS lock (no LockFileEx, no
// advisory locking) — it's just a hint. Multiple processes can therefore
// hold a session simultaneously and each will append to `events.jsonl`
// without coordination.
//
// This module gives twin-main read-only visibility into those locks so we
// can detect (and log) cases where:
//
//   - Twin owns a sessionId (per `conversation_sessions` / `test_chats`)
//     but the on-disk lock belongs to a DIFFERENT live PID — i.e. some
//     other process is competing for the same SDK session.
//
//   - Twin's lock is one of TWO live locks on the same session.
//
//   - Stale locks accumulate (lock file present, owning PID dead) — not
//     a correctness issue but useful housekeeping.
//
// This file performs NO writes and NO mutation of session state.

import { promises as fs, statSync } from 'node:fs';
import { homedir } from 'node:os';
import { join } from 'node:path';

const SESSION_STATE_ROOT = join(homedir(), '.copilot', 'session-state');

export interface InuseLock {
  /** Lock file name, e.g. `inuse.32336.lock`. */
  name: string;
  /** PID parsed from the file name. */
  pid: number;
  /** File mtime as unix epoch ms. Best heartbeat proxy we have. */
  mtimeMs: number;
  /** Whether the OS still has a process with this PID. */
  isAlive: boolean;
  /** True if this PID equals process.pid (the current twin-main) or an owned Copilot CLI child PID. */
  isMine: boolean;
}

/** Return all `inuse.<PID>.lock` (and optionally `inuse.<PID>.hold`) files for
 *  a session, with liveness + ownership classification. Safe to call on missing
 *  sessions (returns empty array). Never throws. */
export async function listInuseLocks(
  sessionId: string,
  configDirectory?: string,
  options?: { includeHold?: boolean; ownedPids?: Iterable<number> },
): Promise<InuseLock[]> {
  const dir = configDirectory
    ? join(configDirectory, 'session-state', sessionId)
    : join(SESSION_STATE_ROOT, sessionId);
  let names: string[];
  try {
    names = await fs.readdir(dir);
  } catch {
    return [];
  }
  const ownedPids = new Set<number>([process.pid]);
  if (options?.ownedPids) {
    for (const pid of options.ownedPids) {
      if (Number.isInteger(pid) && pid > 0) ownedPids.add(pid);
    }
  }
  const includeHold = options?.includeHold === true;
  const out: InuseLock[] = [];
  for (const name of names) {
    if (!name.startsWith('inuse.')) continue;
    const suffix = name.endsWith('.lock')
      ? '.lock'
      : includeHold && name.endsWith('.hold')
        ? '.hold'
        : null;
    if (!suffix) continue;
    const pidStr = name.slice('inuse.'.length, -suffix.length);
    const pid = Number(pidStr);
    if (!Number.isFinite(pid) || pid <= 0) continue;
    let mtimeMs = 0;
    try { mtimeMs = statSync(join(dir, name)).mtimeMs; } catch { /* ignore */ }
    out.push({
      name,
      pid,
      mtimeMs,
      isAlive: isPidAlive(pid),
      isMine: ownedPids.has(pid),
    });
  }
  // Sort newest-first for readable logs.
  out.sort((a, b) => b.mtimeMs - a.mtimeMs);
  return out;
}

/** Cross-platform liveness check via signal 0 (no-op signal). Returns
 *  false if the PID does not exist or we lack permission to inspect it.
 *  EPERM == process exists but we can't signal it; for our purposes
 *  that still counts as ALIVE (some other user owns it). */
export function isPidAlive(pid: number): boolean {
  if (!Number.isFinite(pid) || pid <= 0) return false;
  try {
    process.kill(pid, 0);
    return true;
  } catch (err) {
    const code = (err as NodeJS.ErrnoException).code;
    return code === 'EPERM';
  }
}

export interface LockSurveyEntry {
  sessionId: string;
  locks: InuseLock[];
  liveCount: number;
  staleCount: number;
  foreignLive: InuseLock[];
}

/** Summarize the lock state of a single session for logging. */
export function summarizeLocks(sessionId: string, locks: InuseLock[]): LockSurveyEntry {
  let liveCount = 0;
  let staleCount = 0;
  const foreignLive: InuseLock[] = [];
  for (const l of locks) {
    if (l.isAlive) liveCount++;
    else staleCount++;
    if (l.isAlive && !l.isMine) foreignLive.push(l);
  }
  return { sessionId, locks, liveCount, staleCount, foreignLive };
}

/** Compact representation suitable for the `extra` field of a log line —
 *  avoids dumping the full Date object. */
export function toLogShape(locks: InuseLock[]): Array<{
  pid: number;
  isAlive: boolean;
  isMine: boolean;
  mtime: string;
  ageMs: number;
}> {
  const now = Date.now();
  return locks.map((l) => ({
    pid: l.pid,
    isAlive: l.isAlive,
    isMine: l.isMine,
    mtime: l.mtimeMs ? new Date(l.mtimeMs).toISOString() : '(unknown)',
    ageMs: l.mtimeMs ? now - l.mtimeMs : -1,
  }));
}
