// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// The CLI checks the PID in an occupancy marker, not ownership of the
// companion .hold. A dead PID can therefore become a false positive later.

import { promises as fs, statSync } from 'node:fs';
import { homedir } from 'node:os';
import { join, resolve } from 'node:path';

function sessionDirectory(sessionId: string, configDirectory?: string): string {
  return join(resolve(configDirectory || process.env.COPILOT_HOME || join(homedir(), '.copilot')), 'session-state', sessionId);
}

export interface InuseLock {
  /** Lock file name, e.g. `inuse.32336.lock`. */
  name: string;
  /** PID parsed from the file name. */
  pid: number;
  /** File mtime as unix epoch ms. Best heartbeat proxy we have. */
  mtimeMs: number;
  /** Only ESRCH proves absence. Other probe failures can be inconclusive. */
  isAlive: boolean | null;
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
  const dir = sessionDirectory(sessionId, configDirectory);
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
    if (!Number.isInteger(pid) || pid <= 0 || pid > 0x7fffffff || String(pid) !== pidStr) continue;
    let mtimeMs = 0;
    try { mtimeMs = statSync(join(dir, name)).mtimeMs; } catch { /* ignore */ }
    out.push({
      name,
      pid,
      mtimeMs,
      isAlive: pidLiveness(pid),
      isMine: ownedPids.has(pid),
    });
  }
  // Sort newest-first for readable logs.
  out.sort((a, b) => b.mtimeMs - a.mtimeMs);
  return out;
}

export function pidLiveness(pid: number): boolean | null {
  if (!Number.isInteger(pid) || pid <= 0 || pid > 0x7fffffff) return null;
  try {
    process.kill(pid, 0);
    return true;
  } catch (err) {
    const code = (err as NodeJS.ErrnoException).code;
    return code === 'ESRCH' ? false : code === 'EPERM' ? true : null;
  }
}

export function isPidAlive(pid: number): boolean {
  return pidLiveness(pid) === true;
}

/** Only the startup survey of persisted Twin sessions may reclaim markers.
 *  Keep incomplete pairs, active sessions and nonstandard IDs read-only. */
export async function reclaimDeadSdkLocks(sessionId: string, configDirectory: string | undefined, locks: InuseLock[]) {
  if (process.platform !== 'win32' || !locks.length || locks.some(l => l.isAlive !== false || l.isMine)
    || !/^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/i.test(sessionId)) return [];
  const dir = sessionDirectory(sessionId, configDirectory);
  const { reclaimPair } = await import('./windows-sdk-locks.js');
  return locks.map(({ pid }) => ({ pid, result: reclaimPair(dir, pid) }));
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
    else if (l.isAlive === false) staleCount++;
    if (l.isAlive && !l.isMine) foreignLive.push(l);
  }
  return { sessionId, locks, liveCount, staleCount, foreignLive };
}

/** Compact representation suitable for the `extra` field of a log line —
 *  avoids dumping the full Date object. */
export function toLogShape(locks: InuseLock[]): Array<{
  pid: number;
  isAlive: boolean | null;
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
