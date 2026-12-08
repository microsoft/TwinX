// Multi-bot discovery, selection, legacy migration, and per-bot runtime lock.
//
// Identity is the bot's AAD app id (`botAppId`), NOT the HTTP port. Each bot
// lives in its own data dir under a shared ROOT:
//
//   <root>/<botAppId>/        config.json, twin.db, token-cache.json, logs/, ...
//
// The HTTP port is a pure runtime artifact: we prefer 7321 and auto-increment
// on EADDRINUSE, then record the ACTUAL bound port in `<dataDir>/runtime.json`
// so other commands (`status`, `auth`) and the UI can find a running bot.
//
// `runtime.json` doubles as a single-instance lock: it is created with O_EXCL
// (atomic) so two `twin start` for the SAME bot cannot both connect to the
// relay (which would answer every Teams message twice). A lock held by a dead
// or unhealthy owner is "stale" and may be stolen.

import { promises as fs } from 'node:fs';
import { resolveLocalPath, resolveSafeChild } from './safe-path.js';
import {
  existsSync,
  readFileSync,
  realpathSync,
  writeFileSync,
  renameSync,
  mkdirSync,
  openSync,
  closeSync,
  unlinkSync,
} from 'node:fs';
import { resolve, join } from 'node:path';
import { cwd } from 'node:process';
import { hostname } from 'node:os';
import { createInterface } from 'node:readline';
import { createServer as createNetServer } from 'node:net';
import type { Express } from 'express';
import type { Server } from 'node:http';
import { getLogger } from './log.js';

const blog = getLogger('bots');

/** A configured bot discovered on disk. */
export interface BotEntry {
  botAppId: string;
  displayName: string;
  /** Absolute path to the bot's data dir. */
  dataDir: string;
  /** The dir's base name (usually === botAppId; may be a legacy `twin-<port>`). */
  dirName: string;
}

/** Contents of `<dataDir>/runtime.json` — the per-bot lock + discovery record. */
export interface RuntimeInfo {
  pid: number;
  /** Actual bound HTTP port; null between lock-acquire and listen. */
  port: number | null;
  startedAt: number;
  host: string;
  botAppId?: string;
  /** `--copilot-proxy` model of this run; `twin restart` passes it back as that argument. */
  copilotProxy?: string;
}

export class BotLockError extends Error {
  constructor(public info: RuntimeInfo) {
    const where = info.port ? ` on port ${info.port}` : '';
    super(`bot already running (pid ${info.pid}${where}, host ${info.host}). Use --force to override.`);
    this.name = 'BotLockError';
  }
}

const LEGACY_RE = /^twin-\d+$/;

// ---------------------------------------------------------------------------
// Root + bot discovery
// ---------------------------------------------------------------------------

/** `--data-root` flag > `TWIN_DATA_ROOT` env > `<cwd>/data`. */
export function resolveDataRoot(rootOverride?: string): string {
  const env =
    process.env.TWIN_DATA_ROOT && process.env.TWIN_DATA_ROOT.trim().length > 0
      ? process.env.TWIN_DATA_ROOT.trim()
      : undefined;
  return resolve(rootOverride ?? env ?? join(cwd(), 'data'));
}

function readBotConfig(dir: string): { botAppId: string; displayName: string } | null {
  try {
    const configPath = resolveSafeChild(dir, 'config.json');
    if (!configPath) return null;
    const raw = readFileSync(configPath, 'utf8');
    const cfg = JSON.parse(raw) as { botAppId?: string; displayName?: string };
    if (cfg && typeof cfg.botAppId === 'string' && cfg.botAppId.length > 0) {
      return { botAppId: cfg.botAppId, displayName: cfg.displayName ?? '' };
    }
  } catch {
    /* not a bot dir */
  }
  return null;
}

/** List every subdir of `root` that holds a `config.json` with a botAppId. */
export async function scanBots(root: string): Promise<BotEntry[]> {
  const safeRoot = resolveLocalPath(root);
  if (!safeRoot) return [];
  let names: string[];
  try {
    const ents = await fs.readdir(safeRoot, { withFileTypes: true });
    names = ents.filter((d) => d.isDirectory()).map((d) => d.name);
  } catch {
    return [];
  }
  const bots: BotEntry[] = [];
  for (const name of names) {
    if (name.startsWith('.')) continue;
    const dir = resolveSafeChild(safeRoot, name);
    if (!dir) continue;
    const cfg = readBotConfig(dir);
    if (cfg) bots.push({ botAppId: cfg.botAppId, displayName: cfg.displayName, dataDir: dir, dirName: name });
  }
  bots.sort((a, b) => (a.displayName || a.botAppId).localeCompare(b.displayName || b.botAppId));
  return bots;
}

export function describeBots(bots: BotEntry[]): string {
  return bots.map((b) => `${b.displayName || '(unnamed)'} [${b.botAppId.slice(0, 8)}]`).join(', ');
}

// ---------------------------------------------------------------------------
// Runtime lock / registry
// ---------------------------------------------------------------------------

export function runtimePath(dataDir: string): string {
  return join(dataDir, 'runtime.json');
}

export function readRuntime(dataDir: string): RuntimeInfo | null {
  try {
    return JSON.parse(readFileSync(runtimePath(dataDir), 'utf8')) as RuntimeInfo;
  } catch {
    return null;
  }
}

/** Best-effort "is this PID still a live process" check. */
export function isPidAlive(pid: number): boolean {
  if (!pid || pid <= 0) return false;
  try {
    process.kill(pid, 0);
    return true;
  } catch (err) {
    // ESRCH = no such process; EPERM = exists but not ours (still alive).
    return (err as NodeJS.ErrnoException).code === 'EPERM';
  }
}

function canonicalDataDir(dir: string): string {
  const resolved = resolve(dir);
  let canonical = resolved;
  try {
    canonical = realpathSync(resolved);
  } catch {
    /* directory may not exist yet — fall back to resolved path */
  }
  return process.platform === 'win32' ? canonical.toLowerCase() : canonical;
}

/** Case-insensitive on Windows, symlink-aware when the path exists. */
export function sameDataDir(a: string, b: string): boolean {
  return canonicalDataDir(a) === canonicalDataDir(b);
}

export interface ProbePortOwnerOptions {
  expectedBotAppId?: string;
  expectedPid?: number;
  allowLegacyPidMatch?: boolean;
  timeoutMs?: number;
  fetchFn?: typeof fetch;
  isPidAliveFn?: (pid: number) => boolean;
}

type PortOwnerProbeResult =
  | { status: 'matched'; info: RuntimeInfo; version?: string }
  | { status: 'timeout' }
  | { status: 'none' };

/**
 * Probe `127.0.0.1:<port>/api/healthz` and strictly verify that a live Twin
 * instance owning `dataDir` (and non-contradicting `botAppId`) is serving it.
 * Always returns the verified live `pid` reported by `/api/healthz` rather than
 * trusting a potentially stale `runtime.json` PID.
 */
async function probePortOwnerDetailed(
  port: number,
  dataDir: string,
  opts: ProbePortOwnerOptions = {},
): Promise<PortOwnerProbeResult> {
  if (!Number.isInteger(port) || port <= 0) return { status: 'none' };
  // Avoid Windows ~2s loopback SYN-retransmit latency when nothing is listening.
  if (!opts.fetchFn && await portFree(port)) return { status: 'none' };
  const fetchImpl = opts.fetchFn ?? fetch;
  const pidAlive = opts.isPidAliveFn ?? isPidAlive;
  let res: Response;
  try {
    res = await fetchImpl(`http://127.0.0.1:${port}/api/healthz`, {
      signal: AbortSignal.timeout(opts.timeoutMs ?? 1500),
    });
  } catch (err) {
    const name = (err as Error | undefined)?.name;
    if (name === 'TimeoutError' || name === 'AbortError') return { status: 'timeout' };
    return { status: 'none' };
  }
  if (!res.ok) return { status: 'none' };
  const body = (await res.json().catch(() => null)) as {
    ok?: unknown;
    pid?: unknown;
    port?: unknown;
    botAppId?: unknown;
    dataDir?: unknown;
    version?: unknown;
  } | null;
  if (!body || typeof body !== 'object' || body.ok === false) return { status: 'none' };
  if (typeof body.pid !== 'number' || !Number.isInteger(body.pid) || body.pid <= 0) return { status: 'none' };
  if (!pidAlive(body.pid)) return { status: 'none' };
  if (typeof body.port === 'number' && body.port !== port) return { status: 'none' };

  const expectedBotAppId = opts.expectedBotAppId ?? readBotConfig(dataDir)?.botAppId;
  const bodyDataDir = typeof body.dataDir === 'string' && body.dataDir.trim().length > 0 ? body.dataDir : undefined;
  const bodyBotAppId = typeof body.botAppId === 'string' && body.botAppId.trim().length > 0 ? body.botAppId : undefined;

  let matched = false;
  if (bodyDataDir) {
    if (body.ok !== true) return { status: 'none' };
    if (!sameDataDir(bodyDataDir, dataDir)) return { status: 'none' };
    if (expectedBotAppId && bodyBotAppId && bodyBotAppId.toLowerCase() !== expectedBotAppId.toLowerCase()) {
      return { status: 'none' };
    }
    matched = true;
  } else if (expectedBotAppId && bodyBotAppId) {
    matched = body.ok === true && bodyBotAppId.toLowerCase() === expectedBotAppId.toLowerCase();
  } else if (opts.allowLegacyPidMatch && opts.expectedPid != null) {
    matched = body.pid === opts.expectedPid;
  }
  if (!matched) return { status: 'none' };

  const rt = readRuntime(dataDir);
  const sameRuntimePid = rt?.pid === body.pid;
  const info: RuntimeInfo = {
    pid: body.pid,
    port,
    startedAt: sameRuntimePid ? rt.startedAt : Date.now(),
    host: sameRuntimePid ? rt.host : hostname(),
    botAppId: bodyBotAppId ?? expectedBotAppId,
    copilotProxy: sameRuntimePid ? rt.copilotProxy : undefined,
  };
  const version = typeof body.version === 'string' && body.version.length > 0 ? body.version : undefined;
  return { status: 'matched', info, version };
}

export async function probePortOwner(
  port: number,
  dataDir: string,
  opts: ProbePortOwnerOptions = {},
): Promise<(RuntimeInfo & { version?: string }) | null> {
  const result = await probePortOwnerDetailed(port, dataDir, opts);
  if (result.status !== 'matched') return null;
  return result.version ? { ...result.info, version: result.version } : result.info;
}

/**
 * Discover ALL live Twin owners verified to be bound to `dataDir` across
 * `runtime.json`, `last-port.json`, and any caller-supplied `extraPorts`
 * (such as an explicit `--port` during auto-update/restart). Reconciles
 * divergent `runtime.json` PIDs using `/api/healthz` and avoids stealing a
 * live lock on transient `/api/healthz` timeouts.
 */
export async function getLiveOwners(
  dataDir: string,
  extraPorts: Iterable<number> = [],
): Promise<RuntimeInfo[]> {
  const rt = readRuntime(dataDir);
  const expectedBotAppId = readBotConfig(dataDir)?.botAppId ?? rt?.botAppId;
  const candidatePorts: number[] = [];
  const seenPorts = new Set<number>();
  const addPort = (port: number | null | undefined): void => {
    if (typeof port === 'number' && Number.isInteger(port) && port > 0 && !seenPorts.has(port)) {
      seenPorts.add(port);
      candidatePorts.push(port);
    }
  };
  addPort(rt?.port);
  addPort(readLastPort(dataDir));
  for (const port of extraPorts) addPort(port);

  const probes = await Promise.all(
    candidatePorts.map(async (port) => ({
      port,
      result: await probePortOwnerDetailed(port, dataDir, {
        expectedBotAppId,
        expectedPid: rt?.port === port ? rt.pid : undefined,
        allowLegacyPidMatch: rt?.port === port,
      }),
    })),
  );

  const byPid = new Map<number, RuntimeInfo>();
  for (const { result } of probes) {
    if (result.status === 'matched' && !byPid.has(result.info.pid)) {
      byPid.set(result.info.pid, result.info);
    }
  }

  if (rt && !byPid.has(rt.pid)) {
    // Mid-boot: lock taken, port not yet written, and recorded pid is alive.
    if (rt.port == null && isPidAlive(rt.pid)) {
      byPid.set(rt.pid, rt);
    } else if (rt.port != null) {
      // Transient /api/healthz timeout on a still-occupied port with a live PID:
      // keep the lock guarded instead of treating it as stale.
      const rtProbe = probes.find((p) => p.port === rt.port);
      if (rtProbe?.result.status === 'timeout' && isPidAlive(rt.pid) && !(await portFree(rt.port))) {
        byPid.set(rt.pid, rt);
      }
    }
  }

  return [...byPid.values()];
}

/**
 * Return the primary live owner for `dataDir`, or null when none is active.
 */
export async function getLiveOwner(
  dataDir: string,
  extraPorts: Iterable<number> = [],
): Promise<RuntimeInfo | null> {
  const owners = await getLiveOwners(dataDir, extraPorts);
  return owners[0] ?? null;
}

function writeRuntimeAtomic(dataDir: string, info: RuntimeInfo): void {
  const p = runtimePath(dataDir);
  const tmp = `${p}.${process.pid}.tmp`;
  writeFileSync(tmp, JSON.stringify(info, null, 2) + '\n');
  renameSync(tmp, p);
}

/**
 * Atomically acquire the per-bot lock. Creates `runtime.json` with O_EXCL. If
 * a live owner already holds `dataDir` (via `runtime.json`, `last-port.json`,
 * or `candidatePorts`), throws `BotLockError` unless `force` is set.
 */
export async function acquireBotLock(
  dataDir: string,
  botAppId?: string,
  force = false,
  copilotProxy?: string,
  candidatePorts: Iterable<number> = [],
): Promise<void> {
  mkdirSync(dataDir, { recursive: true });
  if (!force) {
    const live = await getLiveOwner(dataDir, candidatePorts);
    if (live) throw new BotLockError(live);
  }
  const p = runtimePath(dataDir);
  const info: RuntimeInfo = {
    pid: process.pid,
    port: null,
    startedAt: Date.now(),
    host: hostname(),
    botAppId,
    copilotProxy,
  };
  const payload = JSON.stringify(info, null, 2) + '\n';

  for (let attempt = 0; attempt < 3; attempt++) {
    try {
      const fd = openSync(p, 'wx'); // exclusive create — atomic
      try {
        writeFileSync(fd, payload);
      } finally {
        closeSync(fd);
      }
      return;
    } catch (err) {
      if ((err as NodeJS.ErrnoException).code !== 'EEXIST') throw err;
      if (!force) {
        const live = await getLiveOwner(dataDir, candidatePorts);
        if (live) throw new BotLockError(live);
      }
      // Stale (or force): remove and retry.
      blog.warn('[lock] stealing stale runtime lock', { dataDir });
      try {
        unlinkSync(p);
      } catch {
        /* another starter may have removed it — retry the create */
      }
    }
  }
  throw new Error(`could not acquire bot lock at ${p} after retries`);
}

/** Record the actual bound port into the lock (keeps the same ownership). */
export function recordBoundPort(dataDir: string, port: number, botAppId?: string): void {
  const existing = readRuntime(dataDir);
  const info: RuntimeInfo = {
    pid: process.pid,
    port,
    startedAt: existing?.pid === process.pid ? existing.startedAt : Date.now(),
    host: hostname(),
    botAppId: botAppId ?? existing?.botAppId,
    copilotProxy: existing?.pid === process.pid ? existing.copilotProxy : undefined,
  };
  try {
    writeRuntimeAtomic(dataDir, info);
  } catch (err) {
    blog.warn('[lock] failed to record bound port', { err: (err as Error).message });
  }
  // Survives the lock file, which is unlinked on clean shutdown.
  rememberPort(dataDir, port);
}

/** Remove the lock if (and only if) we own it. Safe to call on shutdown. */
export function clearRuntime(dataDir: string): void {
  try {
    const info = readRuntime(dataDir);
    if (info && info.pid === process.pid) unlinkSync(runtimePath(dataDir));
  } catch {
    /* ignore */
  }
}

/** `<dataDir>/last-port.json` — the port this bot bound the last time it ran. */
export function lastPortPath(dataDir: string): string {
  return join(dataDir, 'last-port.json');
}

export function readLastPort(dataDir: string): number | null {
  try {
    const saved = JSON.parse(readFileSync(lastPortPath(dataDir), 'utf8')) as { port?: unknown };
    return typeof saved.port === 'number' && Number.isInteger(saved.port) && saved.port > 0 ? saved.port : null;
  } catch {
    return null;
  }
}

/**
 * Remember the port a bot bound, so the NEXT start can reuse it.
 *
 * `runtime.json` can't serve this: it doubles as the single-instance lock and
 * is unlinked on clean shutdown, so a cleanly stopped bot would otherwise
 * forget its port and drift to whatever 7321+n happens to be free.
 */
export function rememberPort(dataDir: string, port: number): void {
  try {
    writeFileSync(lastPortPath(dataDir), JSON.stringify({ port }) + '\n');
  } catch {
    /* best-effort: a forgotten port only costs port stability */
  }
}

/**
 * The port this bot should prefer: the one it's bound right now (crash left the
 * runtime file behind) or the one it bound last time. Null when unknown.
 */
export function preferredPort(dataDir: string): number | null {
  const live = readRuntime(dataDir)?.port;
  if (live) return live;
  return readLastPort(dataDir);
}

// ---------------------------------------------------------------------------
// Legacy `twin-<port>` -> `<botAppId>` migration (automatic, dev mode only)
// ---------------------------------------------------------------------------

export interface MigrationResult {
  migrated: string[];
  skipped: string[];
}

/**
 * Acquire the root migration lock. Writes our pid so a crashed holder doesn't
 * disable migration forever: on EEXIST we steal the lock when the recorded pid
 * is dead (or unreadable), retrying the exclusive create once. Returns false
 * only when a *live* process already holds it.
 */
function acquireMigrateLock(lock: string): boolean {
  for (let attempt = 0; attempt < 2; attempt++) {
    try {
      const fd = openSync(lock, 'wx');
      writeFileSync(fd, String(process.pid));
      closeSync(fd);
      return true;
    } catch (err) {
      if ((err as NodeJS.ErrnoException).code !== 'EEXIST') return false;
      let ownerPid = 0;
      try {
        ownerPid = parseInt(readFileSync(lock, 'utf8').trim(), 10) || 0;
      } catch {
        /* unreadable — treat as stale */
      }
      if (ownerPid && ownerPid !== process.pid && isPidAlive(ownerPid)) return false;
      blog.warn('[migrate] stealing stale migrate lock', { lock, ownerPid });
      try {
        unlinkSync(lock);
      } catch {
        /* another starter may have removed it — retry the create */
      }
    }
  }
  return false;
}

/**
 * Rename any legacy per-port dirs (`twin-<port>`) to their `<botAppId>`. Runs
 * once at startup, guarded by a root-level lock so concurrent starts don't race.
 * Conservative: skips dirs that are live, whose target already exists, or that
 * collide on botAppId. Never merges or deletes data.
 */
export async function migrateLegacyDirs(root: string): Promise<MigrationResult> {
  const result: MigrationResult = { migrated: [], skipped: [] };
  let names: string[];
  try {
    const ents = await fs.readdir(root, { withFileTypes: true });
    names = ents.filter((d) => d.isDirectory() && LEGACY_RE.test(d.name)).map((d) => d.name);
  } catch {
    return result;
  }
  if (names.length === 0) return result;

  const lock = join(root, '.migrate.lock');
  if (!acquireMigrateLock(lock)) {
    // Another LIVE process is migrating this root — let it own the work.
    return result;
  }

  try {
    const claimed = new Set<string>();
    for (const name of names) {
      const dir = join(root, name);
      const cfg = readBotConfig(dir);
      if (!cfg) {
        result.skipped.push(name);
        continue;
      }
      const live = await getLiveOwner(dir);
      if (live) {
        blog.warn('[migrate] skip live legacy dir', { name, port: live.port });
        result.skipped.push(name);
        continue;
      }
      const target = join(root, cfg.botAppId);
      if (existsSync(target) || claimed.has(cfg.botAppId)) {
        blog.warn('[migrate] target exists / duplicate botAppId — leaving legacy dir', {
          name,
          botAppId: cfg.botAppId,
        });
        result.skipped.push(name);
        continue;
      }
      try {
        renameSync(dir, target);
        claimed.add(cfg.botAppId);
        result.migrated.push(`${name} -> ${cfg.botAppId}`);
        blog.info('[migrate] renamed legacy dir', { from: name, to: cfg.botAppId });
      } catch (err) {
        blog.warn('[migrate] rename failed', { name, err: (err as Error).message });
        result.skipped.push(name);
      }
    }
  } finally {
    try {
      unlinkSync(lock);
    } catch {
      /* ignore */
    }
  }
  if (result.migrated.length > 0) {
    blog.info('[migrate] legacy dirs migrated', { migrated: result.migrated, skipped: result.skipped });
  }
  return result;
}

// ---------------------------------------------------------------------------
// Bot selection (flag / single / interactive / headless)
// ---------------------------------------------------------------------------

const MIN_BOT_PREFIX = 3;

export type BotSelection = { onboarding: true } | { onboarding: false; bot: BotEntry };

function matchBots(bots: BotEntry[], flag: string): BotEntry[] {
  const f = flag.toLowerCase();
  return bots.filter(
    (b) =>
      b.botAppId.toLowerCase() === f ||
      b.botAppId.toLowerCase().startsWith(f) ||
      (b.displayName && b.displayName.toLowerCase() === f),
  );
}

/**
 * Decide which bot to run.
 *  - `botFlag` (>= 3 chars, prefix-matchable): unique match or throw with a list.
 *  - 0 bots: onboarding.
 *  - 1 bot: that one.
 *  - N bots + TTY: interactive prompt.
 *  - N bots + no TTY: hard error listing bots (never hang a service).
 */
export async function selectBot(args: {
  botFlag?: string;
  isTTY: boolean;
  bots: BotEntry[];
}): Promise<BotSelection> {
  const { bots } = args;
  const flag = args.botFlag?.trim();

  if (flag) {
    if (flag.length < MIN_BOT_PREFIX) {
      throw new Error(`--bot/TWIN_BOT '${flag}' is too short (need at least ${MIN_BOT_PREFIX} chars)`);
    }
    const matches = matchBots(bots, flag);
    if (matches.length === 0) {
      throw new Error(`no bot matches '${flag}'. Known bots: ${describeBots(bots) || '(none)'}`);
    }
    if (matches.length > 1) {
      throw new Error(`'${flag}' is ambiguous: ${describeBots(matches)}`);
    }
    return { onboarding: false, bot: matches[0] };
  }

  if (bots.length === 0) return { onboarding: true };
  if (bots.length === 1) return { onboarding: false, bot: bots[0] };

  if (!args.isTTY) {
    throw new Error(
      `multiple bots configured — pass --bot <id> or set TWIN_BOT. Known bots: ${describeBots(bots)}`,
    );
  }
  return { onboarding: false, bot: await promptSelect(bots) };
}

function promptSelect(bots: BotEntry[]): Promise<BotEntry> {
  const rl = createInterface({ input: process.stdin, output: process.stdout });
  // eslint-disable-next-line no-console
  console.log('Multiple bots configured:');
  bots.forEach((b, i) => {
    // eslint-disable-next-line no-console
    console.log(`  [${i + 1}] ${b.displayName || '(unnamed)'}  ${b.botAppId}`);
  });
  return new Promise<BotEntry>((resolveP, reject) => {
    const ask = (): void => {
      rl.question(`Select a bot [1-${bots.length}]: `, (answer) => {
        const n = Number.parseInt(answer.trim(), 10);
        if (Number.isInteger(n) && n >= 1 && n <= bots.length) {
          rl.close();
          resolveP(bots[n - 1]);
        } else {
          // eslint-disable-next-line no-console
          console.log('  invalid choice — try again (or Ctrl+C to quit).');
          ask();
        }
      });
    };
    rl.on('SIGINT', () => {
      rl.close();
      reject(new Error('selection cancelled'));
    });
    ask();
  });
}

// ---------------------------------------------------------------------------
// HTTP listen with port fallback
// ---------------------------------------------------------------------------

/** Can we bind `port` on the loopback interface right now? */
export function portFree(port: number): Promise<boolean> {
  return new Promise((res) => {
    const probe = createNetServer();
    probe.once('error', () => res(false));
    probe.once('listening', () => probe.close(() => res(true)));
    probe.listen(port, '127.0.0.1');
  });
}

/** Poll until `port` becomes bindable on loopback or `timeoutMs` elapses. */
export async function waitForPortFree(port: number, timeoutMs = 3000, intervalMs = 100): Promise<boolean> {
  const deadline = Date.now() + timeoutMs;
  for (;;) {
    if (await portFree(port)) return true;
    if (Date.now() >= deadline) return false;
    await new Promise((r) => setTimeout(r, intervalMs));
  }
}

/**
 * Pick the port a fanned-out `twin start --all` child should bind.
 *
 * A child only binds seconds into its boot, so letting several of them float
 * upward from the shared 7321 default makes the assignment a race: which bot
 * lands on which port depends on boot timing. Instead the PARENT picks a
 * distinct free port per bot up front — preferring the one that bot bound last
 * time, so ports stay stable across restarts — and passes it explicitly.
 * `assigned` carries the ports already handed out in this run.
 *
 * Returns null when nothing is free in the scan window; the child then falls
 * back to its own EADDRINUSE float — still correct, just nondeterministic.
 */
export async function pickStartPort(
  preferred: number | null,
  assigned: Set<number>,
  basePort = 7321,
  span = 40,
): Promise<number | null> {
  const candidates = preferred ? [preferred] : [];
  for (let p = basePort; p < basePort + span; p++) candidates.push(p);
  for (const port of candidates) {
    if (assigned.has(port)) continue;
    if (await portFree(port)) {
      assigned.add(port);
      return port;
    }
  }
  return null;
}

/**
 * Bind `app` to `startPort`, auto-incrementing on EADDRINUSE up to `maxTries`
 * times. Resolves with the http.Server and the ACTUAL bound port.
 */
export function listenWithFallback(
  app: Express,
  startPort: number,
  host: string,
  maxTries = 20,
  onPortBusy?: (port: number) => Promise<void> | void,
): Promise<{ server: Server; port: number }> {
  return new Promise((resolveP, reject) => {
    let port = startPort;
    let tries = 0;
    const tryListen = (): void => {
      const server = app.listen(port, host);
      const onListening = (): void => {
        server.off('error', onError);
        resolveP({ server, port });
      };
      const onError = (err: NodeJS.ErrnoException): void => {
        server.off('listening', onListening);
        try {
          server.close();
        } catch {
          /* ignore */
        }
        if (err.code === 'EADDRINUSE' && tries < maxTries) {
          void Promise.resolve()
            .then(() => onPortBusy?.(port))
            .then(
              () => {
                tries += 1;
                port += 1;
                setImmediate(tryListen);
              },
              reject,
            );
        } else {
          reject(err);
        }
      };
      server.once('listening', onListening);
      server.once('error', onError);
    };
    tryListen();
  });
}
