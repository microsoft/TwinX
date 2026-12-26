// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Per-dataRoot twin-daemon HTTP-over-Named-Pipe/UDS v1 server.
//
// Strictly lightweight: uses only Node built-ins + pure helpers from bots/devtunnel.
// NEVER imports Copilot SDK, Express, or better-sqlite3.
//
// Isolation invariant: 1 dataRoot = 1 daemon (lock + pipe + Shared DevTunnel).
// Lifecycle invariant: starts silently on demand; exits automatically when the last
// active bot in this dataRoot stops; crashing/stopping the daemon never kills bots.

import { spawn } from 'node:child_process';
import {
  chmodSync,
  closeSync,
  existsSync,
  mkdirSync,
  openSync,
  readFileSync,
  unlinkSync,
  writeFileSync,
} from 'node:fs';
import { createServer, type IncomingMessage, type Server, type ServerResponse } from 'node:http';
import { hostname as osHostname } from 'node:os';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import {
  clearRuntime,
  isPidAlive,
  probePortOwner,
  readLastPort,
  readRuntime,
  scanBots,
} from '../bots.js';
import { getLogger } from '../log.js';
import { resolveSafeChild } from '../safe-path.js';
import { HostMetricsSampler } from './host-metrics.js';
import {
  createDefaultDaemonExtensions,
  type DaemonDevtunnelExtension,
  type DaemonServerExtensions,
  type DaemonTokenBrokerExtension,
  type DaemonUpdaterExtension,
} from './extensions.js';
import {
  loadOrMigrateMachineConfig,
  patchMachineConfig,
  type MachineConfigPatch,
} from './machine-config.js';
import {
  DAEMON_PROTOCOL_VERSION,
  daemonLockPath,
  daemonPipePath,
  idleDevtunnelStatus,
  type DaemonBotActiveThread,
  type DaemonBotProgression,
  type DaemonBotRecord,
  type DaemonCapabilities,
  type DaemonHealthResponse,
  type DaemonLockRecord,
  type DaemonMachineDiagnostics,
  type DaemonRegisterBotRequest,
  type DaemonRegisterBotResponse,
} from './protocol.js';

const log = getLogger('daemon-server');

const MAX_IPC_BODY_BYTES = 256 * 1024;
const LIVENESS_SWEEP_MS = 10_000;
const DEFAULT_STARTUP_GRACE_MS = 30_000;
const DEFAULT_EMPTY_EXIT_DELAY_MS = 1_500;

interface RegisteredBotState {
  botAppId: string;
  displayName: string;
  ownerOid: string | null;
  ownerUpn: string | null;
  dataDir: string;
  pid: number;
  port: number;
  version: string | null;
  devTunnelEnabled: boolean;
  registeredAt: number;
  lastSeenAt: number;
}

interface BotConfigSummary {
  botAppId: string;
  displayName: string;
  ownerOid: string | null;
  ownerUpn: string | null;
}

function readBotConfigSummary(dataDir: string): BotConfigSummary | null {
  try {
    const configPath = resolveSafeChild(dataDir, 'config.json');
    if (!configPath) return null;
    const raw = JSON.parse(readFileSync(configPath, 'utf8')) as {
      botAppId?: unknown;
      displayName?: unknown;
      ownerOid?: unknown;
      ownerUpn?: unknown;
    };
    if (typeof raw.botAppId !== 'string' || !raw.botAppId.trim()) return null;
    return {
      botAppId: raw.botAppId.trim(),
      displayName: typeof raw.displayName === 'string' ? raw.displayName : '',
      ownerOid: typeof raw.ownerOid === 'string' && raw.ownerOid.trim() ? raw.ownerOid.trim() : null,
      ownerUpn: typeof raw.ownerUpn === 'string' && raw.ownerUpn.trim() ? raw.ownerUpn.trim() : null,
    };
  } catch {
    return null;
  }
}

function readPackageVersion(): string {
  try {
    const pkgPath = resolve(dirname(fileURLToPath(import.meta.url)), '..', '..', 'package.json');
    const pkg = JSON.parse(readFileSync(pkgPath, 'utf8')) as { version?: string };
    return pkg.version ?? '0.0.0';
  } catch {
    return '0.0.0';
  }
}

function resolveTwinCliEntry(): string {
  return resolve(dirname(fileURLToPath(import.meta.url)), '..', 'index.js');
}

function readJsonBody<T>(req: IncomingMessage): Promise<T> {
  return new Promise<T>((resolveBody, rejectBody) => {
    const chunks: Buffer[] = [];
    let size = 0;
    req.on('data', (chunk: Buffer) => {
      size += chunk.length;
      if (size > MAX_IPC_BODY_BYTES) {
        rejectBody(Object.assign(new Error('IPC request body too large'), { status: 413 }));
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on('end', () => {
      const raw = Buffer.concat(chunks).toString('utf8').trim();
      if (!raw) {
        resolveBody({} as T);
        return;
      }
      try {
        resolveBody(JSON.parse(raw) as T);
      } catch {
        rejectBody(Object.assign(new Error('Invalid JSON body'), { status: 400 }));
      }
    });
    req.on('error', rejectBody);
  });
}

function sendJson(res: ServerResponse, status: number, body: unknown): void {
  const payload = Buffer.from(JSON.stringify(body), 'utf8');
  res.writeHead(status, {
    'content-type': 'application/json; charset=utf-8',
    'content-length': String(payload.length),
    'cache-control': 'no-store',
  });
  res.end(payload);
}

function ownerMatches(recordOwnerOid: string | null | undefined, requestedOwnerOid: string | null | undefined): boolean {
  if (!requestedOwnerOid) return true;
  if (!recordOwnerOid) return false;
  return recordOwnerOid.trim().toLowerCase() === requestedOwnerOid.trim().toLowerCase();
}

export interface StartDaemonOptions {
  dataRoot: string;
  pipePath?: string;
  disableDevtunnel?: boolean;
  disableAutoUpdater?: boolean;
  /** Optional explicit extension set (pass `{}` for Core-only bot management). Defaults to `createDefaultDaemonExtensions`. */
  extensions?: DaemonServerExtensions;
  /** Whether to scan legacy per-bot `local-overrides.json` when initializing `machine-config.json` (default: false in OSS). */
  migrateLegacyConfig?: boolean;
  devtunnelDeps?: Parameters<typeof createDefaultDaemonExtensions>[0]['devtunnelDeps'];
  tokenBrokerDeps?: Parameters<typeof createDefaultDaemonExtensions>[0]['tokenBrokerDeps'];
  updaterDeps?: Parameters<typeof createDefaultDaemonExtensions>[0]['updaterDeps'];
  autoExitOnEmpty?: boolean;
  startupGraceMs?: number;
  emptyExitDelayMs?: number;
  sweepIntervalMs?: number;
  cliEntry?: string;
  onAutoExit?: () => void;
}

export interface DaemonServerHandle {
  readonly dataRoot: string;
  readonly pipePath: string;
  readonly lockPath: string;
  readonly capabilities: DaemonCapabilities;
  readonly devtunnel?: DaemonDevtunnelExtension;
  readonly tokenBroker?: DaemonTokenBrokerExtension;
  readonly updater?: DaemonUpdaterExtension;
  stop(): Promise<void>;
}

function readDaemonLock(lockFile: string): DaemonLockRecord | null {
  try {
    return JSON.parse(readFileSync(lockFile, 'utf8')) as DaemonLockRecord;
  } catch {
    return null;
  }
}

function acquireDaemonLock(lockFile: string, record: DaemonLockRecord): void {
  mkdirSync(dirname(lockFile), { recursive: true });
  for (let attempt = 0; attempt < 2; attempt++) {
    try {
      const fd = openSync(lockFile, 'wx');
      try {
        writeFileSync(fd, JSON.stringify(record, null, 2) + '\n', 'utf8');
      } finally {
        closeSync(fd);
      }
      return;
    } catch (err) {
      if ((err as NodeJS.ErrnoException).code !== 'EEXIST') throw err;
      const existing = readDaemonLock(lockFile);
      if (existing && existing.pid !== process.pid && isPidAlive(existing.pid)) {
        throw new Error(`twin-daemon is already running for ${record.dataRoot} (pid ${existing.pid})`);
      }
      try { unlinkSync(lockFile); } catch { /* race with another process */ }
    }
  }
  throw new Error(`Failed to acquire daemon lock at ${lockFile}`);
}

function releaseDaemonLock(lockFile: string): void {
  try {
    const existing = readDaemonLock(lockFile);
    if (!existing || existing.pid === process.pid) unlinkSync(lockFile);
  } catch {
    /* already removed */
  }
}

function readBotDevTunnelEnabled(dataDir: string): boolean {
  let enabled = true;
  try {
    const configPath = resolveSafeChild(dataDir, 'config.json');
    if (configPath && existsSync(configPath)) {
      const cfg = JSON.parse(readFileSync(configPath, 'utf8')) as { devTunnel?: { enabled?: unknown } };
      if (cfg?.devTunnel && typeof cfg.devTunnel.enabled === 'boolean') enabled = cfg.devTunnel.enabled;
    }
  } catch { /* ignore */ }
  try {
    const ovPath = resolveSafeChild(dataDir, 'local-overrides.json');
    if (ovPath && existsSync(ovPath)) {
      const ov = JSON.parse(readFileSync(ovPath, 'utf8')) as { devTunnel?: { enabled?: unknown } };
      if (ov?.devTunnel && typeof ov.devTunnel.enabled === 'boolean') enabled = ov.devTunnel.enabled;
    }
  } catch { /* ignore */ }
  return enabled;
}

function sanitizeTeamsThreadUrl(raw: unknown): string | null {
  if (typeof raw !== 'string') return null;
  const trimmed = raw.trim();
  if (!trimmed) return null;
  try {
    const parsed = new URL(trimmed);
    if (parsed.protocol === 'https:' || parsed.protocol === 'http:') return parsed.toString();
  } catch { /* ignore */ }
  return null;
}

function sanitizeConversationUrl(port: number, consolePath: string | null): string | null {
  if (!consolePath) return null;
  const trimmed = consolePath.trim();
  if (!trimmed.startsWith('#/')) return null;
  return `http://127.0.0.1:${port}/${trimmed}`;
}

function normalizeActiveThreads(raw: unknown, port: number): DaemonBotActiveThread[] {
  if (!Array.isArray(raw)) return [];
  const out: DaemonBotActiveThread[] = [];
  for (const item of raw.slice(0, 50)) {
    if (!item || typeof item !== 'object') continue;
    const rec = item as Record<string, unknown>;
    const conversationId = typeof rec.conversationId === 'string' && rec.conversationId.trim()
      ? rec.conversationId.trim()
      : null;
    if (!conversationId) continue;
    const title = typeof rec.title === 'string' && rec.title.trim() ? rec.title.trim() : conversationId;
    const kind = typeof rec.kind === 'string' && rec.kind.trim() ? rec.kind.trim() : undefined;
    const inFlight = Boolean(rec.inFlight);
    const pendingDepth = typeof rec.pendingDepth === 'number' && Number.isFinite(rec.pendingDepth)
      ? Math.max(0, Math.floor(rec.pendingDepth))
      : 0;
    const detail = typeof rec.detail === 'string' && rec.detail.trim()
      ? rec.detail.trim()
      : (inFlight ? 'Active turn' : pendingDepth > 0 ? `${pendingDepth} queued` : 'Active');
    const consolePath = typeof rec.consolePath === 'string' && rec.consolePath.trim().startsWith('#/')
      ? rec.consolePath.trim()
      : null;
    const rawMsg = typeof rec.currentTurnMessage === 'string' ? rec.currentTurnMessage.trim() : '';
    const currentTurnMessage = rawMsg ? (rawMsg.length > 240 ? `${rawMsg.slice(0, 239)}…` : rawMsg) : null;
    const actorName = typeof rec.actorName === 'string' && rec.actorName.trim() ? rec.actorName.trim() : null;
    const source = typeof rec.source === 'string' && rec.source.trim() ? rec.source.trim() : null;
    const startedAt = typeof rec.startedAt === 'number' && Number.isFinite(rec.startedAt) ? rec.startedAt : null;
    out.push({
      conversationId,
      title,
      ...(kind ? { kind } : {}),
      inFlight,
      pendingDepth,
      detail,
      consolePath,
      conversationUrl: sanitizeConversationUrl(port, consolePath),
      teamsThreadUrl: sanitizeTeamsThreadUrl(rec.teamsThreadUrl),
      currentTurnMessage,
      actorName,
      source,
      startedAt,
    });
  }
  return out;
}

function normalizeProgression(raw: unknown): DaemonBotProgression | null {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return null;
  const p = raw as Record<string, unknown>;
  const nonNegInt = (v: unknown): number | null =>
    typeof v === 'number' && Number.isSafeInteger(v) && v >= 0 ? v : null;
  const totalXp = nonNegInt(p.totalXp);
  const level = nonNegInt(p.level);
  const xpInLevel = nonNegInt(p.xpInLevel);
  const xpForNextLevel = nonNegInt(p.xpForNextLevel);
  const todayXp = nonNegInt(p.todayXp);
  const dailyCap = nonNegInt(p.dailyCap);
  const updatedAt = nonNegInt(p.updatedAt);
  if (
    totalXp === null || level === null || xpInLevel === null
    || xpForNextLevel === null || xpForNextLevel < 1
    || todayXp === null || dailyCap === null || dailyCap < 1 || updatedAt === null
    || typeof p.icons !== 'string' || p.icons.length > 64
    || typeof p.rank !== 'string' || !p.rank.trim() || p.rank.length > 32
  ) {
    return null;
  }
  return {
    totalXp,
    level,
    icons: p.icons,
    rank: p.rank.trim(),
    xpInLevel,
    xpForNextLevel,
    todayXp,
    dailyCap,
    updatedAt,
  };
}

async function probeBotHealth(port: number, expectedBotAppId?: string | null): Promise<{
  botAppId: string | null;
  ready: boolean;
  busy: boolean;
  activeThreadCount: number;
  activeThreads: DaemonBotActiveThread[];
  progression: DaemonBotProgression | null;
  updateIdle: boolean;
  updateIdleReason: string | null;
  idleMs: number | null;
  relayConnected: boolean;
  version: string | null;
  pid: number | null;
} | null> {
  try {
    const res = await fetch(`http://127.0.0.1:${port}/api/healthz`, {
      signal: AbortSignal.timeout(1_200),
    });
    if (!res.ok) return null;
    const body = (await res.json()) as {
      ok?: boolean;
      botAppId?: unknown;
      ready?: boolean;
      busy?: boolean;
      activeThreadCount?: unknown;
      activeThreads?: unknown;
      progression?: unknown;
      updateIdle?: unknown;
      updateIdleReason?: unknown;
      idleMs?: number | null;
      relayConnected?: boolean;
      version?: string;
      pid?: number;
    };
    if (body?.ok !== true) return null;
    const actualBotId = typeof body.botAppId === 'string' && body.botAppId.trim() ? body.botAppId.trim() : null;
    // Strict identity guard: reject any response whose botAppId does not match the expected bot
    // so a different bot reusing a remembered port is never mistaken for this bot.
    if (expectedBotAppId) {
      if (!actualBotId || actualBotId.toLowerCase() !== expectedBotAppId.trim().toLowerCase()) {
        return null;
      }
    }
    const activeThreads = normalizeActiveThreads(body.activeThreads, port);
    const activeThreadCount = typeof body.activeThreadCount === 'number' && Number.isFinite(body.activeThreadCount)
      ? Math.max(activeThreads.length, Math.floor(body.activeThreadCount))
      : activeThreads.length;
    return {
      botAppId: actualBotId,
      ready: Boolean(body.ready),
      busy: Boolean(body.busy) || activeThreadCount > 0,
      activeThreadCount,
      activeThreads,
      progression: normalizeProgression(body.progression),
      updateIdle: body.updateIdle === true,
      updateIdleReason: typeof body.updateIdleReason === 'string' ? body.updateIdleReason : null,
      idleMs: typeof body.idleMs === 'number' ? body.idleMs : null,
      relayConnected: Boolean(body.relayConnected),
      version: typeof body.version === 'string' ? body.version : null,
      pid: typeof body.pid === 'number' ? body.pid : null,
    };
  } catch {
    return null;
  }
}

function sleep(ms: number): Promise<void> {
  return new Promise((r) => setTimeout(r, ms));
}

export async function startDaemonServer(opts: StartDaemonOptions): Promise<DaemonServerHandle> {
  const dataRoot = resolve(opts.dataRoot);
  const pipePath = opts.pipePath ?? daemonPipePath(dataRoot);
  const lockPath = daemonLockPath(dataRoot);
  const version = readPackageVersion();
  const startedAt = Date.now();
  const autoExitOnEmpty = opts.autoExitOnEmpty ?? true;
  const startupGraceMs = opts.startupGraceMs ?? DEFAULT_STARTUP_GRACE_MS;
  const emptyExitDelayMs = opts.emptyExitDelayMs ?? DEFAULT_EMPTY_EXIT_DELAY_MS;
  const cliEntry = opts.cliEntry ?? resolveTwinCliEntry();

  mkdirSync(dataRoot, { recursive: true });
  acquireDaemonLock(lockPath, {
    pid: process.pid,
    dataRoot,
    pipePath,
    version,
    startedAt,
  });

  // On POSIX, remove a stale socket file after lock acquisition proves no live owner.
  if (process.platform !== 'win32' && existsSync(pipePath)) {
    try { unlinkSync(pipePath); } catch { /* ignore */ }
  }

  const migrateLegacyOverrides = opts.migrateLegacyConfig === true;
  let machineConfig = await loadOrMigrateMachineConfig(dataRoot, { migrateLegacyOverrides });
  const metricsSampler = new HostMetricsSampler({ diskPath: dataRoot });
  metricsSampler.start(10_000);

  const registered = new Map<string, RegisteredBotState>();
  let everHadRegistration = false;
  let emptyExitTimer: NodeJS.Timeout | null = null;
  let closed = false;

  // Forward-declared so default extensions (such as Updater) can query the live bot list.
  let listBotsFn: () => Promise<DaemonBotRecord[]> = async () => [];

  const ext: DaemonServerExtensions = opts.extensions ?? createDefaultDaemonExtensions({
    dataRoot,
    pipePath,
    runningVersion: version,
    disableDevtunnel: opts.disableDevtunnel,
    disableAutoUpdater: opts.disableAutoUpdater,
    devtunnelDeps: opts.devtunnelDeps,
    tokenBrokerDeps: opts.tokenBrokerDeps,
    updaterDeps: opts.updaterDeps,
    getConfig: async () => {
      machineConfig = await loadOrMigrateMachineConfig(dataRoot, { migrateLegacyOverrides });
      return machineConfig;
    },
    listBots: () => listBotsFn(),
  });
  const devtunnel = opts.disableDevtunnel ? undefined : ext.devtunnel;
  const tokenBroker = ext.tokenBroker;
  const keepWarm = ext.keepWarm;
  const updater = ext.updater;
  const capabilities: DaemonCapabilities = {
    devtunnel: Boolean(devtunnel),
    autoUpdate: Boolean(updater),
    keepWarm: Boolean(keepWarm),
    tokenBroker: Boolean(tokenBroker),
  };

  if (keepWarm && machineConfig.keepWarm.enabled) {
    void keepWarm.start().catch((err) => log.warn('daemon keepWarm start failed', { err: (err as Error).message }));
  }

  // Pre-seed stopped configured bots' last ports into SharedDevtunnelManager so
  // multi-bot startup hits pre-registered ports on the first host launch, while
  // skipping any port currently held by a running legacy pre-daemon bot.
  if (devtunnel) {
    try {
      const initialBots = await scanBots(dataRoot);
      const seeds: Array<{ port: number; botAppId: string; ownerOid?: string | null }> = [];
      const optedOut: Array<{ port: number; ownerOid?: string | null }> = [];
      for (const bot of initialBots) {
        const rt = readRuntime(bot.dataDir);
        if (rt && isPidAlive(rt.pid)) continue; // Leave running legacy bot ports untouched
        const cfg = readBotConfigSummary(bot.dataDir);
        const lastPort = readLastPort(bot.dataDir);
        if (!readBotDevTunnelEnabled(bot.dataDir)) {
          if (lastPort && cfg) optedOut.push({ port: lastPort, ownerOid: cfg.ownerOid });
          continue; // Honor devTunnel.enabled = false opt-out
        }
        if (lastPort && cfg) {
          seeds.push({ port: lastPort, botAppId: cfg.botAppId, ownerOid: cfg.ownerOid });
        }
      }
      if (optedOut.length > 0) devtunnel.recordOptedOutPorts(optedOut);
      if (seeds.length > 0) devtunnel.seedConfiguredPorts(seeds);
    } catch (err) {
      log.warn('initial bot scan for port pre-seeding failed', { err: (err as Error).message });
    }
  }

  const cancelEmptyExit = (): void => {
    if (emptyExitTimer) {
      clearTimeout(emptyExitTimer);
      emptyExitTimer = null;
    }
  };

  const pruneDeadRegistrations = (): void => {
    for (const [botId, entry] of registered.entries()) {
      if (!isPidAlive(entry.pid)) {
        registered.delete(botId);
        devtunnel?.unregisterBot(botId);
      }
    }
  };

  const buildBotList = async (filterOwnerOid?: string | null): Promise<DaemonBotRecord[]> => {
    pruneDeadRegistrations();
    const diskBots = await scanBots(dataRoot);
    const byId = new Map<string, { dataDir: string; cfg: BotConfigSummary }>();

    for (const b of diskBots) {
      const cfg = readBotConfigSummary(b.dataDir) ?? {
        botAppId: b.botAppId,
        displayName: b.displayName,
        ownerOid: null,
        ownerUpn: null,
      };
      byId.set(cfg.botAppId.toLowerCase(), { dataDir: b.dataDir, cfg });
    }
    for (const reg of registered.values()) {
      const key = reg.botAppId.toLowerCase();
      if (!byId.has(key)) {
        byId.set(key, {
          dataDir: reg.dataDir,
          cfg: {
            botAppId: reg.botAppId,
            displayName: reg.displayName,
            ownerOid: reg.ownerOid,
            ownerUpn: reg.ownerUpn,
          },
        });
      }
    }

    const records = await Promise.all([...byId.values()].map(async ({ dataDir, cfg }): Promise<DaemonBotRecord | null> => {
      if (!ownerMatches(cfg.ownerOid, filterOwnerOid)) return null;
      const reg = registered.get(cfg.botAppId.toLowerCase()) ?? null;
      const rt = readRuntime(dataDir);
      let pid: number | null = reg?.pid ?? (rt && isPidAlive(rt.pid) ? rt.pid : null);
      let port: number | null = reg?.port ?? (pid && rt?.port ? rt.port : readLastPort(dataDir));
      let running = Boolean(pid && isPidAlive(pid));
      let ready = false;
      let busy = false;
      let activeThreadCount = 0;
      let activeThreads: DaemonBotActiveThread[] = [];
      let progression: DaemonBotProgression | null = null;
      let updateIdle = false;
      let updateIdleReason: string | null = null;
      let idleMs: number | null = null;
      let relayConnected = false;
      let botVersion: string | null = reg?.version ?? null;

      if (port) {
        const health = await probeBotHealth(port, cfg.botAppId);
        if (health) {
          running = true;
          pid = health.pid ?? pid;
          ready = health.ready;
          busy = health.busy;
          activeThreadCount = health.activeThreadCount;
          activeThreads = health.activeThreads;
          progression = health.progression;
          updateIdle = health.updateIdle;
          updateIdleReason = health.updateIdleReason;
          idleMs = health.idleMs;
          relayConnected = health.relayConnected;
          botVersion = health.version ?? botVersion;
        } else if (!reg && rt?.port === port) {
          // Verify with strict probePortOwner when not explicitly registered.
          const owner = await probePortOwner(port, dataDir, { expectedBotAppId: cfg.botAppId, expectedPid: rt.pid });
          running = Boolean(owner);
          if (!running) pid = null;
          else {
            updateIdle = false;
            updateIdleReason = 'Bot health probe did not confirm idle state';
          }
        } else if (reg && !isPidAlive(reg.pid)) {
          running = false;
          pid = null;
        } else if (running) {
          // Fail closed when a live registered bot's health probe fails or port identity mismatched.
          ready = false;
          busy = true;
          updateIdle = false;
          updateIdleReason = 'Bot health probe unavailable';
        }
      }

      let autoStart = false;
      try {
        const ovPath = resolveSafeChild(dataDir, 'local-overrides.json');
        if (ovPath && existsSync(ovPath)) {
          autoStart = (JSON.parse(readFileSync(ovPath, 'utf8')) as { autoStart?: unknown })?.autoStart === true;
        }
      } catch {
        /* ignore */
      }

      const effectiveDevTunnelEnabled = reg ? reg.devTunnelEnabled : readBotDevTunnelEnabled(dataDir);
      const dtStatus = devtunnel ? devtunnel.getStatus(cfg.ownerOid) : idleDevtunnelStatus();
      const tunnelUrl = devtunnel && effectiveDevTunnelEnabled && running && port
        ? devtunnel.getPortUrl(port, cfg.ownerOid)
        : null;

      return {
        botAppId: cfg.botAppId,
        displayName: cfg.displayName || reg?.displayName || cfg.botAppId.slice(0, 8),
        ownerOid: cfg.ownerOid,
        ownerUpn: cfg.ownerUpn,
        dataDir,
        running,
        daemonManaged: Boolean(running && reg),
        pid: running ? pid : null,
        port: running ? port : (readLastPort(dataDir) ?? null),
        version: botVersion,
        ready,
        busy,
        activeThreadCount: running ? activeThreadCount : 0,
        activeThreads: running ? activeThreads : [],
        progression: running ? progression : null,
        updateIdle,
        updateIdleReason,
        idleMs,
        relayConnected,
        tunnelUrl,
        tunnelId: tunnelUrl ? dtStatus.tunnelId : null,
        devTunnelEnabled: effectiveDevTunnelEnabled,
        autoStart,
        startedAt: running ? (reg?.registeredAt ?? rt?.startedAt ?? null) : null,
        lastSeenAt: reg?.lastSeenAt ?? null,
      };
    }));

    return records
      .filter((r): r is DaemonBotRecord => r !== null)
      .sort((a, b) => (a.displayName || a.botAppId).localeCompare(b.displayName || b.botAppId));
  };

  const findAuthorizedBot = async (
    botAppId: string,
    callerOwnerOid?: string | null,
  ): Promise<{ record: DaemonBotRecord } | { error: string; status: number }> => {
    const all = await buildBotList(null);
    const match = all.find((b) => b.botAppId.toLowerCase() === botAppId.trim().toLowerCase());
    if (!match) return { error: `Bot ${botAppId} not found in ${dataRoot}`, status: 404 };
    if (callerOwnerOid && !ownerMatches(match.ownerOid, callerOwnerOid)) {
      return { error: 'Forbidden: bot belongs to a different owner', status: 403 };
    }
    return { record: match };
  };

  const spawnDetachedBot = (bot: DaemonBotRecord): number | undefined => {
    const child = spawn(
      process.execPath,
      [cliEntry, 'start', '--data', bot.dataDir, '--data-root', dataRoot, '--no-open'],
      {
        detached: true,
        stdio: 'ignore',
        windowsHide: true,
        env: { ...process.env, TWIN_NO_OPEN: '1' },
      },
    );
    child.unref();
    return child.pid;
  };

  const stopBotGracefully = async (
    bot: DaemonBotRecord,
    optsStop: { ifIdle?: boolean; force?: boolean } = {},
  ): Promise<{ stopped: boolean; reason?: string }> => {
    if (!bot.running || !bot.pid) return { stopped: true, reason: 'already-stopped' };
    if (optsStop.ifIdle && (bot.busy || !bot.updateIdle)) {
      return { stopped: false, reason: bot.updateIdleReason || 'busy' };
    }

    let verifiedPid = bot.pid;
    if (bot.port && !optsStop.force) {
      // Verify the process listening on bot.port is genuinely this bot before calling prepare-stop or signaling.
      const health = await probeBotHealth(bot.port, bot.botAppId);
      if (health) {
        if (health.pid !== null && health.pid !== verifiedPid) {
          return {
            stopped: false,
            reason: `PID mismatch on port ${bot.port} (expected ${verifiedPid}, observed ${health.pid}); refusing to stop`,
          };
        }
        try {
          const res = await fetch(`http://127.0.0.1:${bot.port}/api/prepare-stop`, {
            method: 'POST',
            headers: { 'content-type': 'application/json' },
            body: JSON.stringify({ pid: verifiedPid, reason: 'daemon-stop' }),
            signal: AbortSignal.timeout(10_000),
          });
          if (!res.ok && res.status !== 404) {
            const detail = await res.text().catch(() => '');
            return {
              stopped: false,
              reason: `prepare-stop returned HTTP ${res.status}${detail ? `: ${detail}` : ''}`,
            };
          }
        } catch (err) {
          if (!isPidAlive(verifiedPid)) return { stopped: true };
          log.warn('prepare-stop call failed; proceeding with signal', { botAppId: bot.botAppId, err: (err as Error).message });
        }
      } else {
        // Port either closed or is owned by a different process; verify PID ownership before signaling.
        const rt = readRuntime(bot.dataDir);
        const reg = registered.get(bot.botAppId.toLowerCase());
        const pidOwned = (reg && reg.pid === verifiedPid) || (rt && rt.pid === verifiedPid);
        if (!pidOwned) {
          return {
            stopped: false,
            reason: `Could not verify bot ${bot.botAppId} owns port ${bot.port} or PID ${verifiedPid}; refusing to stop`,
          };
        }
      }
    }

    try { process.kill(verifiedPid, 'SIGTERM'); } catch { /* may already be dead */ }
    const deadline = Date.now() + 8_000;
    while (Date.now() < deadline && isPidAlive(verifiedPid)) {
      await sleep(150);
    }
    if (isPidAlive(verifiedPid) && optsStop.force) {
      try { process.kill(verifiedPid, 'SIGKILL'); } catch { /* ignore */ }
      await sleep(200);
    }
    const alive = isPidAlive(verifiedPid);
    if (!alive) {
      registered.delete(bot.botAppId.toLowerCase());
      devtunnel?.unregisterBot(bot.botAppId);
      const rt = readRuntime(bot.dataDir);
      if (rt && rt.pid === verifiedPid) clearRuntime(bot.dataDir);
    }
    return { stopped: !alive, reason: alive ? 'still-alive' : undefined };
  };

  listBotsFn = () => buildBotList(null);

  let stopHandle: (() => Promise<void>) | null = null;

  const maybeScheduleAutoExit = (): void => {
    if (!autoExitOnEmpty || closed) return;
    pruneDeadRegistrations();
    if (registered.size > 0) {
      cancelEmptyExit();
      return;
    }
    if (!everHadRegistration && Date.now() - startedAt < startupGraceMs) return;
    if (emptyExitTimer) return;
    emptyExitTimer = setTimeout(() => {
      emptyExitTimer = null;
      pruneDeadRegistrations();
      if (registered.size > 0 || closed) return;
      log.info('last bot stopped — shutting down twin-daemon automatically', { dataRoot });
      void stopHandle?.().then(() => opts.onAutoExit?.());
    }, emptyExitDelayMs);
    emptyExitTimer.unref?.();
  };

  const server: Server = createServer(async (req, res) => {
    const method = (req.method ?? 'GET').toUpperCase();
    const url = new URL(req.url ?? '/', 'http://twin-daemon.local');
    const path = url.pathname;
    const queryOwnerOid = url.searchParams.get('ownerOid') || undefined;

    try {
      if (method === 'GET' && path === '/v1/health') {
        pruneDeadRegistrations();
        const bots = await buildBotList(queryOwnerOid);
        const health: DaemonHealthResponse = {
          ok: true,
          protocolVersion: DAEMON_PROTOCOL_VERSION,
          pid: process.pid,
          version,
          dataRoot,
          pipePath,
          startedAt,
          uptimeMs: Date.now() - startedAt,
          nodeVersion: process.version,
          platform: process.platform,
          arch: process.arch,
          botCount: bots.length,
          runningBotCount: bots.filter((b) => b.running).length,
          capabilities,
          devtunnel: devtunnel ? devtunnel.getStatus(queryOwnerOid) : idleDevtunnelStatus(),
          metrics: metricsSampler.sample(),
        };
        sendJson(res, 200, health);
        return;
      }

      if (method === 'GET' && path === '/v1/bots') {
        const bots = await buildBotList(queryOwnerOid);
        sendJson(res, 200, { ok: true, bots });
        return;
      }

      if (method === 'POST' && path === '/v1/bots/register') {
        const body = await readJsonBody<DaemonRegisterBotRequest>(req);
        if (!body.botAppId || !body.dataDir || !Number.isInteger(body.pid) || !Number.isInteger(body.port)) {
          sendJson(res, 400, { ok: false, error: 'Missing required fields: botAppId, dataDir, pid, port' });
          return;
        }
        cancelEmptyExit();
        everHadRegistration = true;
        const key = body.botAppId.toLowerCase();
        const now = Date.now();
        const cfg = readBotConfigSummary(body.dataDir);
        const ownerOid = body.ownerOid ?? cfg?.ownerOid ?? null;
        const ownerUpn = body.ownerUpn ?? cfg?.ownerUpn ?? null;
        const displayName = body.displayName || cfg?.displayName || body.botAppId.slice(0, 8);
        const devTunnelEnabled = body.devTunnelEnabled !== false;

        registered.set(key, {
          botAppId: body.botAppId,
          displayName,
          ownerOid,
          ownerUpn,
          dataDir: body.dataDir,
          pid: body.pid,
          port: body.port,
          version: body.version ?? null,
          devTunnelEnabled,
          registeredAt: registered.get(key)?.registeredAt ?? now,
          lastSeenAt: now,
        });

        let tunnelInfo: { tunnelId: string | null; tunnelUrl: string | null; partitionedAuth: boolean; state: DaemonRegisterBotResponse['devtunnelState'] } = {
          tunnelId: null,
          tunnelUrl: null,
          partitionedAuth: false,
          state: 'idle',
        };
        if (devTunnelEnabled && devtunnel) {
          tunnelInfo = await devtunnel.registerPort({
            botAppId: body.botAppId,
            port: body.port,
            ownerOid,
          });
        } else if (!devTunnelEnabled && devtunnel) {
          // Permanently remove any pre-seeded or previously hosted port mapping on Azure and refresh host.
          devtunnel.removeBot(body.botAppId, { ownerOid, port: body.port });
        }

        const resp: DaemonRegisterBotResponse = {
          ok: true,
          daemonPid: process.pid,
          daemonStartedAt: startedAt,
          botAppId: body.botAppId,
          port: body.port,
          tunnelId: tunnelInfo.tunnelId,
          tunnelUrl: tunnelInfo.tunnelUrl,
          partitionedAuth: tunnelInfo.partitionedAuth,
          devtunnelState: tunnelInfo.state,
        };
        sendJson(res, 200, resp);
        return;
      }

      if (method === 'POST' && path === '/v1/bots/unregister') {
        const body = await readJsonBody<{ botAppId?: string; pid?: number }>(req);
        if (!body.botAppId) {
          sendJson(res, 400, { ok: false, error: 'Missing botAppId' });
          return;
        }
        const key = body.botAppId.toLowerCase();
        const existing = registered.get(key);
        if (!existing || body.pid == null || existing.pid === body.pid) {
          registered.delete(key);
          devtunnel?.unregisterBot(body.botAppId);
        }
        sendJson(res, 200, { ok: true });
        maybeScheduleAutoExit();
        return;
      }

      const botActionMatch = /^\/v1\/bots\/([^/]+)\/(start|stop|restart)$/.exec(path);
      if (method === 'POST' && botActionMatch) {
        const botAppId = decodeURIComponent(botActionMatch[1]);
        const action = botActionMatch[2] as 'start' | 'stop' | 'restart';
        const body = await readJsonBody<{ ownerOid?: string; ifIdle?: boolean; force?: boolean }>(req);
        const found = await findAuthorizedBot(botAppId, body.ownerOid);
        if ('error' in found) {
          sendJson(res, found.status, { ok: false, error: found.error });
          return;
        }
        const { record } = found;

        if (action === 'start') {
          if (record.running) {
            sendJson(res, 200, { ok: true, botAppId: record.botAppId, pid: record.pid ?? undefined, alreadyRunning: true });
            return;
          }
          cancelEmptyExit();
          const pid = spawnDetachedBot(record);
          sendJson(res, 200, { ok: true, botAppId: record.botAppId, pid, alreadyRunning: false });
          return;
        }

        if (action === 'stop') {
          const result = await stopBotGracefully(record, { ifIdle: body.ifIdle, force: body.force });
          sendJson(res, result.stopped ? 200 : 409, { ok: result.stopped, ...result });
          maybeScheduleAutoExit();
          return;
        }

        if (action === 'restart') {
          const stopResult = await stopBotGracefully(record, { ifIdle: body.ifIdle });
          if (!stopResult.stopped) {
            sendJson(res, 409, { ok: false, restarted: false, reason: stopResult.reason });
            return;
          }
          cancelEmptyExit();
          const pid = spawnDetachedBot(record);
          sendJson(res, 200, { ok: true, restarted: true, pid });
          return;
        }
      }

      if (method === 'GET' && path === '/v1/devtunnel') {
        sendJson(res, 200, { ok: true, enabled: capabilities.devtunnel, devtunnel: devtunnel ? devtunnel.getStatus(queryOwnerOid) : idleDevtunnelStatus() });
        return;
      }

      if (method === 'POST' && path === '/v1/devtunnel/connect-token') {
        if (!devtunnel) {
          sendJson(res, 501, { ok: false, token: null, tunnelId: null, tunnelUrl: null, partitionedAuth: false, error: 'Shared DevTunnel is disabled' });
          return;
        }
        const body = await readJsonBody<{ botAppId?: string; ownerOid?: string }>(req);
        if (!body.botAppId) {
          sendJson(res, 400, { ok: false, error: 'Missing botAppId' });
          return;
        }
        const found = await findAuthorizedBot(body.botAppId, body.ownerOid);
        if ('error' in found) {
          sendJson(res, found.status, { ok: false, token: null, tunnelId: null, tunnelUrl: null, partitionedAuth: false, error: found.error });
          return;
        }
        const tok = await devtunnel.getConnectToken(found.record.ownerOid);
        sendJson(res, 200, {
          ok: Boolean(tok.token),
          token: tok.token,
          tunnelId: tok.tunnelId,
          tunnelUrl: found.record.tunnelUrl,
          partitionedAuth: tok.partitionedAuth,
        });
        return;
      }

      if (method === 'POST' && path === '/v1/devtunnel/cleanup') {
        if (!devtunnel) {
          sendJson(res, 501, { ok: false, error: 'Shared DevTunnel is disabled' });
          return;
        }
        const body = await readJsonBody<{ ownerOid?: string }>(req);
        let targetOwner = body.ownerOid?.trim() || undefined;
        const allBots = await buildBotList(targetOwner);
        if (!targetOwner) {
          const owners = [...new Set(allBots.map((b) => b.ownerOid?.trim().toLowerCase()).filter(Boolean))] as string[];
          if (owners.length > 1) {
            sendJson(res, 400, { ok: false, error: 'Multiple owners are active in this daemon; pass --owner <ownerOid> to select which tunnel to clean up' });
            return;
          }
          targetOwner = owners[0];
        }
        const keepPorts = new Set<number>();
        for (const b of allBots) {
          if (b.port && b.devTunnelEnabled) keepPorts.add(b.port);
        }
        const result = await devtunnel.cleanupOrphanedPorts(targetOwner, keepPorts);
        sendJson(res, 200, { ok: true, ...result });
        return;
      }

      if (method === 'POST' && path === '/v1/devtunnel/reconnect') {
        if (!devtunnel) {
          sendJson(res, 501, { ok: false, error: 'Shared DevTunnel is disabled' });
          return;
        }
        const body = await readJsonBody<{ ownerOid?: string }>(req);
        const status = await devtunnel.reconnect(body.ownerOid);
        sendJson(res, 200, { ok: true, devtunnel: status });
        return;
      }

      if (method === 'GET' && path === '/v1/devtunnel/clusters') {
        if (!devtunnel) {
          sendJson(res, 501, { ok: false, error: 'Shared DevTunnel is disabled' });
          return;
        }
        const pingParam = url.searchParams.get('ping');
        const ping = pingParam !== '0' && pingParam !== 'false';
        const result = await devtunnel.probeClusters(queryOwnerOid, { ping });
        sendJson(res, 200, result);
        return;
      }

      if (method === 'POST' && path === '/v1/devtunnel/switch') {
        if (!devtunnel) {
          sendJson(res, 501, { ok: false, error: 'Shared DevTunnel is disabled' });
          return;
        }
        const body = await readJsonBody<{
          ownerOid?: string;
          region?: string;
          tunnelId?: string;
          deleteOld?: boolean;
          recreate?: boolean;
        }>(req);
        const result = await devtunnel.switchTunnel({
          ownerOid: body.ownerOid ?? queryOwnerOid,
          region: body.region,
          tunnelId: body.tunnelId,
          deleteOld: body.deleteOld === true,
          recreate: body.recreate === true,
        });
        sendJson(res, 200, result);
        return;
      }

      if (method === 'GET' && path === '/v1/machine/config') {
        machineConfig = await loadOrMigrateMachineConfig(dataRoot, { migrateLegacyOverrides });
        sendJson(res, 200, { ok: true, config: machineConfig });
        return;
      }

      if (method === 'PUT' && path === '/v1/machine/config') {
        const body = await readJsonBody<MachineConfigPatch>(req);
        if (body.updateChannel !== undefined && body.updateChannel !== 'stable' && body.updateChannel !== 'preview') {
          sendJson(res, 400, { ok: false, error: 'updateChannel must be stable or preview' });
          return;
        }
        machineConfig = await patchMachineConfig(dataRoot, body, { migrateLegacyOverrides });
        if (keepWarm && body.keepWarm?.enabled !== undefined) {
          if (machineConfig.keepWarm.enabled) void keepWarm.start().catch(() => {});
          else keepWarm.stop();
        }
        if (updater && (body.autoUpdate !== undefined || body.updateChannel !== undefined)) {
          updater.notifyConfigChanged();
        }
        sendJson(res, 200, { ok: true, config: machineConfig });
        return;
      }

      if (method === 'GET' && path === '/v1/keepwarm/status') {
        if (!keepWarm) {
          sendJson(res, 501, { ok: false, error: 'KeepWarm is disabled' });
          return;
        }
        sendJson(res, 200, await keepWarm.status());
        return;
      }

      if (method === 'PUT' && path === '/v1/keepwarm/config') {
        if (!keepWarm) {
          sendJson(res, 501, { ok: false, error: 'KeepWarm is disabled' });
          return;
        }
        const body = await readJsonBody<{ enabled?: unknown }>(req);
        if (typeof body.enabled !== 'boolean') {
          sendJson(res, 400, { ok: false, error: 'enabled must be a boolean' });
          return;
        }
        machineConfig = await patchMachineConfig(dataRoot, { keepWarm: { enabled: body.enabled } }, { migrateLegacyOverrides });
        if (body.enabled) await keepWarm.start();
        else keepWarm.stop();
        sendJson(res, 200, await keepWarm.status());
        return;
      }

      if (method === 'GET' && path === '/v1/update/status') {
        if (!updater) {
          sendJson(res, 200, { ok: true, enabled: false, update: null });
          return;
        }
        sendJson(res, 200, { ok: true, enabled: true, update: await updater.getStatus(queryOwnerOid) });
        return;
      }

      if (method === 'POST' && path === '/v1/update/check') {
        if (!updater) {
          sendJson(res, 501, { ok: false, error: 'Machine auto-update is disabled' });
          return;
        }
        const body = await readJsonBody<{ ownerOid?: string }>(req);
        const status = await updater.triggerCheck(body.ownerOid ?? queryOwnerOid);
        sendJson(res, 200, { ok: true, update: status });
        return;
      }

      if (method === 'POST' && path === '/v1/update/apply') {
        if (!updater) {
          sendJson(res, 501, { ok: false, error: 'Machine auto-update is disabled' });
          return;
        }
        const body = await readJsonBody<{
          ownerOid?: string;
          expectedPlan?: { version?: string; channel?: 'stable' | 'preview'; botAppIds?: string[] };
        }>(req);
        const result = await updater.applyNow(body.ownerOid ?? queryOwnerOid, body.expectedPlan);
        sendJson(res, result.ok ? 202 : 409, result);
        return;
      }

      if (method === 'POST' && path === '/v1/tokens/azure') {
        if (!tokenBroker) {
          sendJson(res, 501, { ok: false, error: 'Shared Azure CLI token broker is disabled' });
          return;
        }
        const body = await readJsonBody<{ ownerOid?: string; tenantId?: string; scope?: string; forceRefresh?: boolean }>(req);
        if (!body.ownerOid || !body.tenantId || !body.scope) {
          sendJson(res, 400, { ok: false, error: 'ownerOid, tenantId, and scope are required' });
          return;
        }
        const tok = await tokenBroker.getToken({
          ownerOid: body.ownerOid,
          tenantId: body.tenantId,
          scope: body.scope,
          forceRefresh: body.forceRefresh === true,
        });
        sendJson(res, 200, { ok: true, ...tok });
        return;
      }

      if (method === 'POST' && path === '/v1/tokens/invalidate') {
        if (!tokenBroker) {
          sendJson(res, 501, { ok: false, error: 'Shared Azure CLI token broker is disabled' });
          return;
        }
        const body = await readJsonBody<{ ownerOid?: string; tenantId?: string; scope?: string }>(req);
        if (!body.ownerOid || !body.tenantId || !body.scope) {
          sendJson(res, 400, { ok: false, error: 'ownerOid, tenantId, and scope are required' });
          return;
        }
        tokenBroker.invalidate({ ownerOid: body.ownerOid, tenantId: body.tenantId, scope: body.scope });
        sendJson(res, 200, { ok: true });
        return;
      }

      if (method === 'GET' && path === '/v1/machine/diagnostics') {
        const bots = await buildBotList(queryOwnerOid);
        const diag: DaemonMachineDiagnostics = {
          ok: true,
          daemon: {
            pid: process.pid,
            version,
            startedAt,
            uptimeMs: Date.now() - startedAt,
            dataRoot,
            pipePath,
          },
          runtime: {
            nodeVersion: process.version,
            platform: process.platform,
            arch: process.arch,
            hostname: osHostname(),
          },
          bots,
          capabilities,
          devtunnel: devtunnel ? devtunnel.getStatus(queryOwnerOid) : idleDevtunnelStatus(),
          metrics: metricsSampler.sample(),
        };
        sendJson(res, 200, diag);
        return;
      }

      if (method === 'POST' && path === '/v1/shutdown') {
        sendJson(res, 200, { ok: true });
        setImmediate(() => { void stopHandle?.().then(() => opts.onAutoExit?.()); });
        return;
      }

      sendJson(res, 404, { ok: false, error: `Unknown daemon IPC endpoint: ${method} ${path}` });
    } catch (err) {
      const rawStatus = (err as { status?: unknown })?.status;
      const status = typeof rawStatus === 'number' && Number.isInteger(rawStatus) && rawStatus >= 400 && rawStatus < 600
        ? rawStatus
        : 500;
      if (status >= 500) {
        log.error('daemon IPC handler failed', {
          method,
          path,
          status,
          err: (err as Error)?.message ?? String(err),
        });
        sendJson(res, status, { ok: false, error: 'Internal daemon error' });
      } else {
        const message = err instanceof Error && err.message ? err.message : 'Bad request';
        sendJson(res, status, { ok: false, error: message });
      }
    }
  });

  await new Promise<void>((resolveListen, rejectListen) => {
    const onErr = (err: Error) => {
      releaseDaemonLock(lockPath);
      rejectListen(err);
    };
    server.once('error', onErr);
    server.listen(pipePath, () => {
      server.removeListener('error', onErr);
      if (process.platform !== 'win32') {
        try {
          chmodSync(pipePath, 0o600);
        } catch (chmodErr) {
          server.close();
          try { unlinkSync(pipePath); } catch { /* ignore */ }
          releaseDaemonLock(lockPath);
          rejectListen(chmodErr as Error);
          return;
        }
      }
      resolveListen();
    });
  });

  const sweepTimer = setInterval(() => {
    pruneDeadRegistrations();
    maybeScheduleAutoExit();
  }, opts.sweepIntervalMs ?? LIVENESS_SWEEP_MS);
  sweepTimer.unref?.();

  let stoppingPromise: Promise<void> | null = null;
  const stop = (): Promise<void> => {
    if (stoppingPromise) return stoppingPromise;
    stoppingPromise = (async () => {
      closed = true;
      cancelEmptyExit();
      clearInterval(sweepTimer);
      metricsSampler.stop();
      updater?.stop();
      keepWarm?.stop();
      tokenBroker?.clear();
      devtunnel?.stopAll();
      await new Promise<void>((resolveClose) => {
        server.close(() => resolveClose());
      });
      if (process.platform !== 'win32' && existsSync(pipePath)) {
        try { unlinkSync(pipePath); } catch { /* ignore */ }
      }
      releaseDaemonLock(lockPath);
    })();
    return stoppingPromise;
  };
  stopHandle = stop;

  log.info('twin-daemon listening', { pid: process.pid, dataRoot, pipePath, version, capabilities });
  return { dataRoot, pipePath, lockPath, capabilities, devtunnel, tokenBroker, updater, stop };
}
