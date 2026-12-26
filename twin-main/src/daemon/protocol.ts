// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Shared v1 IPC types and per-dataRoot path/pipe/tunnel derivation for twin-daemon.
//
// Isolation rule: 1 dataRoot = 1 independent twin-daemon.
// Every daemon lock, IPC pipe/socket, machine config, and shared DevTunnel base ID
// is deterministically scoped to canonical(dataRoot) so different data folders
// (e.g. ~/.twin/data vs a dev/test folder) never interfere with one another.

import { createHash } from 'node:crypto';
import { realpathSync } from 'node:fs';
import { homedir, tmpdir } from 'node:os';
import { join, resolve } from 'node:path';

export const DAEMON_PROTOCOL_VERSION = 1;
export const MAX_PORTS_PER_SHARED_TUNNEL = 10;

export function canonicalDataRoot(dir: string, platform: NodeJS.Platform = process.platform): string {
  const resolved = resolve(dir);
  let canonical = resolved;
  try {
    canonical = realpathSync(resolved);
  } catch {
    /* directory may not exist yet — use resolved lexical path */
  }
  return platform === 'win32' ? canonical.toLowerCase() : canonical;
}

export function dataRootHash(dataRoot: string, platform: NodeJS.Platform = process.platform): string {
  return createHash('sha256').update(canonicalDataRoot(dataRoot, platform)).digest('hex');
}

export function defaultUserDataRoot(home: string = homedir()): string {
  return join(home, '.twin', 'data');
}

export function isDefaultUserDataRoot(
  dataRoot: string,
  opts: { home?: string; platform?: NodeJS.Platform } = {},
): boolean {
  const plat = opts.platform ?? process.platform;
  return canonicalDataRoot(dataRoot, plat) === canonicalDataRoot(defaultUserDataRoot(opts.home), plat);
}

/** Named Pipe on Windows, Unix Domain Socket on macOS/Linux (respecting 104-byte sun_path limit). */
export function daemonPipePath(
  dataRoot: string,
  opts: { platform?: NodeJS.Platform; tempDir?: string } = {},
): string {
  const plat = opts.platform ?? process.platform;
  const hash16 = dataRootHash(dataRoot, plat).slice(0, 16);
  if (plat === 'win32') {
    return `\\\\.\\pipe\\twin-daemon-${hash16}`;
  }
  const direct = join(resolve(dataRoot), '.daemon.sock');
  if (Buffer.byteLength(direct, 'utf8') <= 96) return direct;
  return join(opts.tempDir ?? tmpdir(), `twin-daemon-${hash16}.sock`);
}

export function daemonLockPath(dataRoot: string): string {
  return join(resolve(dataRoot), '.daemon.lock');
}

export interface DaemonCapabilities {
  devtunnel: boolean;
  autoUpdate: boolean;
  keepWarm: boolean;
  tokenBroker: boolean;
}

export function idleDevtunnelStatus(maxPorts: number = MAX_PORTS_PER_SHARED_TUNNEL): DaemonDevtunnelStatus {
  return {
    state: 'idle',
    tunnelId: null,
    cluster: null,
    partitionedAuth: false,
    user: null,
    maxPorts,
    ports: [],
    error: null,
    lastRestartAt: null,
  };
}

export interface DaemonLockRecord {
  pid: number;
  dataRoot: string;
  pipePath: string;
  version: string;
  startedAt: number;
}

export interface DaemonDevtunnelPortEntry {
  port: number;
  botAppId: string;
  ownerOid: string;
  portUri: string | null;
  hosted: boolean;
}

export interface DaemonDevtunnelStatus {
  state: 'idle' | 'starting' | 'ready' | 'unavailable' | 'error';
  tunnelId: string | null;
  cluster: string | null;
  partitionedAuth: boolean;
  user: string | null;
  maxPorts: number;
  ports: DaemonDevtunnelPortEntry[];
  error: string | null;
  lastRestartAt: number | null;
}

export interface DaemonBotActiveThread {
  conversationId: string;
  title: string;
  kind?: string;
  inFlight: boolean;
  pendingDepth: number;
  detail: string;
  consolePath: string | null;
  conversationUrl: string | null;
  teamsThreadUrl: string | null;
  currentTurnMessage: string | null;
  actorName: string | null;
  source: string | null;
  startedAt: number | null;
}

export interface DaemonBotProgression {
  totalXp: number;
  level: number;
  icons: string;
  rank: string;
  xpInLevel: number;
  xpForNextLevel: number;
  todayXp: number;
  dailyCap: number;
  updatedAt: number;
}

export interface DaemonBotRecord {
  botAppId: string;
  displayName: string;
  ownerOid: string | null;
  ownerUpn: string | null;
  dataDir: string;
  running: boolean;
  /** True when this live bot registered with the daemon (false for legacy pre-daemon processes). */
  daemonManaged?: boolean;
  pid: number | null;
  port: number | null;
  version: string | null;
  ready: boolean;
  busy: boolean;
  /** Active thread count reported by this bot's runtime (in-flight turns, busy workers, queued messages). */
  activeThreadCount?: number;
  /** Active threads currently running or queued on this bot. */
  activeThreads?: DaemonBotActiveThread[];
  /** Aggregate bot progression snapshot reported by this bot's /api/healthz. */
  progression?: DaemonBotProgression | null;
  /** Positive update-idle proof from bot /api/healthz (includes queues, schedules, 30s quiet window). Fails closed (false). */
  updateIdle?: boolean;
  updateIdleReason?: string | null;
  idleMs: number | null;
  relayConnected: boolean;
  tunnelUrl: string | null;
  tunnelId: string | null;
  devTunnelEnabled: boolean;
  autoStart: boolean;
  startedAt: number | null;
  lastSeenAt: number | null;
}

export interface DaemonHostMetrics {
  cpuPercent: number | null;
  cpuCores: number;
  loadAvg1m: number | null;
  memTotalBytes: number;
  memUsedBytes: number;
  memFreeBytes: number;
  memUsedPercent: number;
  diskLabel?: string | null;
  diskTotalBytes?: number | null;
  diskUsedBytes?: number | null;
  diskFreeBytes?: number | null;
  diskUsedPercent?: number | null;
  uptimeSec: number;
  processRssBytes?: number | null;
  sampledAt: number;
}

export interface DaemonHealthResponse {
  ok: true;
  protocolVersion: number;
  pid: number;
  version: string;
  dataRoot: string;
  pipePath: string;
  startedAt: number;
  uptimeMs: number;
  nodeVersion: string;
  platform: NodeJS.Platform;
  arch: string;
  botCount: number;
  runningBotCount: number;
  capabilities: DaemonCapabilities;
  devtunnel: DaemonDevtunnelStatus;
  metrics?: DaemonHostMetrics;
}

export interface DaemonRegisterBotRequest {
  botAppId: string;
  displayName?: string;
  ownerOid?: string;
  ownerUpn?: string;
  dataDir: string;
  pid: number;
  port: number;
  version?: string;
  devTunnelEnabled?: boolean;
}

export interface DaemonRegisterBotResponse {
  ok: true;
  daemonPid?: number;
  daemonStartedAt?: number;
  botAppId: string;
  port: number;
  tunnelId: string | null;
  tunnelUrl: string | null;
  partitionedAuth: boolean;
  devtunnelState: DaemonDevtunnelStatus['state'];
}

export interface DaemonUnregisterBotRequest {
  botAppId: string;
  pid?: number;
}

export interface DaemonConnectTokenResponse {
  ok: boolean;
  token: string | null;
  tunnelId: string | null;
  tunnelUrl: string | null;
  partitionedAuth: boolean;
  error?: string;
}

export interface DaemonDevtunnelClusterInfo {
  clusterId: string;
  azureLocation: string;
  uri: string;
  pingMs: number | null;
}

export interface DaemonDevtunnelProbeResponse {
  ok: true;
  currentTunnelId: string | null;
  currentCluster: string | null;
  clusters: DaemonDevtunnelClusterInfo[];
}

export interface DaemonDevtunnelSwitchRequest {
  ownerOid?: string;
  region?: string;
  tunnelId?: string;
  deleteOld?: boolean;
  recreate?: boolean;
}

export interface DaemonDevtunnelSwitchResponse {
  ok: true;
  previousTunnelId: string | null;
  tunnelId: string;
  cluster: string | null;
  deletedOld: boolean;
  devtunnel: DaemonDevtunnelStatus;
}

export interface DaemonMachineDiagnostics {
  ok: true;
  daemon: {
    pid: number;
    version: string;
    startedAt: number;
    uptimeMs: number;
    dataRoot: string;
    pipePath: string;
  };
  runtime: {
    nodeVersion: string;
    platform: NodeJS.Platform;
    arch: string;
    hostname: string;
  };
  bots: DaemonBotRecord[];
  capabilities: DaemonCapabilities;
  devtunnel: DaemonDevtunnelStatus;
  metrics?: DaemonHostMetrics;
}
