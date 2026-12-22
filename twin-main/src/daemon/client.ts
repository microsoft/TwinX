// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Lightweight v1 IPC client + auto-spawner for twin-daemon.
//
// Used by twin-main bots (startup registration, Shared DevTunnel adapter,
// Console /api/machine/* proxy) and CLI commands. Speaks HTTP over Windows
// Named Pipe or POSIX UDS using Node's built-in `node:http`.

import { spawn } from 'node:child_process';
import { existsSync } from 'node:fs';
import { request as httpRequest } from 'node:http';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { getLogger } from '../log.js';

/** Structural handle matching DevtunnelHostHandle without coupling Core client.ts to devtunnel.ts. */
export interface DaemonTunnelHandle {
  readonly tunnelId: string;
  getUrl(): string | null;
  isPartitionedAuthEnabled(): boolean;
  getConnectToken(): Promise<string | null>;
  stop(): void;
}
import {
  daemonPipePath,
  type DaemonBotRecord,
  type DaemonConnectTokenResponse,
  type DaemonDevtunnelProbeResponse,
  type DaemonDevtunnelStatus,
  type DaemonDevtunnelSwitchRequest,
  type DaemonDevtunnelSwitchResponse,
  type DaemonHealthResponse,
  type DaemonMachineDiagnostics,
  type DaemonRegisterBotRequest,
  type DaemonRegisterBotResponse,
} from './protocol.js';

const log = getLogger('daemon-client');

export interface DaemonClientOptions {
  timeoutMs?: number;
  pipePath?: string;
}

export class DaemonClient {
  readonly pipePath: string;
  private readonly timeoutMs: number;

  constructor(readonly dataRoot: string, opts: DaemonClientOptions = {}) {
    this.pipePath = opts.pipePath ?? daemonPipePath(dataRoot);
    this.timeoutMs = opts.timeoutMs ?? 5_000;
  }

  request<T>(method: string, path: string, body?: unknown, timeoutMs?: number): Promise<T> {
    return new Promise<T>((resolve, reject) => {
      const payload = body !== undefined ? Buffer.from(JSON.stringify(body), 'utf8') : null;
      const req = httpRequest(
        {
          socketPath: this.pipePath,
          agent: false,
          path,
          method,
          headers: payload
            ? { 'content-type': 'application/json', 'content-length': String(payload.length) }
            : { accept: 'application/json' },
          timeout: timeoutMs ?? this.timeoutMs,
        },
        (res) => {
          const chunks: Buffer[] = [];
          res.on('data', (chunk: Buffer) => chunks.push(chunk));
          res.on('end', () => {
            const raw = Buffer.concat(chunks).toString('utf8');
            let parsed: unknown = null;
            if (raw.length > 0) {
              try {
                parsed = JSON.parse(raw);
              } catch {
                parsed = { raw };
              }
            }
            const status = res.statusCode ?? 0;
            if (status >= 200 && status < 300) {
              resolve(parsed as T);
            } else {
              const errMsg = (parsed && typeof parsed === 'object' && 'error' in parsed && typeof (parsed as { error?: unknown }).error === 'string')
                ? (parsed as { error: string }).error
                : `Daemon IPC ${method} ${path} failed with HTTP ${status}`;
              const err = new Error(errMsg) as Error & { status?: number; body?: unknown };
              err.status = status;
              err.body = parsed;
              reject(err);
            }
          });
        },
      );
      req.on('timeout', () => {
        req.destroy(new Error(`Daemon IPC timeout (${method} ${path})`));
      });
      req.on('error', reject);
      if (payload) req.write(payload);
      req.end();
    });
  }

  health(): Promise<DaemonHealthResponse> {
    return this.request<DaemonHealthResponse>('GET', '/v1/health');
  }

  async isAlive(): Promise<boolean> {
    try {
      const res = await this.health();
      return res?.ok === true;
    } catch {
      return false;
    }
  }

  listBots(ownerOid?: string): Promise<{ ok: true; bots: DaemonBotRecord[] }> {
    const qs = ownerOid ? `?ownerOid=${encodeURIComponent(ownerOid)}` : '';
    return this.request('GET', `/v1/bots${qs}`);
  }

  registerBot(input: DaemonRegisterBotRequest): Promise<DaemonRegisterBotResponse> {
    return this.request('POST', '/v1/bots/register', input, 15_000);
  }

  unregisterBot(botAppId: string, pid: number = process.pid): Promise<{ ok: true }> {
    return this.request('POST', '/v1/bots/unregister', { botAppId, pid });
  }

  startBot(botAppId: string, ownerOid?: string): Promise<{ ok: true; botAppId: string; pid?: number; alreadyRunning?: boolean }> {
    return this.request('POST', `/v1/bots/${encodeURIComponent(botAppId)}/start`, { ownerOid }, 15_000);
  }

  stopBot(botAppId: string, opts: { ownerOid?: string; ifIdle?: boolean; force?: boolean } = {}): Promise<{ ok: true; stopped: boolean; reason?: string }> {
    return this.request('POST', `/v1/bots/${encodeURIComponent(botAppId)}/stop`, opts, 20_000);
  }

  restartBot(botAppId: string, opts: { ownerOid?: string; ifIdle?: boolean } = {}): Promise<{ ok: true; restarted: boolean; reason?: string }> {
    return this.request('POST', `/v1/bots/${encodeURIComponent(botAppId)}/restart`, opts, 25_000);
  }

  getDevtunnelStatus(ownerOid?: string): Promise<{ ok: true; devtunnel: DaemonDevtunnelStatus }> {
    const qs = ownerOid ? `?ownerOid=${encodeURIComponent(ownerOid)}` : '';
    return this.request('GET', `/v1/devtunnel${qs}`);
  }

  getDevtunnelConnectToken(botAppId: string, ownerOid?: string): Promise<DaemonConnectTokenResponse> {
    return this.request('POST', '/v1/devtunnel/connect-token', { botAppId, ownerOid }, 15_000);
  }

  cleanupDevtunnelPorts(ownerOid?: string): Promise<{ ok: true; removed: number[]; kept: number[] }> {
    return this.request('POST', '/v1/devtunnel/cleanup', { ownerOid }, 20_000);
  }

  reconnectDevtunnel(ownerOid?: string): Promise<{ ok: true; devtunnel: DaemonDevtunnelStatus }> {
    return this.request('POST', '/v1/devtunnel/reconnect', { ownerOid }, 15_000);
  }

  probeDevtunnelClusters(ownerOid?: string, opts: { ping?: boolean } = {}): Promise<DaemonDevtunnelProbeResponse> {
    const params = new URLSearchParams();
    if (ownerOid) params.set('ownerOid', ownerOid);
    if (opts.ping === false) params.set('ping', '0');
    const qs = params.toString() ? `?${params.toString()}` : '';
    return this.request<DaemonDevtunnelProbeResponse>('GET', `/v1/devtunnel/clusters${qs}`, undefined, 35_000);
  }

  switchDevtunnel(input: DaemonDevtunnelSwitchRequest): Promise<DaemonDevtunnelSwitchResponse> {
    return this.request<DaemonDevtunnelSwitchResponse>('POST', '/v1/devtunnel/switch', input, 60_000);
  }

  getDiagnostics(ownerOid?: string): Promise<DaemonMachineDiagnostics> {
    const qs = ownerOid ? `?ownerOid=${encodeURIComponent(ownerOid)}` : '';
    return this.request('GET', `/v1/machine/diagnostics${qs}`, undefined, 10_000);
  }

  getMachineConfig(): Promise<{ ok: true; config: import('./machine-config.js').MachineConfig }> {
    return this.request('GET', '/v1/machine/config');
  }

  patchMachineConfig(patch: import('./machine-config.js').MachineConfigPatch): Promise<{ ok: true; config: import('./machine-config.js').MachineConfig }> {
    return this.request('PUT', '/v1/machine/config', patch);
  }

  getKeepWarmStatus(): Promise<Record<string, unknown>> {
    return this.request('GET', '/v1/keepwarm/status');
  }

  setKeepWarmEnabled(enabled: boolean): Promise<Record<string, unknown>> {
    return this.request('PUT', '/v1/keepwarm/config', { enabled });
  }

  getUpdateStatus(ownerOid?: string): Promise<{ ok: true; enabled?: boolean; update: Record<string, unknown> | null }> {
    const qs = ownerOid ? `?ownerOid=${encodeURIComponent(ownerOid)}` : '';
    return this.request('GET', `/v1/update/status${qs}`, undefined, 15_000);
  }

  checkUpdate(ownerOid?: string): Promise<{ ok: true; update: Record<string, unknown> | null }> {
    return this.request('POST', '/v1/update/check', ownerOid ? { ownerOid } : {}, 20_000);
  }

  applyUpdate(
    ownerOid?: string,
    expectedPlan?: { version?: string; channel?: 'stable' | 'preview'; botAppIds?: string[] },
  ): Promise<{ ok: boolean; targetVersion: string; restartedCount: number; error?: string; planChanged?: boolean }> {
    const body: Record<string, unknown> = {};
    if (ownerOid) body.ownerOid = ownerOid;
    if (expectedPlan) body.expectedPlan = expectedPlan;
    return this.request('POST', '/v1/update/apply', body, 120_000);
  }

  getAzureToken(input: { ownerOid: string; tenantId: string; scope: string; forceRefresh?: boolean }): Promise<{ ok: true; token: string; expiresOnTimestamp: number }> {
    // Serialized multi-bot / multi-relay cold starts can queue several `az`
    // invocations behind each other; match the per-call Azure CLI timeout so
    // queued bots do not fall back prematurely and race locally.
    return this.request('POST', '/v1/tokens/azure', input, 60_000);
  }

  invalidateAzureToken(input: { ownerOid: string; tenantId: string; scope: string }): Promise<{ ok: true }> {
    return this.request('POST', '/v1/tokens/invalidate', input);
  }

  shutdown(): Promise<{ ok: true }> {
    return this.request('POST', '/v1/shutdown');
  }
}

function resolveDaemonEntryScript(): string | null {
  const here = dirname(fileURLToPath(import.meta.url));
  const jsCandidate = join(here, 'entry.js');
  if (existsSync(jsCandidate)) return jsCandidate;
  return null;
}

function sleep(ms: number): Promise<void> {
  return new Promise((r) => setTimeout(r, ms));
}

export interface EnsureDaemonOptions {
  pipePath?: string;
  entryScript?: string;
  waitMs?: number;
  disableDevtunnel?: boolean;
}

/**
 * Ensure the per-dataRoot twin-daemon is running and reachable over its IPC pipe.
 * Transparently spawns a detached daemon process when none is running.
 */
export async function ensureDaemonRunning(
  dataRoot: string,
  opts: EnsureDaemonOptions = {},
): Promise<DaemonClient | null> {
  const client = new DaemonClient(dataRoot, { pipePath: opts.pipePath });
  if (await client.isAlive()) return client;

  const entry = opts.entryScript ?? resolveDaemonEntryScript();
  if (!entry) {
    log.warn('daemon entry script not found; skipping daemon spawn');
    return null;
  }

  const args = [entry, '--data-root', dataRoot];
  if (opts.disableDevtunnel) args.push('--disable-devtunnel');

  try {
    const child = spawn(process.execPath, args, {
      detached: true,
      stdio: 'ignore',
      windowsHide: true,
      env: { ...process.env },
    });
    child.unref();
  } catch (err) {
    log.warn('failed to spawn twin-daemon', { dataRoot, err: (err as Error).message });
    return null;
  }

  const deadline = Date.now() + (opts.waitMs ?? 6_000);
  while (Date.now() < deadline) {
    await sleep(100);
    if (await client.isAlive()) return client;
  }
  log.warn('twin-daemon did not become ready in time', { dataRoot, pipePath: client.pipePath });
  return null;
}

export interface DaemonDevtunnelAdapterOpts {
  client: DaemonClient;
  botAppId: string;
  displayName?: string;
  ownerOid?: string;
  ownerUpn?: string;
  dataDir: string;
  port: number;
  version?: string;
  devTunnelEnabled: boolean;
  onUrl: (url: string | null, tunnelId: string) => void;
  pollIntervalMs?: number;
  heartbeatIntervalMs?: number;
}

export interface DaemonBotSession {
  handle: DaemonTunnelHandle | null;
  unregister: () => Promise<void>;
}

/**
 * Register a bot with its dataRoot daemon and expose a DevtunnelHostHandle backed
 * by the daemon's Shared DevTunnel. Stopping this handle unregisters ONLY this bot
 * without interrupting sibling bots' shared tunnel.
 */
export async function attachBotToDaemon(opts: DaemonDevtunnelAdapterOpts): Promise<DaemonBotSession> {
  const reg = await opts.client.registerBot({
    botAppId: opts.botAppId,
    displayName: opts.displayName,
    ownerOid: opts.ownerOid,
    ownerUpn: opts.ownerUpn,
    dataDir: opts.dataDir,
    pid: process.pid,
    port: opts.port,
    version: opts.version,
    devTunnelEnabled: opts.devTunnelEnabled,
  });

  let currentUrl: string | null = reg.tunnelUrl;
  let currentTunnelId: string = reg.tunnelId ?? '';
  let partitionedAuth = reg.partitionedAuth;
  let lastDaemonPid: number | null = reg.daemonPid ?? null;
  let lastDaemonStartedAt: number | null = reg.daemonStartedAt ?? null;
  let stopped = false;
  let pollTimer: NodeJS.Timeout | null = null;

  const reregister = async (): Promise<void> => {
    if (stopped) return;
    const again = await opts.client.registerBot({
      botAppId: opts.botAppId,
      displayName: opts.displayName,
      ownerOid: opts.ownerOid,
      ownerUpn: opts.ownerUpn,
      dataDir: opts.dataDir,
      pid: process.pid,
      port: opts.port,
      version: opts.version,
      devTunnelEnabled: opts.devTunnelEnabled,
    });
    if (typeof again.daemonPid === 'number') lastDaemonPid = again.daemonPid;
    if (typeof again.daemonStartedAt === 'number') lastDaemonStartedAt = again.daemonStartedAt;
    if (opts.devTunnelEnabled) {
      notifyIfChanged(again.tunnelUrl, again.tunnelId ?? currentTunnelId, again.partitionedAuth);
    }
  };

  const notifyIfChanged = (nextUrl: string | null, nextTunnelId: string, nextPartitioned: boolean): void => {
    partitionedAuth = nextPartitioned;
    if (nextTunnelId) currentTunnelId = nextTunnelId;
    if (nextUrl !== currentUrl) {
      currentUrl = nextUrl;
      if (currentTunnelId) {
        try {
          opts.onUrl(currentUrl, currentTunnelId);
        } catch (err) {
          log.warn('daemon devtunnel onUrl callback threw', { err: (err as Error).message });
        }
      }
    }
  };

  if (opts.devTunnelEnabled && currentUrl && currentTunnelId) {
    try {
      opts.onUrl(currentUrl, currentTunnelId);
    } catch (err) {
      log.warn('daemon devtunnel initial onUrl callback threw', { err: (err as Error).message });
    }
  }

  const poll = async (): Promise<void> => {
    if (stopped) return;
    try {
      const health = await opts.client.health();
      // Detect daemon replacement without bot restart (PID or startedAt changed, or fresh empty daemon):
      // re-register immediately for BOTH DevTunnel-enabled and DevTunnel-disabled bots.
      const daemonReplaced = (lastDaemonPid !== null && health.pid !== lastDaemonPid)
        || (lastDaemonStartedAt !== null && health.startedAt !== lastDaemonStartedAt)
        || health.runningBotCount === 0;
      if (daemonReplaced) {
        await reregister();
        return;
      }
      if (lastDaemonPid === null) lastDaemonPid = health.pid;
      if (lastDaemonStartedAt === null) lastDaemonStartedAt = health.startedAt;

      if (!opts.devTunnelEnabled) return;
      const { devtunnel } = await opts.client.getDevtunnelStatus(opts.ownerOid);
      const entry = devtunnel.ports.find((p) => p.port === opts.port || p.botAppId === opts.botAppId);
      if (!entry && health.capabilities?.devtunnel !== false) {
        await reregister();
        return;
      }
      const nextUrl = devtunnel.state === 'ready' && entry?.portUri ? entry.portUri : null;
      notifyIfChanged(nextUrl, devtunnel.tunnelId ?? currentTunnelId, devtunnel.partitionedAuth);
    } catch {
      // Daemon might be restarting — clear URL briefly so relay fallback stays responsive,
      // and mark lastDaemonPid null so recovery triggers immediate re-registration.
      lastDaemonPid = -1;
      if (opts.devTunnelEnabled && currentUrl !== null) {
        currentUrl = null;
        if (currentTunnelId) {
          try { opts.onUrl(null, currentTunnelId); } catch { /* ignore */ }
        }
      }
      try {
        if (!stopped && await opts.client.isAlive()) {
          await reregister();
        }
      } catch {
        /* retry next tick */
      }
    }
  };

  const intervalMs = opts.devTunnelEnabled
    ? (opts.pollIntervalMs ?? 3_000)
    : (opts.heartbeatIntervalMs ?? opts.pollIntervalMs ?? 10_000);
  pollTimer = setInterval(() => { void poll(); }, intervalMs);
  pollTimer.unref?.();
  if (opts.devTunnelEnabled) {
    setTimeout(() => { void poll(); }, 800).unref?.();
  }

  const unregister = async (): Promise<void> => {
    if (stopped) return;
    stopped = true;
    if (pollTimer) {
      clearInterval(pollTimer);
      pollTimer = null;
    }
    try {
      await opts.client.unregisterBot(opts.botAppId, process.pid);
    } catch {
      /* daemon already stopped */
    }
  };

  const handle: DaemonTunnelHandle | null = opts.devTunnelEnabled
    ? {
        get tunnelId() { return currentTunnelId; },
        getUrl: () => currentUrl,
        isPartitionedAuthEnabled: () => partitionedAuth,
        getConnectToken: async () => {
          if (stopped || !currentUrl) return null;
          try {
            const resp = await opts.client.getDevtunnelConnectToken(opts.botAppId, opts.ownerOid);
            return resp.ok ? resp.token : null;
          } catch {
            return null;
          }
        },
        stop: () => { void unregister(); },
      }
    : null;

  return { handle, unregister };
}
