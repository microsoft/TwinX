// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Single assembly seam for optional twin-daemon capabilities.
//
// Core twin-daemon (protocol.ts, client.ts, machine-config.ts, server.ts, entry.ts)
// handles per-dataRoot IPC and bot lifecycle management with zero imports of
// optional extensions. In source-only TwinX OSS, `createDefaultDaemonExtensions`
// returns `{}` so capabilities report all optional extensions disabled.

import type { MachineConfig } from './machine-config.js';
import type {
  DaemonBotRecord,
  DaemonDevtunnelProbeResponse,
  DaemonDevtunnelStatus,
  DaemonDevtunnelSwitchRequest,
  DaemonDevtunnelSwitchResponse,
} from './protocol.js';

export interface DaemonDevtunnelExtension {
  seedConfiguredPorts(entries: Array<{ port: number; botAppId: string; ownerOid?: string | null }>): void;
  recordOptedOutPorts(entries: Array<{ port: number; botAppId?: string; ownerOid?: string | null }>): void;
  registerPort(input: { botAppId: string; port: number; ownerOid?: string | null }): Promise<{
    tunnelId: string | null;
    tunnelUrl: string | null;
    partitionedAuth: boolean;
    state: DaemonDevtunnelStatus['state'];
  }>;
  unregisterBot(botAppId: string): void;
  removeBot(botAppId: string, opts?: { ownerOid?: string | null; port?: number | null }): void;
  getStatus(ownerOid?: string | null): DaemonDevtunnelStatus;
  getPortUrl(port: number, ownerOid?: string | null): string | null;
  getConnectToken(ownerOid?: string | null): Promise<{ token: string | null; tunnelId: string | null; partitionedAuth: boolean }>;
  cleanupOrphanedPorts(ownerOid: string | null | undefined, keepPorts: Set<number>): Promise<{ removed: number[]; kept: number[] }>;
  reconnect(ownerOid?: string | null): Promise<DaemonDevtunnelStatus>;
  probeClusters(ownerOid?: string | null, opts?: { ping?: boolean }): Promise<DaemonDevtunnelProbeResponse>;
  switchTunnel(input: DaemonDevtunnelSwitchRequest): Promise<DaemonDevtunnelSwitchResponse>;
  stopAll(): void;
}

export interface DaemonTokenBrokerExtension {
  getToken(input: { ownerOid: string; tenantId: string; scope: string; forceRefresh?: boolean }): Promise<{ token: string; expiresOnTimestamp: number }>;
  invalidate(input: { ownerOid: string; tenantId: string; scope: string }): void;
  clear(): void;
}

export interface DaemonKeepWarmExtension {
  start(): Promise<void>;
  stop(): void;
  status(): Promise<unknown>;
}

export interface ExpectedUpdatePlan {
  version?: string;
  channel?: 'stable' | 'preview';
  botAppIds?: string[];
}

export interface DaemonUpdateStatus {
  supported: boolean;
  runningVersion: string;
  channel: 'stable' | 'preview';
  autoUpdate: boolean;
  targetVersion: string | null;
  updateAvailable: boolean;
  discoveryStatus: string;
  discoveryReason: string | null;
  phase: string;
  reason: string | null;
  error: string | null;
  canApply: boolean;
  mixedOwners: boolean;
  affectedBots: Array<{ botAppId: string; displayName: string; busy: boolean }>;
  busyBots: Array<{ botAppId: string; displayName: string }>;
}

export interface ApplyUpdateResult {
  ok: boolean;
  targetVersion: string;
  restartedCount: number;
  error?: string;
  planChanged?: boolean;
}

export interface DaemonUpdaterExtension {
  start(): void;
  stop(): void;
  tick(forceCheck?: boolean): Promise<void>;
  notifyConfigChanged(): void;
  getStatus(ownerOid?: string | null): Promise<DaemonUpdateStatus>;
  triggerCheck(ownerOid?: string | null): Promise<DaemonUpdateStatus>;
  applyNow(ownerOid?: string | null, expectedPlan?: ExpectedUpdatePlan): Promise<ApplyUpdateResult>;
}

export interface DaemonServerExtensions {
  devtunnel?: DaemonDevtunnelExtension;
  tokenBroker?: DaemonTokenBrokerExtension;
  keepWarm?: DaemonKeepWarmExtension;
  updater?: DaemonUpdaterExtension;
}

export interface DefaultDaemonExtensionsContext {
  dataRoot: string;
  pipePath: string;
  runningVersion: string;
  disableDevtunnel?: boolean;
  disableAutoUpdater?: boolean;
  devtunnelDeps?: unknown;
  tokenBrokerDeps?: unknown;
  updaterDeps?: unknown;
  getConfig: () => Promise<MachineConfig>;
  listBots: () => Promise<DaemonBotRecord[]>;
}

/**
 * Core-only extension assembly for source-only TwinX OSS: returns `{}` so
 * capabilities report `{ devtunnel: false, autoUpdate: false, keepWarm: false, tokenBroker: false }`.
 */
export function createDefaultDaemonExtensions(_ctx: DefaultDaemonExtensionsContext): DaemonServerExtensions {
  return {};
}
