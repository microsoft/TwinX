// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { execFile as nodeExecFile } from 'node:child_process';

/**
 * Core Windows services for Microsoft Entra Global Secure Access (GSA) client.
 * Reference: Microsoft Learn — Windows Global Secure Access Client health check.
 */
export const WINDOWS_GSA_CORE_SERVICES = [
  'GlobalSecureAccessEngineService',
  'GlobalSecureAccessTunnelingService',
] as const;

export const WINDOWS_DEVBOX_AGENT_SERVICE = 'Microsoft Dev Box Agent';

export type GsaProbeState = 'not-installed' | 'not-applicable' | 'stopped' | 'running' | 'unknown';

export interface GsaConnectivityHint {
  installed: boolean;
  state: GsaProbeState;
  hint: string | null;
}

export interface GsaProbeOptions {
  platform?: NodeJS.Platform;
  now?: () => number;
  cacheTtlMs?: number;
  timeoutMs?: number;
  forceRefresh?: boolean;
  execFile?: (
    file: string,
    args: readonly string[],
    options: { timeout: number; windowsHide: boolean },
  ) => Promise<{ stdout: string; stderr: string }>;
}

export const GSA_STOPPED_HINT =
  'Global Secure Access (GSA) is installed on this machine, but its Windows service is not running — start or sign in to GSA and retry.';

export const GSA_RUNNING_ADVISORY_HINT =
  'Global Secure Access (GSA) is installed on this machine — verify GSA is not paused or signed out, then retry.';

const DEFAULT_CACHE_TTL_MS = 15_000;
const DEFAULT_EXEC_TIMEOUT_MS = 1_500;

const NON_TRANSPORT_REASON_EXACT = new Set([
  'INVALID_TOKEN',
  'NOT_OWNER',
  'OIDC_DISABLED',
  'OIDC_POLICY_REJECTED',
  'MISSING_SCOPE',
  'AUTH_UNAVAILABLE',
  'AUTH_POLICY_CHANGED',
  'io client disconnect',
  'io server disconnect',
]);

const NON_TRANSPORT_PREFIXES = [
  'kicked:',
  'sign-in required:',
];

/**
 * Returns true when a disconnect reason or connect error represents a
 * transport/network failure (rather than an auth/policy rejection or
 * intentional shutdown). Only transport failures should surface a GSA hint.
 */
export function isTransportConnectError(reasonOrError: string | null | undefined): boolean {
  if (typeof reasonOrError !== 'string') return false;
  const trimmed = reasonOrError.trim();
  if (!trimmed) return false;
  if (NON_TRANSPORT_REASON_EXACT.has(trimmed)) return false;
  const lower = trimmed.toLowerCase();
  if (NON_TRANSPORT_PREFIXES.some((prefix) => lower.startsWith(prefix))) return false;
  if (/\b(401|403|unauthorized|forbidden)\b/.test(lower)) return false;
  return true;
}

/**
 * Parse `sc.exe query <service>` output.
 * Returns:
 * - `'running'` when STATE code is 4 (RUNNING, locale-independent numeric code)
 * - `'stopped'` when STATE is present with any non-4 code
 * - `'not-installed'` when service does not exist (error 1060)
 * - `'unknown'` on unparseable output
 */
export function parseScQueryOutput(stdout: string, stderr = ''): 'running' | 'stopped' | 'not-installed' | 'unknown' {
  const combined = `${stdout}\n${stderr}`;
  if (/\b1060\b/.test(combined) || /does not exist as an installed service/i.test(combined)) {
    return 'not-installed';
  }
  const match = /\bSTATE\s*:\s*(\d+)\b/i.exec(stdout);
  if (!match) return 'unknown';
  return Number(match[1]) === 4 ? 'running' : 'stopped';
}

function defaultExecFile(
  file: string,
  args: readonly string[],
  options: { timeout: number; windowsHide: boolean },
): Promise<{ stdout: string; stderr: string }> {
  return new Promise((resolve, reject) => {
    nodeExecFile(file, [...args], { ...options, encoding: 'utf8' }, (err, stdout, stderr) => {
      if (err) {
        const enriched = Object.assign(err, { stdout: stdout ?? '', stderr: stderr ?? '' });
        reject(enriched);
        return;
      }
      resolve({ stdout: stdout ?? '', stderr: stderr ?? '' });
    });
  });
}

let cachedResult: { at: number; value: GsaConnectivityHint } | null = null;
let inFlightProbe: Promise<GsaConnectivityHint> | null = null;

/** Test helper to reset module-level probe cache. */
export function resetGsaProbeCache(): void {
  cachedResult = null;
  inFlightProbe = null;
}

async function queryWindowsService(
  execFileFn: NonNullable<GsaProbeOptions['execFile']>,
  serviceName: string,
  timeoutMs: number,
): Promise<'running' | 'stopped' | 'not-installed' | 'unknown'> {
  try {
    const { stdout, stderr } = await execFileFn('sc.exe', ['query', serviceName], {
      timeout: timeoutMs,
      windowsHide: true,
    });
    return parseScQueryOutput(stdout, stderr);
  } catch (err) {
    const e = err as { code?: unknown; stdout?: unknown; stderr?: unknown; message?: unknown };
    if (e?.code === 'ENOENT') return 'unknown';
    const stdout = typeof e?.stdout === 'string' ? e.stdout : '';
    const stderr = typeof e?.stderr === 'string' ? e.stderr : (typeof e?.message === 'string' ? e.message : '');
    return parseScQueryOutput(stdout, stderr);
  }
}

async function runWindowsGsaProbe(
  execFileFn: NonNullable<GsaProbeOptions['execFile']>,
  timeoutMs: number,
): Promise<GsaConnectivityHint> {
  const [devBoxState, ...results] = await Promise.all([
    queryWindowsService(execFileFn, WINDOWS_DEVBOX_AGENT_SERVICE, timeoutMs),
    ...WINDOWS_GSA_CORE_SERVICES.map((serviceName) => queryWindowsService(execFileFn, serviceName, timeoutMs)),
  ]);

  // Microsoft Dev Box hosts run inside managed VNets and do not require GSA
  // even when the corporate Windows image preinstalls GSA services. Fail closed
  // when the Dev Box check is inconclusive (`unknown`, e.g. partial timeout) so
  // Dev Box machines never receive false GSA hints.
  if (devBoxState === 'running' || devBoxState === 'stopped') {
    return { installed: false, state: 'not-applicable', hint: null };
  }
  if (devBoxState !== 'not-installed') {
    return { installed: false, state: 'unknown', hint: null };
  }

  const installedStates = results.filter((s) => s === 'running' || s === 'stopped');
  if (installedStates.length === 0) {
    const allNotInstalled = results.every((s) => s === 'not-installed');
    return {
      installed: false,
      state: allNotInstalled ? 'not-installed' : 'unknown',
      hint: null,
    };
  }

  if (installedStates.some((s) => s === 'stopped')) {
    return {
      installed: true,
      state: 'stopped',
      hint: GSA_STOPPED_HINT,
    };
  }

  return {
    installed: true,
    state: 'running',
    hint: GSA_RUNNING_ADVISORY_HINT,
  };
}

/**
 * Lightweight, non-blocking, fail-silent probe for Microsoft Entra Global
 * Secure Access (GSA) on Windows. Returns `{ installed: false, hint: null }`
 * on non-Windows hosts or machines without GSA installed (zero noise on Dev
 * Box / cloud VMs / personal machines).
 */
export async function probeGsaConnectivityHint(opts: GsaProbeOptions = {}): Promise<GsaConnectivityHint> {
  const platform = opts.platform ?? process.platform;
  if (platform !== 'win32') {
    return { installed: false, state: 'not-installed', hint: null };
  }

  const useSharedCache = !opts.execFile && !opts.platform && !opts.now && opts.cacheTtlMs === undefined;
  const nowFn = opts.now ?? Date.now;
  const ttlMs = opts.cacheTtlMs ?? DEFAULT_CACHE_TTL_MS;
  const timeoutMs = opts.timeoutMs ?? DEFAULT_EXEC_TIMEOUT_MS;
  const execFileFn = opts.execFile ?? defaultExecFile;

  if (useSharedCache && !opts.forceRefresh) {
    if (cachedResult && nowFn() - cachedResult.at < ttlMs) {
      return cachedResult.value;
    }
    if (inFlightProbe) return inFlightProbe;
  }

  const run = runWindowsGsaProbe(execFileFn, timeoutMs).catch((): GsaConnectivityHint => ({
    installed: false,
    state: 'unknown',
    hint: null,
  }));

  if (!useSharedCache) return run;

  inFlightProbe = run;
  try {
    const value = await run;
    cachedResult = { at: nowFn(), value };
    return value;
  } finally {
    if (inFlightProbe === run) inFlightProbe = null;
  }
}
