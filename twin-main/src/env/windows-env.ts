// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Refresh Windows Machine + User environment variables from the 64-bit Registry
// when Twin self-restarts or self-updates, so restarted node.exe and spawned
// copilot.exe processes pick up newly added or updated Windows env vars instead
// of perpetuating the stale process.env from the original launching shell.

import { execFileSync } from 'node:child_process';
import { existsSync } from 'node:fs';
import { delimiter as pathDelimiter, join as pathJoin } from 'node:path';
import { getLogger } from '../log.js';
import { stripCopilotLauncherEnv } from './copilot-launcher.js';

const log = getLogger('windows-env');

export interface WindowsRegistryEnvEntry {
  name: string;
  value: string;
  expand: boolean;
}

export interface WindowsRegistryEnvSnapshot {
  machine: WindowsRegistryEnvEntry[];
  user: WindowsRegistryEnvEntry[];
}

// Static PowerShell script with zero interpolated input (no injection surface).
// Reads raw REG_SZ and REG_EXPAND_SZ entries from the 64-bit Registry view so
// %VAR% references can be expanded against the newly merged environment.
const READ_REGISTRY_ENV_SCRIPT = [
  '[Console]::OutputEncoding=[Text.Encoding]::UTF8',
  'function Read-EnvKey($hive, $sub) {',
  '  $base = [Microsoft.Win32.RegistryKey]::OpenBaseKey($hive, [Microsoft.Win32.RegistryView]::Registry64)',
  '  try {',
  '    $k = $base.OpenSubKey($sub)',
  '    if (-not $k) { return @() }',
  '    try {',
  '      foreach ($n in $k.GetValueNames()) {',
  '        if (-not $n) { continue }',
  '        $kind = $k.GetValueKind($n)',
  '        if ($kind -eq [Microsoft.Win32.RegistryValueKind]::String -or $kind -eq [Microsoft.Win32.RegistryValueKind]::ExpandString) {',
  '          [pscustomobject]@{ n = $n; v = [string]$k.GetValue($n, "", [Microsoft.Win32.RegistryValueOptions]::DoNotExpandEnvironmentNames); e = ($kind -eq [Microsoft.Win32.RegistryValueKind]::ExpandString) }',
  '        }',
  '      }',
  '    } finally { $k.Dispose() }',
  '  } finally { $base.Dispose() }',
  '}',
  '@{',
  '  machine = @(Read-EnvKey ([Microsoft.Win32.RegistryHive]::LocalMachine) "SYSTEM\\CurrentControlSet\\Control\\Session Manager\\Environment")',
  '  user    = @(Read-EnvKey ([Microsoft.Win32.RegistryHive]::CurrentUser) "Environment")',
  '} | ConvertTo-Json -Compress -Depth 4',
].join('\n');

function resolvePowerShellExecutable(env: NodeJS.ProcessEnv = process.env): string {
  const pathVal = Object.entries(env).find(([k]) => k.toLowerCase() === 'path')?.[1] ?? '';
  for (const dir of pathVal.split(pathDelimiter)) {
    if (!dir) continue;
    try {
      const candidate = pathJoin(dir, 'pwsh.exe');
      if (existsSync(candidate)) return candidate;
    } catch {
      /* unreadable PATH entry */
    }
  }
  const systemRoot = Object.entries(env).find(([k]) => k.toLowerCase() === 'systemroot')?.[1];
  if (systemRoot) {
    const winPs = pathJoin(systemRoot, 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe');
    try {
      if (existsSync(winPs)) return winPs;
    } catch {
      /* fall through to PATH lookup */
    }
  }
  return 'powershell.exe';
}

function normalizeRegistryEntries(raw: unknown): WindowsRegistryEnvEntry[] {
  const list = Array.isArray(raw) ? raw : (raw && typeof raw === 'object' ? [raw] : []);
  const entries: WindowsRegistryEnvEntry[] = [];
  for (const item of list) {
    if (!item || typeof item !== 'object') continue;
    const record = item as { n?: unknown; v?: unknown; e?: unknown };
    if (typeof record.n !== 'string' || !record.n || typeof record.v !== 'string') continue;
    entries.push({ name: record.n, value: record.v, expand: record.e === true });
  }
  return entries;
}

export function readWindowsRegistryEnv(
  execSyncFn: typeof execFileSync = execFileSync,
): WindowsRegistryEnvSnapshot | null {
  try {
    const shell = resolvePowerShellExecutable(process.env);
    const stdout = execSyncFn(shell, ['-NoProfile', '-NonInteractive', '-Command', READ_REGISTRY_ENV_SCRIPT], {
      encoding: 'utf8',
      timeout: 5000,
      maxBuffer: 1024 * 1024,
      windowsHide: true,
    });
    const text = String(stdout ?? '').trim();
    if (!text) return null;
    const parsed = JSON.parse(text) as { machine?: unknown; user?: unknown };
    return {
      machine: normalizeRegistryEntries(parsed.machine),
      user: normalizeRegistryEntries(parsed.user),
    };
  } catch (err) {
    log.warn('failed to refresh Windows registry environment; using inherited env', {
      err: (err as Error).message,
    });
    return null;
  }
}

/** Expand Windows `%VAR%` references case-insensitively; leave unknown refs verbatim. */
export function expandWindowsEnvValue(
  value: string,
  lookup: ReadonlyMap<string, string>,
  selfKeyLower?: string,
): string {
  return value.replace(/%([^%]+)%/g, (match, varName: string) => {
    const lower = varName.toLowerCase();
    if (selfKeyLower && lower === selfKeyLower) return match;
    const resolved = lookup.get(lower);
    return resolved !== undefined ? resolved : match;
  });
}

/**
 * Merge a Windows Machine + User registry snapshot onto `baseEnv`:
 * - Machine entries apply first, then User entries override Machine.
 * - `PATH` merges in standard Windows Machine-then-User order.
 * - `REG_EXPAND_SZ` entries expand `%VAR%` against the merged environment.
 * - Existing `TWIN_*` overrides in `baseEnv` are preserved.
 * - Copilot launcher identity vars (`copilot-launcher.ts`) are stripped.
 */
export function mergeWindowsRegistryEnv(
  baseEnv: NodeJS.ProcessEnv,
  snapshot: WindowsRegistryEnvSnapshot,
): NodeJS.ProcessEnv {
  const result: NodeJS.ProcessEnv = {};
  const keyByLower = new Map<string, string>();
  const protectedTwinKeys = new Set<string>();

  for (const [key, value] of Object.entries(baseEnv)) {
    if (value === undefined) continue;
    const lower = key.toLowerCase();
    const existing = keyByLower.get(lower);
    if (existing !== undefined) delete result[existing];
    result[key] = value;
    keyByLower.set(lower, key);
    if (lower.startsWith('twin_')) protectedTwinKeys.add(lower);
  }

  const setKey = (name: string, value: string): void => {
    const lower = name.toLowerCase();
    const actualKey = keyByLower.get(lower) ?? name;
    result[actualKey] = value;
    keyByLower.set(lower, actualKey);
  };

  let machinePath: WindowsRegistryEnvEntry | undefined;
  let userPath: WindowsRegistryEnvEntry | undefined;
  const expandableKeys = new Set<string>();

  for (const entry of snapshot.machine) {
    if (!entry.name) continue;
    const lower = entry.name.toLowerCase();
    if (lower === 'path') {
      machinePath = entry;
      continue;
    }
    if (protectedTwinKeys.has(lower)) continue;
    setKey(entry.name, entry.value);
    if (entry.expand) expandableKeys.add(lower);
    else expandableKeys.delete(lower);
  }

  for (const entry of snapshot.user) {
    if (!entry.name) continue;
    const lower = entry.name.toLowerCase();
    if (lower === 'path') {
      userPath = entry;
      continue;
    }
    if (protectedTwinKeys.has(lower)) continue;
    setKey(entry.name, entry.value);
    if (entry.expand) expandableKeys.add(lower);
    else expandableKeys.delete(lower);
  }

  const buildLookup = (): Map<string, string> => {
    const map = new Map<string, string>();
    for (const [lower, actualKey] of keyByLower) {
      const v = result[actualKey];
      if (v !== undefined) map.set(lower, v);
    }
    return map;
  };

  // Bounded 2-pass expansion resolves chained REG_EXPAND_SZ references without loops.
  for (let pass = 0; pass < 2 && expandableKeys.size > 0; pass++) {
    const lookup = buildLookup();
    let changed = false;
    for (const lower of expandableKeys) {
      const actualKey = keyByLower.get(lower);
      if (!actualKey) continue;
      const current = result[actualKey];
      if (current === undefined) continue;
      const expanded = expandWindowsEnvValue(current, lookup, lower);
      if (expanded !== current) {
        result[actualKey] = expanded;
        changed = true;
      }
    }
    if (!changed) break;
  }

  if (machinePath !== undefined || userPath !== undefined) {
    const lookup = buildLookup();
    const parts: string[] = [];
    if (machinePath !== undefined) {
      const raw = machinePath.expand
        ? expandWindowsEnvValue(machinePath.value, lookup, 'path')
        : machinePath.value;
      const trimmed = raw.replace(/;+$/, '');
      if (trimmed) parts.push(trimmed);
    }
    if (userPath !== undefined) {
      const raw = userPath.expand
        ? expandWindowsEnvValue(userPath.value, lookup, 'path')
        : userPath.value;
      const trimmed = raw.replace(/^;+/, '');
      if (trimmed) parts.push(trimmed);
    }
    setKey('Path', parts.join(';'));
  }

  stripCopilotLauncherEnv(result, true);
  return result;
}

export function refreshWindowsRestartEnv(
  baseEnv: NodeJS.ProcessEnv = process.env,
  opts: {
    platform?: NodeJS.Platform;
    readRegistry?: () => WindowsRegistryEnvSnapshot | null;
  } = {},
): NodeJS.ProcessEnv {
  if ((opts.platform ?? process.platform) !== 'win32') {
    return { ...baseEnv };
  }
  const snapshot = (opts.readRegistry ?? readWindowsRegistryEnv)();
  if (!snapshot) return { ...baseEnv };
  return mergeWindowsRegistryEnv(baseEnv, snapshot);
}
