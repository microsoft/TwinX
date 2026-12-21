// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Per-dataRoot machine-level configuration persisted at `<dataRoot>/machine-config.json`.
//
// First-run migration (old per-bot releases upgrading into twin-daemon):
//   When `<dataRoot>/machine-config.json` does not exist yet, scans existing
//   `<dataRoot>/*/local-overrides.json` files once and preserves the owner's
//   prior choices (owner-confirmed policy: Preview takes priority):
//     - autoUpdate:    true if ANY bot opted into autoUpdate
//     - updateChannel: 'preview' if ANY bot explicitly chose 'preview', else 'stable'
//     - keepWarm:      true if ANY bot enabled keepWarm

import { existsSync, mkdirSync, readFileSync, renameSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { scanBots } from '../bots.js';
import { getLogger } from '../log.js';
import { resolveSafeChild } from '../safe-path.js';

const log = getLogger('daemon-config');

export type MachineUpdateChannel = 'stable' | 'preview';

export interface MachineConfig {
  version: 1;
  autoUpdate: boolean;
  updateChannel: MachineUpdateChannel;
  keepWarm: { enabled: boolean };
  migratedFromLegacyAt?: number;
}

export interface MachineConfigPatch {
  autoUpdate?: boolean;
  updateChannel?: MachineUpdateChannel;
  keepWarm?: { enabled: boolean };
}

export function machineConfigPath(dataRoot: string): string {
  return join(resolve(dataRoot), 'machine-config.json');
}

function defaultMachineConfig(): MachineConfig {
  return {
    version: 1,
    autoUpdate: false,
    updateChannel: 'stable',
    keepWarm: { enabled: false },
  };
}

function parseMachineConfig(raw: unknown): MachineConfig | null {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) return null;
  const obj = raw as Record<string, unknown>;
  const updateChannel: MachineUpdateChannel = obj.updateChannel === 'preview' ? 'preview' : 'stable';
  const autoUpdate = obj.autoUpdate === true;
  const keepWarmRaw = obj.keepWarm;
  const keepWarmEnabled = Boolean(
    keepWarmRaw && typeof keepWarmRaw === 'object' && (keepWarmRaw as { enabled?: unknown }).enabled === true,
  );
  const migratedFromLegacyAt = typeof obj.migratedFromLegacyAt === 'number' ? obj.migratedFromLegacyAt : undefined;
  return {
    version: 1,
    autoUpdate,
    updateChannel,
    keepWarm: { enabled: keepWarmEnabled },
    ...(migratedFromLegacyAt !== undefined ? { migratedFromLegacyAt } : {}),
  };
}

function writeAtomicJson(filePath: string, data: unknown): void {
  mkdirSync(dirname(filePath), { recursive: true });
  const tmp = `${filePath}.${process.pid}.${Date.now()}.tmp`;
  writeFileSync(tmp, JSON.stringify(data, null, 2) + '\n', 'utf8');
  renameSync(tmp, filePath);
}

/**
 * Load `<dataRoot>/machine-config.json`, or migrate once from existing per-bot
 * `local-overrides.json` files when upgrading from a pre-daemon release.
 * Pass `{ migrateLegacyOverrides: false }` in fresh installations (e.g. TwinX OSS)
 * to skip legacy per-bot migration scans.
 */
export async function loadOrMigrateMachineConfig(
  dataRoot: string,
  opts: { migrateLegacyOverrides?: boolean } = {},
): Promise<MachineConfig> {
  const path = machineConfigPath(dataRoot);
  if (existsSync(path)) {
    try {
      const parsed = parseMachineConfig(JSON.parse(readFileSync(path, 'utf8')));
      if (parsed) return parsed;
    } catch (err) {
      log.warn('machine-config.json unreadable; falling back to defaults', { path, err: (err as Error).message });
      return defaultMachineConfig();
    }
  }

  const migrated = defaultMachineConfig();
  let foundLegacy = false;
  if (opts.migrateLegacyOverrides !== false) {
    try {
      const bots = await scanBots(dataRoot);
      for (const bot of bots) {
        const overridesPath = resolveSafeChild(bot.dataDir, 'local-overrides.json');
        if (!overridesPath || !existsSync(overridesPath)) continue;
        try {
          const raw = JSON.parse(readFileSync(overridesPath, 'utf8')) as Record<string, unknown>;
          if (!raw || typeof raw !== 'object') continue;
          if (raw.autoUpdate === true) {
            migrated.autoUpdate = true;
            foundLegacy = true;
          }
          if (raw.autoUpdateChannel === 'preview') {
            migrated.updateChannel = 'preview';
            foundLegacy = true;
          } else if (raw.autoUpdateChannel === 'stable') {
            foundLegacy = true;
          }
          if (raw.keepWarm && typeof raw.keepWarm === 'object' && (raw.keepWarm as { enabled?: unknown }).enabled === true) {
            migrated.keepWarm.enabled = true;
            foundLegacy = true;
          }
        } catch {
          /* ignore malformed per-bot override file during migration */
        }
      }
    } catch (err) {
      log.warn('legacy per-bot config scan failed during migration', { dataRoot, err: (err as Error).message });
    }
  }

  if (foundLegacy) {
    migrated.migratedFromLegacyAt = Date.now();
    log.info('migrated legacy per-bot settings into machine-config.json', {
      dataRoot,
      autoUpdate: migrated.autoUpdate,
      updateChannel: migrated.updateChannel,
      keepWarm: migrated.keepWarm.enabled,
    });
  }

  try {
    writeAtomicJson(path, migrated);
  } catch (err) {
    log.warn('failed to write initial machine-config.json', { path, err: (err as Error).message });
  }
  return migrated;
}

export async function patchMachineConfig(
  dataRoot: string,
  patch: MachineConfigPatch,
  opts: { migrateLegacyOverrides?: boolean } = {},
): Promise<MachineConfig> {
  const current = await loadOrMigrateMachineConfig(dataRoot, opts);
  const next: MachineConfig = {
    version: 1,
    autoUpdate: patch.autoUpdate !== undefined ? Boolean(patch.autoUpdate) : current.autoUpdate,
    updateChannel: patch.updateChannel !== undefined ? patch.updateChannel : current.updateChannel,
    keepWarm: {
      enabled: patch.keepWarm?.enabled !== undefined ? Boolean(patch.keepWarm.enabled) : current.keepWarm.enabled,
    },
    ...(current.migratedFromLegacyAt !== undefined ? { migratedFromLegacyAt: current.migratedFromLegacyAt } : {}),
  };
  writeAtomicJson(machineConfigPath(dataRoot), next);
  return next;
}
