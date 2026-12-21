// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Boot-time factory for the registry backend.
//
// Selection:
//   TWIN_REGISTRY_BACKEND=table → Azure Table Storage
//   anything else (or unset)    → local JSON files
//
// One-time migration: when Table backend is selected AND the Table is empty
// AND the legacy JSON registry file exists, we bulk-import bots and settings
// into the Table on first boot. The JSON file is left in place as a backup —
// after one successful boot on Table backend it becomes dormant.

import { existsSync, readFileSync } from 'node:fs';
import { log } from '../shared/log.js';
import { getInstanceId, instanceTableName } from '../shared/instance-config.js';
import type { AppConfig } from '../config.js';
import { JsonBackend } from './json-backend.js';
import { TableBackend } from './table-backend.js';
import type { RegistryBackend } from './backend.js';
import type { BotRow } from './db.js';

export async function openRegistryBackend(cfg: AppConfig): Promise<RegistryBackend> {
  const mode = (process.env.TWIN_REGISTRY_BACKEND ?? 'json').toLowerCase();
  const instanceId = getInstanceId();
  if (instanceId !== '0' && mode !== 'table') {
    throw new Error('Nonzero TWIN_INSTANCE_ID requires the Table backend and an independent empty data directory');
  }

  if (mode === 'table') {
    const endpoint = process.env.TWIN_TABLE_ENDPOINT ?? '';
    const baseTable = instanceTableName(process.env.TWIN_TABLE_NAME ?? 'registry', { TWIN_INSTANCE_ID: '0' });
    const tableName = instanceTableName(baseTable);
    if (!endpoint) {
      throw new Error('TWIN_REGISTRY_BACKEND=table but TWIN_TABLE_ENDPOINT is unset');
    }
    const backend = new TableBackend({ endpoint, tableName });
    await backend.init();

    // One-time migration from JSON file if Table is empty.
    await migrateJsonToTableIfNeeded(backend, cfg);
    return backend;
  }

  // TEST/PROD use Azure Table for bot data; JSON cloud storage is deprecated, retained only for local/fresh bootstrap and disaster-recovery compatibility.
  const backend = new JsonBackend({
    botsPath: cfg.registryDbPath,
    settingsPath: cfg.settingsPath,
  });
  await backend.init();
  return backend;
}

export async function migrateJsonToTableIfNeeded(
  backend: RegistryBackend,
  cfg: AppConfig,
): Promise<void> {
  // A new instance must never absorb a copied instance-zero data directory.
  if (getInstanceId() !== '0') return;
  const existingBots = await backend.loadBots();
  const existingCreators = await backend.loadSetting('allowed_creators');
  if (existingBots.length > 0 || existingCreators.length > 0) {
    return; // Table already populated; do nothing.
  }

  const legacyBotsPath = cfg.registryDbPath;
  const legacySettingsPath = cfg.settingsPath;

  // Best-effort: read whatever the legacy files have, write into Table.
  let importedBots = 0;
  if (existsSync(legacyBotsPath)) {
    try {
      const raw = readFileSync(legacyBotsPath, 'utf8');
      const parsed = JSON.parse(raw) as { bots?: BotRow[] };
      const bots = Array.isArray(parsed?.bots) ? parsed.bots : [];
      for (const row of bots) {
        await backend.upsertBot(row);
        importedBots++;
      }
    } catch (err) {
      log.warn('[registry] legacy bots file unreadable; skipping import', {
        path: legacyBotsPath,
        err: (err as Error).message,
      });
    }
  }

  let importedCreators = 0;
  let importedAdmins = 0;
  if (existsSync(legacySettingsPath)) {
    try {
      const raw = readFileSync(legacySettingsPath, 'utf8');
      const parsed = JSON.parse(raw) as {
        allowedCreators?: string[];
        settings?: Record<string, string[]>;
      };
      const creators = parsed?.settings?.allowed_creators ?? parsed?.allowedCreators ?? [];
      const admins = parsed?.settings?.admin_list ?? [];
      if (Array.isArray(creators) && creators.length > 0) {
        await backend.saveSetting('allowed_creators', creators.map((s) => String(s)));
        importedCreators = creators.length;
      }
      if (Array.isArray(admins) && admins.length > 0) {
        await backend.saveSetting('admin_list', admins.map((s) => String(s)));
        importedAdmins = admins.length;
      }
    } catch (err) {
      log.warn('[registry] legacy settings file unreadable; skipping import', {
        path: legacySettingsPath,
        err: (err as Error).message,
      });
    }
  }

  if (importedBots || importedCreators || importedAdmins) {
    log.info('[registry] migrated legacy JSON → Table', {
      bots: importedBots,
      creators: importedCreators,
      admins: importedAdmins,
    });
  }
}
