// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Portal settings store.
//
// Reads stay synchronous through an in-memory cache. Mutations are async to
// await the backend write (JSON file or Azure Table).
//
// Two registry settings live here today:
//   - allowed_creators: who can create a bot via the portal UI (the runtime
//     creator allowlist; env TWIN_ALLOWED_CREATOR_OIDS only seeds the first
//     boot if storage is empty)
//   - admin_list: DB-backed admin list (in addition to env TWIN_ADMINS).
//     This is the "mutable, hot-reloadable" admin list that bootstrapped
//     admins can edit from /portal/admin/settings.
//
// Entries are matched case-insensitively against either the session's UPN
// (when the entry contains '@') or its OID (otherwise). A leading '*@' is a
// domain wildcard against the UPN suffix.

import { log } from '../shared/log.js';
import type { RegistryBackend } from './backend.js';

const SETTINGS_VERSION = 1;

export interface PortalSettings {
  version: number;
  allowedCreators: string[];
  networkUsers: string[];
  /** DB-backed admin list. Env-driven admins (cfg.admins) are kept separate. */
  dbAdmins: string[];
}

export interface SettingsStore {
  get(): PortalSettings;
  setAllowedCreators(entries: string[]): Promise<void>;
  setNetworkUsers(entries: string[]): Promise<void>;
  addNetworkUser(upn: string): Promise<void>;
  /**
   * Append creators to the allowlist WITHOUT replacing it. Normalizes the
   * incoming entries and dedupes them against the current list, so calling it
   * repeatedly with the same values is a no-op. Returns which entries were
   * newly added vs. already present. Callers should pre-validate shapes with
   * {@link isValidCreatorEntry}; this method only merges.
   */
   addAllowedCreators(entries: string[]): Promise<{ added: string[]; alreadyPresent: string[] }>;
   setDbAdmins(entries: string[]): Promise<void>;
}

export async function openSettings(
  backend: RegistryBackend,
  bootstrapCreators: string[],
): Promise<SettingsStore> {
  // Load existing values (or empty arrays if first boot).
  const existingCreators = await backend.loadSetting('allowed_creators');
  const existingAdmins = await backend.loadSetting('admin_list');
  const existingNetworkUsers = await backend.loadSetting('network_users').catch((error) => {
    log.warn('[settings] Network eligibility unavailable; treating all users as ineligible', {
      err: error instanceof Error ? error.stack : String(error),
    });
    return [];
  });

  let allowedCreators = existingCreators;
  if (allowedCreators.length === 0 && bootstrapCreators.length > 0) {
    // First-boot seed only: write env-provided creators to the backend so
    // the UI shows them and they survive subsequent restarts even if env
    // is unset.
    allowedCreators = normalizeEntries(bootstrapCreators);
    await backend.saveSetting('allowed_creators', allowedCreators);
    log.info('[settings] seeded allowed_creators from bootstrap', {
      count: allowedCreators.length,
    });
  } else {
    allowedCreators = normalizeEntries(allowedCreators);
  }

  let dbAdmins = normalizeEntries(existingAdmins);
  let networkUsers = normalizeEntries(existingNetworkUsers);
  let creatorWrite = Promise.resolve();
  function writeCreators<T>(operation: () => Promise<T>): Promise<T> {
    const result = creatorWrite.then(operation);
    creatorWrite = result.then(() => {}, () => {});
    return result;
  }
  let networkWrite = Promise.resolve();
  const writeNetwork = (operation: () => Promise<void>): Promise<void> => {
    const result = networkWrite.then(operation);
    networkWrite = result.catch((error) => {
      log.warn('[settings] Network update failed', { err: error instanceof Error ? error.stack : String(error) });
    });
    return result;
  };

  log.info('[settings] loaded', {
    allowedCreators: allowedCreators.length,
    dbAdmins: dbAdmins.length,
    networkUsers: networkUsers.length,
  });

  return {
    get(): PortalSettings {
      return {
        version: SETTINGS_VERSION,
        allowedCreators: [...allowedCreators],
        networkUsers: [...networkUsers],
        dbAdmins: [...dbAdmins],
      };
    },
    async setAllowedCreators(entries: string[]): Promise<void> {
      await writeCreators(async () => {
        const next = normalizeEntries(entries);
        await backend.saveSetting('allowed_creators', next);
        allowedCreators = next;
        log.info('[settings] updated allowed_creators', { count: next.length });
      });
    },
    async setNetworkUsers(entries: string[]): Promise<void> {
      await writeNetwork(async () => {
        const next = normalizeEntries(entries);
        await backend.saveSetting('network_users', next);
        networkUsers = next;
        log.info('[settings] updated network_users', { count: next.length });
      });
    },
    async addNetworkUser(upn: string): Promise<void> {
      if (!/^[^@\s*]+@[^@\s*]+$/.test(upn)) {
        throw new Error('A valid signed-in UPN is required.');
      }
      await writeNetwork(async () => {
        const current = normalizeEntries(await backend.loadSetting('network_users'));
        const next = normalizeEntries([...current, upn]);
        if (next.length !== current.length) await backend.saveSetting('network_users', next);
        networkUsers = next;
        log.info('[settings] Network self-enrollment saved', { count: next.length });
      });
    },
    async addAllowedCreators(entries: string[]): Promise<{ added: string[]; alreadyPresent: string[] }> {
      return writeCreators(async () => {
      const seen = new Set(allowedCreators);
      const added: string[] = [];
      const alreadyPresent: string[] = [];
      for (const e of normalizeEntries(entries)) {
        if (seen.has(e)) {
          alreadyPresent.push(e);
        } else {
          seen.add(e);
          added.push(e);
        }
      }
      if (added.length > 0) {
        const next = [...allowedCreators, ...added];
        await backend.saveSetting('allowed_creators', next);
        allowedCreators = next;
        log.info('[settings] appended allowed_creators', {
          added: added.length,
          alreadyPresent: alreadyPresent.length,
          count: next.length,
        });
      }
      return { added, alreadyPresent };
      });
    },
    async setDbAdmins(entries: string[]): Promise<void> {
      const next = normalizeEntries(entries);
      await backend.saveSetting('admin_list', next);
      dbAdmins = next;
      log.info('[settings] updated admin_list', { count: next.length });
    },
  };
}

/**
 * Lowercase, trim, drop empty, drop duplicates while preserving first-seen order.
 * Keeps stored values deterministic so two admins editing the textarea see the
 * same shape after save.
 */
function normalizeEntries(raw: string[]): string[] {
  const seen = new Set<string>();
  const out: string[] = [];
  for (const item of raw) {
    const e = String(item ?? '').trim().toLowerCase();
    if (!e) continue;
    if (seen.has(e)) continue;
    seen.add(e);
    out.push(e);
  }
  return out;
}

/**
 * Match the session against a single allowlist entry.
 * - `*@example.com` → UPN domain wildcard
 * - `foo@example.com` → exact UPN match
 * - `<oid>` → exact OID match
 * All comparisons are case-insensitive.
 */
export function matchesCreatorEntry(entry: string, upn: string, oid: string): boolean {
  const e = entry.trim().toLowerCase();
  if (!e) return false;
  const u = upn.toLowerCase();
  const o = oid.toLowerCase();
  if (e.startsWith('*@')) {
    const domain = e.slice(2);
    return domain.length > 0 && u.endsWith('@' + domain);
  }
  if (e.includes('@')) return u === e;
  return o === e;
}

/**
 * Validate the SHAPE of a would-be creator allowlist entry before it is
 * appended via the add endpoint. Accepts the same three forms
 * {@link matchesCreatorEntry} understands:
 *   - `*@domain.tld`   — domain wildcard
 *   - `user@domain.tld` — work email / UPN
 *   - `<aad-oid>`       — AAD object id (GUID)
 * Case-insensitive. Rejects blanks, anything with whitespace, and any other
 * shape. This is intentionally strict so scripted callers can't poison the
 * allowlist with junk.
 */
export function isValidCreatorEntry(entry: string): boolean {
  const e = String(entry ?? '').trim().toLowerCase();
  if (!e || /\s/.test(e)) return false;
  if (e.startsWith('*@')) {
    return /^\*@[a-z0-9-]+(\.[a-z0-9-]+)+$/.test(e);
  }
  if (e.includes('@')) {
    return /^[a-z0-9._%+-]+@[a-z0-9-]+(\.[a-z0-9-]+)+$/.test(e);
  }
  return /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/.test(e);
}
