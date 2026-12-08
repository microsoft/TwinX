// JSON-file-backed RegistryBackend impl.
//
// Three files under the same data dir:
//   - <dataDir>/registry.json        bots
//   - <dataDir>/portal-settings.json settings (allowed_creators, admin_list, ...)
//   - <dataDir>/users.json           sign-in roll
//
// All writes are atomic (temp + rename). Reads cache in-memory at the repo
// layer; this driver re-reads on every loadX() call so a fresh process sees
// the latest disk state.

import { mkdirSync, readFileSync, writeFileSync, existsSync, renameSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { log } from '../shared/log.js';
import type { BotRow } from './db.js';
import type { BotAuthPolicy, BotPeerPolicy, RegistryBackend, SettingKey, UserRow } from './backend.js';
import { presenceStateRow, validatePresenceState, type PresenceStateRow } from './backend.js';

const USERS_FILE = 'users.json';

interface BotsFile {
  version: number;
  bots: BotRow[];
  presenceStates?: PresenceStateRow[];
}

interface SettingsFile {
  version: number;
  // Legacy key kept for back-compat with the file we wrote a few releases ago.
  allowedCreators?: string[];
  // New generic map. Any SettingKey can land here.
  settings?: Record<string, string[]>;
}

interface UsersFile {
  version: number;
  users: UserRow[];
}

function readJson<T>(path: string, fallback: T): T {
  if (!existsSync(path)) return fallback;
  try {
    const raw = readFileSync(path, 'utf8');
    return JSON.parse(raw) as T;
  } catch (err) {
    throw new Error(`json file at ${path} is corrupt: ${(err as Error).message}`);
  }
}

function writeJsonAtomic(path: string, data: unknown): void {
  const tmp = `${path}.tmp`;
  writeFileSync(tmp, JSON.stringify(data, null, 2), 'utf8');
  renameSync(tmp, path);
}

export class JsonBackend implements RegistryBackend {
  private readonly botsPath: string;
  private readonly settingsPath: string;
  private readonly usersPath: string;

  constructor(opts: { botsPath: string; settingsPath: string; usersPath?: string }) {
    this.botsPath = opts.botsPath;
    this.settingsPath = opts.settingsPath;
    // Default users.json next to the settings file.
    this.usersPath =
      opts.usersPath ?? join(dirname(opts.settingsPath), USERS_FILE);
  }

  describe(): string {
    return `json:${this.botsPath}`;
  }

  async init(): Promise<void> {
    mkdirSync(dirname(this.botsPath), { recursive: true });
    mkdirSync(dirname(this.settingsPath), { recursive: true });
    mkdirSync(dirname(this.usersPath), { recursive: true });

    if (!existsSync(this.botsPath)) {
      writeJsonAtomic(this.botsPath, { version: 1, bots: [] } satisfies BotsFile);
    }
    if (!existsSync(this.settingsPath)) {
      writeJsonAtomic(this.settingsPath, {
        version: 1,
        settings: {},
      } satisfies SettingsFile);
    }
    if (!existsSync(this.usersPath)) {
      writeJsonAtomic(this.usersPath, { version: 1, users: [] } satisfies UsersFile);
    }

    log.info('[registry/json] initialized', {
      bots: this.botsPath,
      settings: this.settingsPath,
      users: this.usersPath,
    });
  }

  async loadBotPeerPolicy(botAppId: string): Promise<BotPeerPolicy | null> {
    const data = readJson<BotsFile>(this.botsPath, { version: 1, bots: [] });
    const row = data.bots.find(bot => bot.botAppId === botAppId);
    if (!row) return null;
    return {
      botAppId: row.botAppId, ownerOid: row.ownerOid, ownerUpn: row.ownerUpn, status: row.status,
      adminPeerSendEnabled: row.adminPeerSendEnabled, adminPeerReceiveEnabled: row.adminPeerReceiveEnabled,
    };
  }

  async loadBotAuthPolicy(botAppId: string): Promise<BotAuthPolicy | null> {
    const data = readJson<BotsFile>(this.botsPath, { version: 1, bots: [] });
    const row = data.bots.find(bot => bot.botAppId === botAppId);
    if (!row) return null;
    return {
      botAppId: row.botAppId, ownerOid: row.ownerOid, status: row.status,
      adminEnabled: row.adminEnabled,
    };
  }

  async loadBots(): Promise<BotRow[]> {
    const data = readJson<BotsFile>(this.botsPath, { version: 1, bots: [] });
    return (Array.isArray(data.bots) ? data.bots : []).map((row) => ({
      ...row,
      manifestRevision: row.manifestRevision != null ? Math.max(0, Math.trunc(Number(row.manifestRevision)) || 0) : 0,
      presenceNotificationsEnabled: row.presenceNotificationsEnabled === true,
      revision: `json:${row.updatedAt}`,
    }));
  }

  async upsertBot(row: BotRow, expectedRevision?: string): Promise<string> {
    const data = readJson<BotsFile>(this.botsPath, { version: 1, bots: [] });
    const bots = Array.isArray(data.bots) ? data.bots : [];
    const idx = bots.findIndex((b) => b.botAppId === row.botAppId);
    if (expectedRevision && (idx < 0 || `json:${bots[idx].updatedAt}` !== expectedRevision)) {
      throw Object.assign(new Error('bot settings changed elsewhere'), { statusCode: 412 });
    }
    const { revision: _revision, ...persisted } = row;
    if (idx >= 0) bots[idx] = persisted;
    else bots.push(persisted);
    writeJsonAtomic(this.botsPath, { ...data, version: data.version ?? 1, bots });
    return `json:${row.updatedAt}`;
  }

  async deleteBot(botAppId: string): Promise<void> {
    const data = readJson<BotsFile>(this.botsPath, { version: 1, bots: [] });
    const bots = (Array.isArray(data.bots) ? data.bots : []).filter(
      (b) => b.botAppId !== botAppId,
    );
    writeJsonAtomic(this.botsPath, { ...data, version: data.version ?? 1, bots });
  }

  async loadPresenceStates(): Promise<PresenceStateRow[]> {
    const data = readJson<BotsFile>(this.botsPath, { version: 1, bots: [] });
    const rows = data.presenceStates ?? [];
    for (const row of rows) validatePresenceState(row);
    return rows;
  }

  async savePresenceState(row: PresenceStateRow): Promise<void> {
    validatePresenceState(row);
    const data = readJson<BotsFile>(this.botsPath, { version: 1, bots: [] });
    const rows = (data.presenceStates ?? []).filter((existing) => existing.botAppId !== row.botAppId);
    rows.push({ botAppId: row.botAppId, state: row.state, confirmedAt: row.confirmedAt });
    writeJsonAtomic(this.botsPath, { ...data, presenceStates: rows });
  }

  async readPresenceState(botAppId: string) {
    const row = (await this.loadPresenceStates()).find((entry) => entry.botAppId === botAppId);
    return row ? { row: presenceStateRow(row), revision: JSON.stringify(row) } : undefined;
  }

  async compareAndSetPresenceState(row: PresenceStateRow, revision: string | null): Promise<boolean> {
    const value = presenceStateRow(row);
    const data = readJson<BotsFile>(this.botsPath, { version: 1, bots: [] });
    const rows = data.presenceStates ?? [];
    const current = rows.find((entry) => entry.botAppId === row.botAppId);
    // Local JSON is single-process; this synchronous read/compare/write has no await boundary.
    if ((current ? JSON.stringify(current) : null) !== revision) return false;
    writeJsonAtomic(this.botsPath, {
      ...data, presenceStates: [...rows.filter((entry) => entry.botAppId !== row.botAppId), value],
    });
    return true;
  }

  async loadSetting(key: SettingKey): Promise<string[]> {
    const data = readJson<SettingsFile>(this.settingsPath, { version: 1 });
    // Legacy: the original settings file used a top-level `allowedCreators`
    // array. Continue to honor that for the `allowed_creators` key when the
    // newer map isn't populated yet.
    if (key === 'allowed_creators' && (!data.settings || data.settings.allowed_creators === undefined)) {
      return Array.isArray(data.allowedCreators) ? data.allowedCreators : [];
    }
    const map = data.settings ?? {};
    const v = map[key];
    return Array.isArray(v) ? v : [];
  }

  async saveSetting(key: SettingKey, value: string[]): Promise<void> {
    const data = readJson<SettingsFile>(this.settingsPath, { version: 1 });
    const map = { ...(data.settings ?? {}) };
    map[key] = value;
    // Keep the legacy field in sync so old readers don't get surprised.
    const next: SettingsFile = {
      version: data.version ?? 1,
      settings: map,
    };
    if (key === 'allowed_creators') next.allowedCreators = value;
    else if (data.allowedCreators) next.allowedCreators = data.allowedCreators;
    writeJsonAtomic(this.settingsPath, next);
  }

  async loadUsers(): Promise<UserRow[]> {
    const data = readJson<UsersFile>(this.usersPath, { version: 1, users: [] });
    return Array.isArray(data.users) ? data.users : [];
  }

  async upsertUser(row: UserRow): Promise<void> {
    const data = readJson<UsersFile>(this.usersPath, { version: 1, users: [] });
    const users = Array.isArray(data.users) ? data.users : [];
    const idx = users.findIndex((u) => u.oid === row.oid);
    if (idx >= 0) users[idx] = row;
    else users.push(row);
    writeJsonAtomic(this.usersPath, { version: data.version ?? 1, users });
  }

  async close(): Promise<void> {
    // No resources to release.
  }
}
