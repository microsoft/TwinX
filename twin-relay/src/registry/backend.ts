// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Registry storage backend abstraction.
//
// Two implementations:
//   - json-backend.ts (local dev + legacy migration source)
//   - table-backend.ts (Azure Table Storage, AAD-authed via Managed Identity)
//
// Selected at boot via TWIN_REGISTRY_BACKEND (json | table). Default 'json'.
//
// Design notes:
//   * Repos (BotsRepo, SettingsRepo, UsersRepo) keep an in-memory cache so
//     read methods stay synchronous. Mutations are async to await the
//     network write (Table) or atomic temp+rename (JSON).
//   * Backend deals only in plain JSON rows. Buffer/base64 conversion stays
//     at the repo layer.
//   * Repos load at boot and write through.

import type { BotRow } from './db.js';
import type { UserBotLimitRow } from './user-bot-limits.js';

export type { UserBotLimitKeyKind, UserBotLimitRow } from './user-bot-limits.js';

export type BotPeerPolicy = Pick<BotRow,
  'botAppId' | 'ownerOid' | 'ownerUpn' | 'status' | 'adminPeerSendEnabled' | 'adminPeerReceiveEnabled'>;

export type BotAuthPolicy = Pick<BotRow,
  'botAppId' | 'ownerOid' | 'status' | 'adminEnabled'>;

export interface UserRow {
  oid: string;
  upn: string;
  name: string;
  firstSeen: number;
  lastSeen: number;
  signInCount: number;
}

export interface PresenceStateRow {
  botAppId: string;
  state: 'online' | 'offline';
  confirmedAt: number;
  connectionId?: string;
  lastConnectedAt?: number;
  lastSeenAt?: number;
  disconnectedAt?: number;
  machineName?: string | null;
  agentVersion?: string | null;
  eventId?: string;
}

export function validatePresenceState(row: PresenceStateRow): void {
  if (
    typeof row.botAppId !== 'string' || !row.botAppId.trim()
    || /[\\/?#\u0000-\u001f\u007f]/.test(row.botAppId)
    || row.botAppId === '.' || row.botAppId === '..'
    || (row.state !== 'online' && row.state !== 'offline')
    || typeof row.confirmedAt !== 'number' || !Number.isFinite(row.confirmedAt)
  ) throw new Error('invalid presence state');
  for (const key of ['lastConnectedAt', 'lastSeenAt', 'disconnectedAt'] as const) {
    if (row[key] !== undefined && (!Number.isSafeInteger(row[key]) || row[key]! < 0)) {
      throw new Error(`invalid presence ${key}`);
    }
  }
  for (const key of ['connectionId', 'eventId', 'machineName', 'agentVersion'] as const) {
    const value = row[key];
    if (value === null && (key === 'connectionId' || key === 'eventId')) {
      throw new Error(`invalid presence ${key}`);
    }
    if (value !== undefined && value !== null
      && (typeof value !== 'string' || !value.length || value.length > 128 || /[\u0000-\u001f\u007f-\u009f]/.test(value))) {
      throw new Error(`invalid presence ${key}`);
    }
  }
}

export function presenceStateRow(value: PresenceStateRow): PresenceStateRow {
  const row: PresenceStateRow = {
    botAppId: value.botAppId, state: value.state, confirmedAt: value.confirmedAt,
  };
  for (const key of ['connectionId', 'lastConnectedAt', 'lastSeenAt', 'disconnectedAt', 'machineName', 'agentVersion', 'eventId'] as const) {
    if (value[key] !== undefined) Object.assign(row, { [key]: value[key] });
  }
  validatePresenceState(row);
  return row;
}

/**
 * Setting keys we support. New mutable knobs go here.
 * - allowed_creators: who can create a bot (DB-backed allowlist)
 * - admin_list: DB-backed admin list (in addition to env TWIN_ADMINS)
 */
export type SettingKey =
  | 'allowed_creators'
  | 'network_users'
  | 'admin_list';

export interface RegistryBackend {
  /** Human-readable description for logs (e.g. "json:/home/data/registry.json"). */
  describe(): string;

  /**
   * Idempotent setup: create the file, the table, whatever. Called once at
   * boot before any load/upsert. JSON impl creates dirs, Table impl waits
   * for the table to exist (createTable IF NOT EXISTS).
   */
  init(): Promise<void>;

  // ── Bots ────────────────────────────────────────────────────────────────
  loadBots(): Promise<BotRow[]>;
  loadBotPeerPolicy(botAppId: string): Promise<BotPeerPolicy | null>;
  loadBotAuthPolicy(botAppId: string): Promise<BotAuthPolicy | null>;
  upsertBot(row: BotRow, expectedRevision?: string): Promise<string | undefined>;
  deleteBot(botAppId: string): Promise<void>;

  // Latest confirmed state only; separate from bot settings and their revisions.
  loadPresenceStates(): Promise<PresenceStateRow[]>;
  savePresenceState(row: PresenceStateRow): Promise<void>;
  readPresenceState(botAppId: string): Promise<{ row: PresenceStateRow; revision: string } | undefined>;
  compareAndSetPresenceState(row: PresenceStateRow, revision: string | null): Promise<boolean>;

  // ── Settings ────────────────────────────────────────────────────────────
  loadSetting(key: SettingKey): Promise<string[]>;
  saveSetting(key: SettingKey, value: string[]): Promise<void>;

  // ── Users ───────────────────────────────────────────────────────────────
  loadUsers(): Promise<UserRow[]>;
  upsertUser(row: UserRow): Promise<void>;

  // ── Per-user bot registration limits ────────────────────────────────────
  loadUserBotLimits(): Promise<UserBotLimitRow[]>;
  getUserBotLimit(key: string): Promise<UserBotLimitRow | null>;
  upsertUserBotLimit(row: UserBotLimitRow): Promise<void>;
  deleteUserBotLimit(key: string): Promise<boolean>;

  close(): Promise<void>;
}
