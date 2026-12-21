// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Per-user bot registration limit overrides.
//
// Admins can set a custom integer limit (0..1000) for a specific user by exact
// AAD OID (GUID) or exact work email/UPN (case-insensitive; no wildcards).
// Lookup always checks OID first, then UPN, then falls back to the environment
// default (10 prod / 100 test). Reads go straight to the backend so multi-worker
// App Service deployments converge immediately without a restart.

import type { RegistryBackend } from './backend.js';

export const USER_BOT_LIMIT_MIN = 0;
export const USER_BOT_LIMIT_MAX = 1_000;

export type UserBotLimitKeyKind = 'oid' | 'upn';

export interface UserBotLimitRow {
  /** Canonical lowercase GUID (oid) or lowercase exact email (upn). */
  key: string;
  kind: UserBotLimitKeyKind;
  limit: number;
  updatedAt: number;
  updatedBy?: string;
}

export class UserBotLimitValidationError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'UserBotLimitValidationError';
  }
}

const GUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/;
const EXACT_UPN_RE = /^[^\s@*?\u0000-\u001f\u007f-\u009f]+@[^\s@*?\u0000-\u001f\u007f-\u009f]+\.[^\s@*?\u0000-\u001f\u007f-\u009f]+$/;
const MAX_KEY_LENGTH = 254;

export function normalizeUserBotLimitKey(raw: unknown): { key: string; kind: UserBotLimitKeyKind } {
  if (typeof raw !== 'string' || /[\u0000-\u001f\u007f-\u009f]/.test(raw)) {
    throw new UserBotLimitValidationError('Target user must be an exact AAD object ID (GUID) or email address; wildcards are not allowed.');
  }
  const key = raw.trim().toLowerCase();
  if (!key || key.length > MAX_KEY_LENGTH || /[\s*?]/.test(key)) {
    throw new UserBotLimitValidationError('Target user must be an exact AAD object ID (GUID) or email address; wildcards are not allowed.');
  }
  if (GUID_RE.test(key)) return { key, kind: 'oid' };
  if (EXACT_UPN_RE.test(key)) return { key, kind: 'upn' };
  throw new UserBotLimitValidationError('Target user must be an exact AAD object ID (GUID) or email address; wildcards are not allowed.');
}

export function tryNormalizeUserBotLimitKey(raw: unknown): { key: string; kind: UserBotLimitKeyKind } | null {
  try {
    return normalizeUserBotLimitKey(raw);
  } catch {
    return null;
  }
}

export function normalizeUserBotLimitValue(raw: unknown): number {
  let parsed: number;
  if (typeof raw === 'number') {
    parsed = raw;
  } else if (typeof raw === 'string') {
    const trimmed = raw.trim();
    if (!/^\d+$/.test(trimmed)) {
      throw new UserBotLimitValidationError(`Bot limit must be an integer from ${USER_BOT_LIMIT_MIN} to ${USER_BOT_LIMIT_MAX}.`);
    }
    parsed = Number(trimmed);
  } else {
    throw new UserBotLimitValidationError(`Bot limit must be an integer from ${USER_BOT_LIMIT_MIN} to ${USER_BOT_LIMIT_MAX}.`);
  }
  if (!Number.isInteger(parsed) || parsed < USER_BOT_LIMIT_MIN || parsed > USER_BOT_LIMIT_MAX) {
    throw new UserBotLimitValidationError(`Bot limit must be an integer from ${USER_BOT_LIMIT_MIN} to ${USER_BOT_LIMIT_MAX}.`);
  }
  return parsed;
}

/** Deterministic Azure Table RowKey / JSON map key: separates oid and upn namespaces and encodes special UPN characters (such as #EXT#). */
export function userBotLimitRowKey(key: string, kind: UserBotLimitKeyKind): string {
  return kind === 'oid' ? `oid:${key}` : `upn:${encodeURIComponent(key)}`;
}

export function validateUserBotLimitRow(row: UserBotLimitRow): UserBotLimitRow {
  const normalized = normalizeUserBotLimitKey(row.key);
  if (row.kind !== normalized.kind) {
    throw new UserBotLimitValidationError(`Bot limit key kind mismatch for ${normalized.key}.`);
  }
  const limit = normalizeUserBotLimitValue(row.limit);
  const updatedAt = typeof row.updatedAt === 'number' && Number.isSafeInteger(row.updatedAt) && row.updatedAt >= 0
    ? row.updatedAt
    : 0;
  const updatedBy = typeof row.updatedBy === 'string' && row.updatedBy.trim()
    ? row.updatedBy.trim().slice(0, MAX_KEY_LENGTH)
    : undefined;
  return {
    key: normalized.key,
    kind: normalized.kind,
    limit,
    updatedAt,
    ...(updatedBy ? { updatedBy } : {}),
  };
}

export interface UserBotLimitsStore {
  list(): Promise<UserBotLimitRow[]>;
  get(key: string): Promise<UserBotLimitRow | null>;
  resolveForUser(identity: { oid?: string | null; upn?: string | null }): Promise<{
    override: UserBotLimitRow | null;
    matchedBy: UserBotLimitKeyKind | null;
  }>;
  set(input: { key: unknown; limit: unknown; updatedBy?: string }): Promise<UserBotLimitRow>;
  remove(key: unknown): Promise<boolean>;
}

export function createUserBotLimitsStore(backend: RegistryBackend): UserBotLimitsStore {
  return {
    async list(): Promise<UserBotLimitRow[]> {
      const rows = await backend.loadUserBotLimits();
      return rows
        .map((row) => ({ ...row }))
        .sort((a, b) => (b.updatedAt - a.updatedAt) || a.key.localeCompare(b.key));
    },

    async get(key: string): Promise<UserBotLimitRow | null> {
      const normalized = normalizeUserBotLimitKey(key);
      return backend.getUserBotLimit(normalized.key);
    },

    async resolveForUser(identity): Promise<{ override: UserBotLimitRow | null; matchedBy: UserBotLimitKeyKind | null }> {
      const oidKey = tryNormalizeUserBotLimitKey(identity.oid);
      if (oidKey?.kind === 'oid') {
        const byOid = await backend.getUserBotLimit(oidKey.key);
        if (byOid) return { override: byOid, matchedBy: 'oid' };
      }
      const upnKey = tryNormalizeUserBotLimitKey(identity.upn);
      if (upnKey?.kind === 'upn') {
        const byUpn = await backend.getUserBotLimit(upnKey.key);
        if (byUpn) return { override: byUpn, matchedBy: 'upn' };
      }
      return { override: null, matchedBy: null };
    },

    async set(input): Promise<UserBotLimitRow> {
      const normalized = normalizeUserBotLimitKey(input.key);
      const limit = normalizeUserBotLimitValue(input.limit);
      const row = validateUserBotLimitRow({
        key: normalized.key,
        kind: normalized.kind,
        limit,
        updatedAt: Date.now(),
        ...(input.updatedBy ? { updatedBy: input.updatedBy } : {}),
      });
      await backend.upsertUserBotLimit(row);
      return row;
    },

    async remove(key): Promise<boolean> {
      const normalized = normalizeUserBotLimitKey(key);
      return backend.deleteUserBotLimit(normalized.key);
    },
  };
}
