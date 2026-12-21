// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Azure Table Storage backend.
//
// One table (`registry` by default), three PartitionKeys:
//   - bots:    RowKey = botAppId (URL-safe), props mirror BotRow.
//             Multi-bot per owner is supported — keying by botAppId guarantees
//             uniqueness. (Schema v1 keyed by ownerOid; migrate-on-load below
//             re-keys any legacy rows to their botAppId on first boot.)
//   - setting: RowKey = setting key (allowed_creators, admin_list, ...)
//             JSON-encoded string[] in `value`, or versioned 32 KiB chunks
//   - user:    RowKey = oid, props mirror UserRow
//   - note:    RowKey = slug, always in the instance-zero base table.
//   - presence: RowKey = botAppId, latest confirmed state in this instance's table.
//
// Auth: DefaultAzureCredential. Locally this picks up `az login`; on the Web
// App it uses the system-assigned managed identity (granted "Storage Table
// Data Contributor" by provision-shared.ps1).
//
// Property size limits in Table Storage:
//   * String prop: 64 KiB UTF-16. Legacy icon rows used base64 strings, so
//     24,576 raw bytes was the exact ceiling (32,768 base64 chars).
//   * Binary prop: 64 KiB raw. New writes use Edm.Binary while load accepts
//     both representations, so legacy rows migrate naturally on their next
//     write without a bulk data migration.
//   * Total row size: 1 MB.
//   * Preset icons DO NOT round-trip through here — the bot row stores a
//     `presetSlug` string and teams-zip loads the PNG from disk at download.

import { DefaultAzureCredential } from '@azure/identity';
import { TableClient, type TableEntity, type TableServiceClient as _TSC } from '@azure/data-tables';
import { TableServiceClient } from '@azure/data-tables';
import { log } from '../shared/log.js';
import { networkTableOptions } from '../shared/network-diagnostics.js';
import type { BotRow, BotStatus } from './db.js';
import type { BotAuthPolicy, BotPeerPolicy, RegistryBackend, SettingKey, UserBotLimitRow, UserRow } from './backend.js';
import { presenceStateRow, validatePresenceState, type PresenceStateRow } from './backend.js';
import { decodeSetting, encodeSetting } from './setting-entity.js';
import {
  normalizeUserBotLimitKey,
  userBotLimitRowKey,
  validateUserBotLimitRow,
} from './user-bot-limits.js';

const PK_BOT = 'bot';
const PK_SETTING = 'setting';
const PK_USER = 'user';
const PK_USER_BOT_LIMIT = 'user_bot_limit';
const PK_PRESENCE = 'presence';

interface BotEntity extends TableEntity {
  ownerOid: string;
  ownerUpn: string;
  ownerDisplayName: string;
  botAppId: string;
  uamiName: string;
  uamiResourceId: string;
  azureBotName: string;
  azureBotResourceId?: string;
  provisioningMode?: 'auto' | 'manual';
  retirementJson?: string;
  displayName: string;
  manifestId: string;
  manifestRevision?: number;
  iconColor: string | Uint8Array | null;
  iconOutline: string | Uint8Array | null;
  presetSlug: string | null;
  capabilityCardJson?: string;
  capabilityCardSyncedVersion?: number;
  status: string;
  presenceNotificationsEnabled?: boolean;
  peerReceptionEnabled?: boolean;
  peerReceptionEligibilityApplied?: boolean;
  adminPeerSendEnabled?: boolean;
  adminPeerReceiveEnabled?: boolean;
  adminEnabled?: boolean | null;
  lastRefreshedAt?: number;
  createdAt: number;
  updatedAt: number;
}

interface UserEntity extends TableEntity {
  oid: string;
  upn: string;
  name: string;
  firstSeen: number;
  lastSeen: number;
  signInCount: number;
}

interface UserBotLimitEntity extends TableEntity {
  key: string;
  kind: string;
  limit: number;
  updatedAt: number;
  updatedBy?: string;
}

/**
 * Table Storage RowKey rules forbid `/`, `\`, `#`, `?`, control chars, and
 * the literal strings "." and "..". AAD OIDs are 36-char UUIDs and AAD app
 * IDs same shape — already safe. Bot owner OIDs are user OIDs and likewise
 * safe. This helper exists for defensive normalization on the inbound row.
 */
function safeRowKey(s: string): string {
  return String(s).replace(/[\\/?#\u0000-\u001f\u007f]/g, '_');
}

export class TableBackend implements RegistryBackend {
  private readonly endpoint: string;
  private readonly tableName: string;
  private client: TableClient | null = null;

  constructor(opts: { endpoint: string; tableName: string }) {
    if (!opts.endpoint || !/^https?:\/\//.test(opts.endpoint)) {
      throw new Error(`invalid table endpoint: ${opts.endpoint}`);
    }
    this.endpoint = opts.endpoint.replace(/\/$/, '');
    this.tableName = opts.tableName;
  }

  describe(): string {
    return `table:${this.endpoint}/${this.tableName}`;
  }

  async init(): Promise<void> {
    const cred = new DefaultAzureCredential();

    // Ensure the table exists. The service-level client handles
    // createTable IF NOT EXISTS semantics.
    const svc = new TableServiceClient(this.endpoint, cred);
    try {
      await svc.createTable(this.tableName);
      log.info('[registry/table] table ensured', { table: this.tableName });
    } catch (err) {
      const msg = (err as Error)?.message ?? String(err);
      // "TableAlreadyExists" is fine; anything else escalates.
      if (!/TableAlreadyExists|already exists/i.test(msg)) {
        throw new Error(`createTable failed: ${msg}`);
      }
    }

    this.client = new TableClient(this.endpoint, this.tableName, cred, networkTableOptions);
    log.info('[registry/table] initialized', {
      endpoint: this.endpoint,
      table: this.tableName,
    });
  }

  private mustClient(): TableClient {
    if (!this.client) throw new Error('TableBackend not initialized');
    return this.client;
  }

  // ── Bots ────────────────────────────────────────────────────────────────

  async loadBotPeerPolicy(botAppId: string): Promise<BotPeerPolicy | null> {
    try {
      return await this.mustClient().getEntity<BotPeerPolicy>(PK_BOT, safeRowKey(botAppId), {
        queryOptions: {
          select: ['botAppId', 'ownerOid', 'ownerUpn', 'status', 'adminPeerSendEnabled', 'adminPeerReceiveEnabled'],
        },
      });
    } catch (err) {
      if ((err as { statusCode?: number }).statusCode === 404) return null;
      throw err;
    }
  }

  async loadBotAuthPolicy(botAppId: string): Promise<BotAuthPolicy | null> {
    try {
      return await this.mustClient().getEntity<BotAuthPolicy>(PK_BOT, safeRowKey(botAppId), {
        queryOptions: {
          select: ['botAppId', 'ownerOid', 'status', 'adminEnabled'],
        },
      });
    } catch (err) {
      if ((err as { statusCode?: number }).statusCode === 404) return null;
      throw err;
    }
  }

  async loadBots(): Promise<BotRow[]> {
    const c = this.mustClient();
    const out: BotRow[] = [];
    const legacyRowKeys: string[] = [];
    const iter = c.listEntities<BotEntity>({
      queryOptions: { filter: `PartitionKey eq '${PK_BOT}'` },
    });
    for await (const e of iter) {
      const row = entityToBotRow(e);
      out.push(row);
      // Schema v1 keyed by ownerOid; v2 keys by botAppId. If we see a legacy
      // rowKey, schedule a re-upsert + delete-old below.
      const expectedKey = safeRowKey(row.botAppId);
      if (e.rowKey && e.rowKey !== expectedKey) {
        legacyRowKeys.push(e.rowKey);
      }
    }
    // One-shot migration: re-upsert every row at the new key, then delete
    // the legacy keys. Idempotent on subsequent boots (legacyRowKeys empty).
    if (legacyRowKeys.length > 0) {
      log.info('[registry/table] migrating bot rowKeys', {
        count: legacyRowKeys.length,
      });
      for (const row of out) {
        await this.upsertBot(row);
      }
      for (const oldKey of legacyRowKeys) {
        try {
          await c.deleteEntity(PK_BOT, oldKey);
        } catch (err) {
          const status = (err as { statusCode?: number }).statusCode;
          if (status !== 404) {
            log.warn('[registry/table] migrate-delete failed', { oldKey, err: (err as Error).message });
          }
        }
      }
      log.info('[registry/table] migration complete');
    }
    return out;
  }

  async upsertBot(row: BotRow, expectedRevision?: string): Promise<string | undefined> {
    const c = this.mustClient();
    const entity: BotEntity = {
      partitionKey: PK_BOT,
      rowKey: safeRowKey(row.botAppId),
      ownerOid: row.ownerOid,
      ownerUpn: row.ownerUpn,
      ownerDisplayName: row.ownerDisplayName,
      botAppId: row.botAppId,
      uamiName: row.uamiName,
      uamiResourceId: row.uamiResourceId,
      azureBotName: row.azureBotName,
      azureBotResourceId: row.azureBotResourceId,
      provisioningMode: row.provisioningMode ?? 'auto',
      retirementJson: row.retirementJson,
      displayName: row.displayName,
      manifestId: row.manifestId,
      manifestRevision: row.manifestRevision ?? 0,
      iconColor: botIconToTableBinary(row.iconColor),
      iconOutline: botIconToTableBinary(row.iconOutline),
      presetSlug: row.presetSlug ?? null,
      status: row.status,
      presenceNotificationsEnabled: row.presenceNotificationsEnabled === true,
      peerReceptionEnabled: row.peerReceptionEnabled === true,
      peerReceptionEligibilityApplied: row.peerReceptionEligibilityApplied === true,
      adminPeerSendEnabled: row.adminPeerSendEnabled !== false,
      adminPeerReceiveEnabled: row.adminPeerReceiveEnabled !== false,
      adminEnabled: row.adminEnabled ?? null,
      capabilityCardJson: row.capabilityCardJson,
      capabilityCardSyncedVersion: row.capabilityCardSyncedVersion,
      lastRefreshedAt: row.lastRefreshedAt,
      createdAt: row.createdAt,
      updatedAt: row.updatedAt,
    };
    // Defensive size logging for callers that bypass the portal/repo guards.
    const colLen = entity.iconColor?.length ?? 0;
    const outLen = entity.iconOutline?.length ?? 0;
    if (colLen > 65536 || outLen > 65536) {
      log.warn('[registry/table] upsert row has oversized icon prop', {
        rowKey: entity.rowKey,
        iconColorBytes: colLen,
        iconOutlineBytes: outLen,
        presetSlug: entity.presetSlug,
      });
    }
    const response = expectedRevision
      ? await c.updateEntity(entity, 'Replace', { etag: expectedRevision })
      : await c.upsertEntity(entity, 'Replace');
    return response.etag;
  }

  async deleteBot(botAppId: string): Promise<void> {
    const c = this.mustClient();
    try {
      await c.deleteEntity(PK_BOT, safeRowKey(botAppId));
    } catch (err) {
      const status = (err as { statusCode?: number }).statusCode;
      if (status !== 404) throw err;
    }
  }

  // ── Settings ────────────────────────────────────────────────────────────

  async loadPresenceStates(): Promise<PresenceStateRow[]> {
    const out: PresenceStateRow[] = [];
    const iter = this.mustClient().listEntities<TableEntity & PresenceStateRow>({
      queryOptions: { filter: `PartitionKey eq '${PK_PRESENCE}'` },
    });
    for await (const entity of iter) {
      const row = presenceStateRow({ ...entity, botAppId: entity.rowKey! });
      out.push(row);
    }
    return out;
  }

  async savePresenceState(row: PresenceStateRow): Promise<void> {
    validatePresenceState(row);
    await this.mustClient().upsertEntity({
      partitionKey: PK_PRESENCE,
      rowKey: row.botAppId,
      state: row.state,
      confirmedAt: row.confirmedAt,
    }, 'Replace');
  }

  async readPresenceState(botAppId: string) {
    try {
      const entity = await this.mustClient().getEntity<PresenceStateRow>(PK_PRESENCE, safeRowKey(botAppId), {
        abortSignal: AbortSignal.timeout(5_000),
      });
      if (!entity.etag || entity.etag === '*') throw new Error('presence revision missing');
      return { row: presenceStateRow({ ...entity, botAppId }), revision: entity.etag };
    } catch (error) {
      if (error && typeof error === 'object' && 'statusCode' in error && error.statusCode === 404) return undefined;
      throw error;
    }
  }

  async compareAndSetPresenceState(row: PresenceStateRow, revision: string | null): Promise<boolean> {
    const value = presenceStateRow(row);
    const entity = { ...value, partitionKey: PK_PRESENCE, rowKey: safeRowKey(row.botAppId) };
    if (revision === '*' || revision === '') throw new Error('invalid presence revision');
    try {
      if (revision === null) await this.mustClient().createEntity(entity, { abortSignal: AbortSignal.timeout(5_000) });
      else await this.mustClient().updateEntity(entity, 'Replace', { etag: revision, abortSignal: AbortSignal.timeout(5_000) });
      return true;
    } catch (error) {
      if (error && typeof error === 'object' && 'statusCode' in error
        && (error.statusCode === 409 || error.statusCode === 412)) return false;
      throw error;
    }
  }

  async loadSetting(key: SettingKey): Promise<string[]> {
    const c = this.mustClient();
    try {
      const e = await c.getEntity<Record<string, unknown>>(PK_SETTING, key);
      return decodeSetting(e, key);
    } catch (err) {
      const status = (err as { statusCode?: number }).statusCode;
      if (status === 404) return [];
      throw err;
    }
  }

  async saveSetting(key: SettingKey, value: string[]): Promise<void> {
    const c = this.mustClient();
    await c.upsertEntity(encodeSetting(key, value), 'Replace');
  }

  // ── Users ───────────────────────────────────────────────────────────────

  async loadUsers(): Promise<UserRow[]> {
    const c = this.mustClient();
    const out: UserRow[] = [];
    const iter = c.listEntities<UserEntity>({
      queryOptions: { filter: `PartitionKey eq '${PK_USER}'` },
    });
    for await (const e of iter) {
      out.push({
        oid: e.oid,
        upn: e.upn,
        name: e.name,
        firstSeen: coerceMs(e.firstSeen),
        lastSeen: coerceMs(e.lastSeen),
        signInCount: coerceMs(e.signInCount),
      });
    }
    return out;
  }

  async upsertUser(row: UserRow): Promise<void> {
    const c = this.mustClient();
    const entity: UserEntity = {
      partitionKey: PK_USER,
      rowKey: safeRowKey(row.oid),
      oid: row.oid,
      upn: row.upn,
      name: row.name,
      firstSeen: row.firstSeen,
      lastSeen: row.lastSeen,
      signInCount: row.signInCount,
    };
    await c.upsertEntity(entity, 'Replace');
  }

  // ── Per-user bot registration limits ────────────────────────────────────
  // Stored in this instance's registry table (registry / registryI<id>) under
  // PartitionKey='user_bot_limit' with RowKey='oid:<guid>' or 'upn:<encoded>'.

  async loadUserBotLimits(): Promise<UserBotLimitRow[]> {
    const c = this.mustClient();
    const out: UserBotLimitRow[] = [];
    const iter = c.listEntities<UserBotLimitEntity>({
      queryOptions: { filter: `PartitionKey eq '${PK_USER_BOT_LIMIT}'` },
    });
    for await (const e of iter) {
      try {
        out.push(validateUserBotLimitRow({
          key: String(e.key ?? ''),
          kind: e.kind as UserBotLimitRow['kind'],
          limit: typeof e.limit === 'number' ? e.limit : Number(e.limit),
          updatedAt: coerceMs(e.updatedAt),
          ...(typeof e.updatedBy === 'string' && e.updatedBy ? { updatedBy: e.updatedBy } : {}),
        }));
      } catch (err) {
        log.warn('[registry/table] skipping invalid user bot limit row', {
          rowKey: e.rowKey,
          err: (err as Error).message,
        });
      }
    }
    return out;
  }

  async getUserBotLimit(key: string): Promise<UserBotLimitRow | null> {
    const normalized = normalizeUserBotLimitKey(key);
    const rowKey = userBotLimitRowKey(normalized.key, normalized.kind);
    try {
      const e = await this.mustClient().getEntity<UserBotLimitEntity>(PK_USER_BOT_LIMIT, rowKey);
      return validateUserBotLimitRow({
        key: String(e.key ?? normalized.key),
        kind: (e.kind ?? normalized.kind) as UserBotLimitRow['kind'],
        limit: typeof e.limit === 'number' ? e.limit : Number(e.limit),
        updatedAt: coerceMs(e.updatedAt),
        ...(typeof e.updatedBy === 'string' && e.updatedBy ? { updatedBy: e.updatedBy } : {}),
      });
    } catch (err) {
      if ((err as { statusCode?: number }).statusCode === 404) return null;
      throw err;
    }
  }

  async upsertUserBotLimit(row: UserBotLimitRow): Promise<void> {
    const validated = validateUserBotLimitRow(row);
    const entity: UserBotLimitEntity = {
      partitionKey: PK_USER_BOT_LIMIT,
      rowKey: userBotLimitRowKey(validated.key, validated.kind),
      key: validated.key,
      kind: validated.kind,
      limit: validated.limit,
      updatedAt: validated.updatedAt,
      ...(validated.updatedBy ? { updatedBy: validated.updatedBy } : {}),
    };
    await this.mustClient().upsertEntity(entity, 'Replace');
  }

  async deleteUserBotLimit(key: string): Promise<boolean> {
    const normalized = normalizeUserBotLimitKey(key);
    const rowKey = userBotLimitRowKey(normalized.key, normalized.kind);
    try {
      await this.mustClient().deleteEntity(PK_USER_BOT_LIMIT, rowKey);
      return true;
    } catch (err) {
      if ((err as { statusCode?: number }).statusCode === 404) return false;
      throw err;
    }
  }

  async close(): Promise<void> {
    this.client = null;
  }
}

function entityToBotRow(e: BotEntity): BotRow {
  return {
    ownerOid: e.ownerOid,
    ownerUpn: e.ownerUpn,
    ownerDisplayName: e.ownerDisplayName,
    botAppId: e.botAppId,
    uamiName: e.uamiName,
    uamiResourceId: e.uamiResourceId,
    azureBotName: e.azureBotName,
    azureBotResourceId: e.azureBotResourceId,
    provisioningMode: e.provisioningMode ?? 'auto',
    retirementJson: e.retirementJson,
    displayName: e.displayName,
    manifestId: e.manifestId,
    manifestRevision: e.manifestRevision != null ? Math.max(0, Math.trunc(Number(e.manifestRevision)) || 0) : 0,
    iconColor: tableIconToBase64(e.iconColor),
    iconOutline: tableIconToBase64(e.iconOutline),
    presetSlug: e.presetSlug ?? null,
    status: e.status as BotStatus,
    presenceNotificationsEnabled: e.presenceNotificationsEnabled === true,
    peerReceptionEnabled: e.peerReceptionEnabled === true,
    peerReceptionEligibilityApplied: e.peerReceptionEligibilityApplied === true,
    adminPeerSendEnabled: e.adminPeerSendEnabled !== false,
    adminPeerReceiveEnabled: e.adminPeerReceiveEnabled !== false,
    adminEnabled: e.adminEnabled ?? null,
    capabilityCardJson: typeof e.capabilityCardJson === 'string' ? e.capabilityCardJson : undefined,
    capabilityCardSyncedVersion: e.capabilityCardSyncedVersion != null
      ? Number(e.capabilityCardSyncedVersion)
      : undefined,
    revision: typeof e.etag === 'string' ? e.etag : '',
    lastRefreshedAt: e.lastRefreshedAt != null ? coerceMs(e.lastRefreshedAt) : undefined,
    createdAt: coerceMs(e.createdAt),
    updatedAt: coerceMs(e.updatedAt),
  };
}

/** Encode the repo/JSON backend's base64 wire value as a native Edm.Binary property. */
export function botIconToTableBinary(value: string | null | undefined): Uint8Array | null {
  return value ? Buffer.from(value, 'base64') : null;
}

/** Load both legacy Edm.String rows and new Edm.Binary rows into the repo wire shape. */
export function tableIconToBase64(value: string | Uint8Array | null | undefined): string | null {
  if (!value) return null;
  return typeof value === 'string' ? value : Buffer.from(value).toString('base64');
}

/**
 * Coerce a Table Storage timestamp field into a finite ms-since-epoch number.
 *
 * @azure/data-tables can hand us this field as any of:
 *   - number (Edm.Int32, but our values overflow Int32 so this is rare)
 *   - bigint (Edm.Int64, auto-deserialized by SDK ≥13)
 *   - plain digit string (legacy rows written as String type)
 *   - '<digits>:int64' raw OData wire value (when SDK type-conversion is off)
 *   - undefined / null (row written before the field existed)
 *
 * We normalize all of these to a `number`. If nothing usable comes through
 * we return 0 (epoch), which renders as "—" via the portal's defensive
 * `fmtDateUtc` helper instead of crashing `new Date(NaN).toISOString()`.
 */
function coerceMs(raw: unknown): number {
  if (typeof raw === 'number' && Number.isFinite(raw)) return raw;
  if (typeof raw === 'bigint') return Number(raw);
  if (typeof raw === 'string') {
    const cleaned = raw.replace(/:int64$/i, '').trim();
    const n = Number(cleaned);
    return Number.isFinite(n) ? n : 0;
  }
  return 0;
}
