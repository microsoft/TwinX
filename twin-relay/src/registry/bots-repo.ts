// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Bots repository — type-safe CRUD with an in-memory cache.
//
// Reads stay synchronous (cache lookups). Mutations are async because the
// underlying backend may be a network store (Azure Table Storage). The
// cache is updated optimistically only after the backend write succeeds —
// so a failed Azure write doesn't desync the process state.
//
// Icon PNGs use the backend-neutral base64 row shape (Table converts it to
// Edm.Binary) and are exposed as Buffer | null on BotRecord.

import type { BotRow, BotStatus, ProvisioningMode } from './db.js';
import type { BotAuthPolicy, RegistryBackend } from './backend.js';
import { log } from '../shared/log.js';
import { processTeamsIcon } from '../shared/teams-icon.js';
import {
  parseCapabilityCard,
  type CapabilityCard,
} from './capability-card.js';

export type { BotStatus, ProvisioningMode } from './db.js';

export const BOT_DISPLAY_NAME_MAX_LENGTH = 30;

export class BotRevisionConflictError extends Error {}

export function effectiveBotEnabled(
  bot: Pick<BotRecord, 'status' | 'adminEnabled'>,
): boolean {
  if (bot.status !== 'active' && bot.status !== 'disabled') return false;
  return bot.adminEnabled ?? bot.status === 'active';
}

/** Canonical validation used by routes and every registry write path. */
export function normalizeBotDisplayName(value: string): string {
  const displayName = value.trim();
  if (!displayName) throw new Error('Display name is required');
  if (displayName.length > BOT_DISPLAY_NAME_MAX_LENGTH) {
    throw new Error(`Display name must be ${BOT_DISPLAY_NAME_MAX_LENGTH} characters or fewer`);
  }
  return displayName;
}

export interface BotRecord {
  ownerOid: string;
  ownerUpn: string;
  ownerDisplayName: string;
  botAppId: string;
  uamiName: string;
  uamiResourceId: string;
  azureBotName: string;
  azureBotResourceId?: string;
  displayName: string;
  manifestId: string;
  /** Per-bot manifest patch offset incremented on display-name or icon edits. */
  manifestRevision: number;
  iconColor: Buffer | null;
  iconOutline: Buffer | null;
  /** If set, teams-zip reads the icon files from disk under preset-icons/<slug>/. */
  presetSlug: string | null;
  status: BotStatus;
  /** Always populated (legacy rows default to 'auto'). */
  provisioningMode: ProvisioningMode;
  /** Enabled for new bots; existing preferences and the independent admin gate are preserved. */
  presenceNotificationsEnabled: boolean;
  /** Explicit initial Peer reception; absent on pre-rollout bots means off. */
  peerReceptionEnabled: boolean;
  /** True after Network eligibility has auto-enabled this bot once. */
  peerReceptionEligibilityApplied: boolean;
  /** Admin-only gates, independent of owner preferences; default true. */
  adminPeerSendEnabled: boolean;
  adminPeerReceiveEnabled: boolean;
  /** Admin override; null inherits active/disabled status. */
  adminEnabled: boolean | null;
  capabilityCard?: CapabilityCard;
  /** Last card version confirmed at Peer; 0 confirms withdrawal. */
  capabilityCardSyncedVersion?: number;
  /** Backend concurrency token used by owner/admin enable controls. */
  revision: string;
  /** ms-since-epoch of the last successful UAMI activity refresh, if any. */
  lastRefreshedAt?: number;
  createdAt: number;
  updatedAt: number;
}

export interface CreateBotInput {
  ownerOid: string;
  ownerUpn: string;
  ownerDisplayName: string;
  botAppId: string;
  uamiName: string;
  uamiResourceId: string;
  azureBotName: string;
  azureBotResourceId?: string;
  displayName: string;
  manifestId: string;
  iconColor?: Buffer | null;
  iconOutline?: Buffer | null;
  /** Set this INSTEAD of iconColor/iconOutline when the user picked a preset. */
  presetSlug?: string | null;
  status?: BotStatus;
  /** Defaults to 'auto' so existing call sites stay unchanged. */
  provisioningMode?: ProvisioningMode;
  peerReceptionEnabled?: boolean;
}

export interface UpdateBotAppearanceInput {
  displayName: string;
  /** Buffer replaces custom color icon, null clears it, undefined keeps current. */
  iconColor?: Buffer | null;
  /** Buffer replaces custom outline icon, null clears it, undefined keeps current. */
  iconOutline?: Buffer | null;
  /** Non-empty string switches to a preset (clearing custom bytes), null clears preset, undefined keeps current. */
  presetSlug?: string | null;
}

function rowToRecord(r: BotRow): BotRecord {
  return {
    ownerOid: r.ownerOid,
    ownerUpn: r.ownerUpn,
    ownerDisplayName: r.ownerDisplayName,
    botAppId: r.botAppId,
    uamiName: r.uamiName,
    uamiResourceId: r.uamiResourceId,
    azureBotName: r.azureBotName,
    azureBotResourceId: r.azureBotResourceId,
    displayName: r.displayName,
    manifestId: r.manifestId,
    manifestRevision: r.manifestRevision != null ? Math.max(0, Math.trunc(Number(r.manifestRevision)) || 0) : 0,
    iconColor: r.iconColor ? Buffer.from(r.iconColor, 'base64') : null,
    iconOutline: r.iconOutline ? Buffer.from(r.iconOutline, 'base64') : null,
    presetSlug: r.presetSlug ?? null,
    status: r.status,
    provisioningMode: r.provisioningMode ?? 'auto',
    presenceNotificationsEnabled: r.presenceNotificationsEnabled === true,
    peerReceptionEnabled: r.peerReceptionEnabled === true,
    peerReceptionEligibilityApplied: r.peerReceptionEligibilityApplied === true,
    adminPeerSendEnabled: r.adminPeerSendEnabled !== false,
    adminPeerReceiveEnabled: r.adminPeerReceiveEnabled !== false,
    adminEnabled: r.adminEnabled ?? null,
    capabilityCard: parseCapabilityCard(r.capabilityCardJson),
    capabilityCardSyncedVersion: r.capabilityCardSyncedVersion,
    revision: r.revision ?? '',
    lastRefreshedAt: r.lastRefreshedAt,
    createdAt: r.createdAt,
    updatedAt: r.updatedAt,
  };
}

function bufToB64(b: Buffer | null | undefined): string | null {
  if (!b) return null;
  return Buffer.isBuffer(b) ? b.toString('base64') : null;
}

export class BotsRepo {
  /** In-memory cache mirroring the backend rows. Reads hit this directly. */
  private rows: BotRow[] = [];
  private loadedAt: number | null = null;
  private reloadInFlight: Promise<void> | null = null;
  private reloadSequence = 0;
  private appliedReloadSequence = 0;

  constructor(private backend: RegistryBackend) {}

  /** Load all rows from the backend into memory. Call once at boot. */
  async init(): Promise<void> {
    await this.reload();
    log.info('[bots-repo] loaded', { count: this.rows.length, backend: this.backend.describe() });
  }

  /** Force always starts a new read; delay shares a full snapshot for up to 30 seconds. */
  async reload(mode: 'force' | 'delay' = 'force'): Promise<void> {
    const startedAt = Date.now();
    if (mode === 'delay') {
      const age = this.loadedAt === null ? Infinity : startedAt - this.loadedAt;
      if (age >= 0 && age < 30_000) return;
      if (this.reloadInFlight) return this.reloadInFlight;
    }
    const sequence = ++this.reloadSequence;
    log.info('[bots-repo] reload', {
      phase: 'start', mode, backend: this.backend.describe(), processId: process.pid, sequence,
    });
    const pending = (async () => {
      const rows = await this.backend.loadBots();
      // An older slow read must not roll back a newer completed force/delay read.
      if (sequence < this.appliedReloadSequence) return;
      this.rows = rows;
      this.appliedReloadSequence = sequence;
      // Count read latency toward snapshot age; failed reads never extend it.
      this.loadedAt = startedAt;
    })();
    this.reloadInFlight = pending;
    try {
      await pending;
    } finally {
      if (this.reloadInFlight === pending) this.reloadInFlight = null;
    }
  }

  /** Uncached policy read; never replace the full-row cache with a projection. */
  async readAuthPolicy(botAppId: string): Promise<Pick<BotRecord, keyof BotAuthPolicy> | null> {
    const row = await this.backend.loadBotAuthPolicy(botAppId);
    if (!row || row.status === 'deprovisioned') return null;
    return {
      botAppId: row.botAppId,
      ownerOid: row.ownerOid,
      status: row.status,
      adminEnabled: row.adminEnabled ?? null,
    };
  }

  listAll(): BotRecord[] {
    return this.rows
      .filter((b) => b.status !== 'deprovisioned')
      .sort((a, b) => b.createdAt - a.createdAt)
      .map(rowToRecord);
  }

  listActive(): BotRecord[] {
    return this.rows
      .filter((b) => b.status === 'active' || b.status === 'disabled')
      .sort((a, b) => b.createdAt - a.createdAt)
      .map(rowToRecord);
  }

  /** All non-deprovisioned bots owned by this user, newest first. */
  listByOwnerOid(ownerOid: string): BotRecord[] {
    return this.rows
      .filter((b) => b.ownerOid === ownerOid && b.status !== 'deprovisioned')
      .sort((a, b) => b.createdAt - a.createdAt)
      .map(rowToRecord);
  }

  getByBotAppId(botAppId: string): BotRecord | null {
    const row = this.rows.find((b) => b.botAppId === botAppId && b.status !== 'deprovisioned');
    return row ? rowToRecord(row) : null;
  }

  isDeprovisioned(botAppId: string): boolean {
    return this.rows.some((row) => row.botAppId === botAppId && row.status === 'deprovisioned');
  }

  getRetirement(botAppId: string) {
    const row = this.rows.find(b => b.botAppId === botAppId && (b.status === 'deprovisioning' || b.status === 'deprovisioned'));
    return row?.retirementJson ? { bot: rowToRecord(row), summary: row.retirementJson } : null;
  }

  private async saveUpdatedRow(next: BotRow, expectedRevision = next.revision): Promise<BotRecord> {
    try {
      next.revision = await this.backend.upsertBot(next, expectedRevision) ?? next.revision;
    } catch (err) {
      if ((err as { statusCode?: number }).statusCode === 412) {
        log.warn('[bots-repo] stale update rejected', { botAppId: next.botAppId });
        throw new BotRevisionConflictError('Bot changed; reload before retrying');
      }
      throw err;
    }
    // reload() may replace the row during the write; never publish over a newer revision.
    const current = this.rows.find((row) => row.botAppId === next.botAppId);
    if (current && current.revision === expectedRevision) Object.assign(current, next);
    return rowToRecord(next);
  }

  async create(input: CreateBotInput): Promise<BotRecord> {
    const iconColor = input.iconColor ? await processTeamsIcon(input.iconColor, 'color') : null;
    const iconOutline = input.iconOutline ? await processTeamsIcon(input.iconOutline, 'outline') : null;
    const now = Date.now();
    const row: BotRow = {
      ownerOid: input.ownerOid,
      ownerUpn: input.ownerUpn,
      ownerDisplayName: input.ownerDisplayName,
      botAppId: input.botAppId,
      uamiName: input.uamiName,
      uamiResourceId: input.uamiResourceId,
      azureBotName: input.azureBotName,
      azureBotResourceId: input.azureBotResourceId,
      displayName: normalizeBotDisplayName(input.displayName),
      manifestId: input.manifestId,
      manifestRevision: 0,
      iconColor: bufToB64(iconColor),
      iconOutline: bufToB64(iconOutline),
      presetSlug: input.presetSlug ?? null,
      status: input.status ?? 'pending',
      provisioningMode: input.provisioningMode ?? 'auto',
      presenceNotificationsEnabled: true,
      peerReceptionEnabled: input.peerReceptionEnabled === true,
      peerReceptionEligibilityApplied: false,
      adminPeerSendEnabled: true,
      adminPeerReceiveEnabled: true,
      adminEnabled: null,
      createdAt: now,
      updatedAt: now,
    };
    if (this.rows.some((b) => b.botAppId === input.botAppId)) {
      throw new Error(`botAppId ${input.botAppId} already registered`);
    }
    log.info('[bots-repo] create', {
      botAppId: input.botAppId,
      hasIconColor: Boolean(row.iconColor),
      iconColorB64Len: row.iconColor?.length ?? 0,
      hasIconOutline: Boolean(row.iconOutline),
      iconOutlineB64Len: row.iconOutline?.length ?? 0,
      presetSlug: row.presetSlug,
      provisioningMode: row.provisioningMode,
    });
    row.revision = await this.backend.upsertBot(row) ?? row.revision;
    this.rows.push(row);
    return rowToRecord(row);
  }

  async setStatus(
    botAppId: string,
    status: BotStatus,
    expectedRevision?: string,
    retirementJson?: string,
  ): Promise<BotRecord | null> {
    const row = this.rows.find((b) => b.botAppId === botAppId);
    if (!row) return null;
    if (expectedRevision && row.revision !== expectedRevision) throw new BotRevisionConflictError();
    const saved = await this.saveUpdatedRow({
      ...row, status, updatedAt: Math.max(Date.now(), row.updatedAt + 1),
      ...(retirementJson && { retirementJson }),
    }, expectedRevision);
    log.info('[bots-repo] lifecycle saved', { botAppId, status });
    return saved;
  }

  /** Stamp the last successful UAMI activity-refresh time (ms epoch). */
  async setLastRefreshedAt(botAppId: string, ts: number): Promise<void> {
    const row = this.rows.find((b) => b.botAppId === botAppId);
    if (!row) return;
    await this.saveUpdatedRow({
      ...row, lastRefreshedAt: ts, updatedAt: Math.max(Date.now(), row.updatedAt + 1),
    });
  }

  /** Transitional cleanup after Peer accepts or already owns the authoritative card. */
  async clearLegacyCapabilityCard(
    botAppId: string,
    expectedRevision: string,
  ): Promise<BotRecord | null> {
    const row = this.rows.find((candidate) => candidate.botAppId === botAppId);
    if (!row) return null;
    if (row.revision !== expectedRevision) throw new BotRevisionConflictError();
    return this.saveUpdatedRow({
      ...row,
      capabilityCardJson: undefined,
      capabilityCardSyncedVersion: undefined,
      updatedAt: Math.max(Date.now(), row.updatedAt + 1),
    }, expectedRevision);
  }

  async setIcons(botAppId: string, color: Buffer | null, outline: Buffer | null): Promise<void> {
    const canonicalColor = color ? await processTeamsIcon(color, 'color') : null;
    const canonicalOutline = outline ? await processTeamsIcon(outline, 'outline') : null;
    const row = this.rows.find((b) => b.botAppId === botAppId);
    if (!row) return;
    await this.saveUpdatedRow({
      ...row, iconColor: bufToB64(canonicalColor), iconOutline: bufToB64(canonicalOutline),
      updatedAt: Math.max(Date.now(), row.updatedAt + 1),
    });
  }

  async updateAppearance(
    botAppId: string,
    input: UpdateBotAppearanceInput,
    expectedRevision: string,
  ): Promise<{ bot: BotRecord; changed: boolean }> {
    const displayName = normalizeBotDisplayName(input.displayName);
    const row = this.rows.find((candidate) => candidate.botAppId === botAppId && candidate.status !== 'deprovisioned');
    if (!row) throw new Error(`botAppId ${botAppId} not found`);
    if (row.status !== 'active' && row.status !== 'disabled') {
      throw new Error(`Bot cannot be edited while ${row.status}`);
    }
    if (!expectedRevision || row.revision !== expectedRevision) throw new BotRevisionConflictError();

    let nextPresetSlug: string | null;
    let nextIconColor: string | null;
    let nextIconOutline: string | null;
    if (typeof input.presetSlug === 'string' && input.presetSlug) {
      nextPresetSlug = input.presetSlug;
      nextIconColor = null;
      nextIconOutline = null;
    } else {
      nextPresetSlug = input.presetSlug === null ? null : (row.presetSlug ?? null);
      const canonicalColor = input.iconColor === undefined
        ? undefined
        : input.iconColor ? await processTeamsIcon(input.iconColor, 'color') : null;
      const canonicalOutline = input.iconOutline === undefined
        ? undefined
        : input.iconOutline ? await processTeamsIcon(input.iconOutline, 'outline') : null;
      nextIconColor = canonicalColor === undefined ? row.iconColor : bufToB64(canonicalColor);
      nextIconOutline = canonicalOutline === undefined ? row.iconOutline : bufToB64(canonicalOutline);
    }

    const changed = displayName !== row.displayName
      || nextPresetSlug !== (row.presetSlug ?? null)
      || nextIconColor !== (row.iconColor ?? null)
      || nextIconOutline !== (row.iconOutline ?? null);
    if (!changed) return { bot: rowToRecord(row), changed: false };

    const saved = await this.saveUpdatedRow({
      ...row,
      displayName,
      presetSlug: nextPresetSlug,
      iconColor: nextIconColor,
      iconOutline: nextIconOutline,
      manifestRevision: (row.manifestRevision ?? 0) + 1,
      updatedAt: Math.max(Date.now(), row.updatedAt + 1),
    }, expectedRevision);
    log.info('[bots-repo] appearance saved', {
      botAppId,
      displayName,
      presetSlug: nextPresetSlug,
      hasIconColor: Boolean(nextIconColor),
      hasIconOutline: Boolean(nextIconOutline),
      manifestRevision: saved.manifestRevision,
    });
    return { bot: saved, changed: true };
  }

  async setAdminEnabled(
    botAppId: string,
    adminEnabled: boolean | null,
    expectedRevision: string,
  ): Promise<BotRecord> {
    const row = this.rows.find((candidate) => candidate.botAppId === botAppId);
    if (!row) throw new Error(`botAppId ${botAppId} not found`);
    if (!expectedRevision || row.revision !== expectedRevision) throw new BotRevisionConflictError();
    return this.saveUpdatedRow({
      ...row, adminEnabled, updatedAt: Math.max(Date.now(), row.updatedAt + 1),
    }, expectedRevision);
  }

  async setPresenceNotificationsEnabled(
    botAppId: string,
    enabled: boolean,
    expectedRevision: string,
  ): Promise<BotRecord> {
    if (typeof enabled !== 'boolean') throw new Error('invalid presence notification preference');
    const row = this.rows.find((candidate) => candidate.botAppId === botAppId);
    if (!row) throw new Error(`botAppId ${botAppId} not found`);
    if (!expectedRevision || row.revision !== expectedRevision) throw new BotRevisionConflictError();
    return this.saveUpdatedRow({
      ...row, presenceNotificationsEnabled: enabled,
      updatedAt: Math.max(Date.now(), row.updatedAt + 1),
    }, expectedRevision);
  }

  async setAdminPeerEnabled(
    botAppId: string,
    direction: 'send' | 'receive',
    enabled: boolean,
    expectedRevision: string,
  ): Promise<BotRecord> {
    if (!['send', 'receive'].includes(direction) || typeof enabled !== 'boolean') {
      throw new Error('invalid admin Peer setting');
    }
    const row = this.rows.find((candidate) => candidate.botAppId === botAppId);
    if (!row) throw new Error(`botAppId ${botAppId} not found`);
    if (!expectedRevision || row.revision !== expectedRevision) throw new BotRevisionConflictError();
    return this.saveUpdatedRow({
      ...row,
      [direction === 'send' ? 'adminPeerSendEnabled' : 'adminPeerReceiveEnabled']: enabled,
      updatedAt: Math.max(Date.now(), row.updatedAt + 1),
    }, expectedRevision);
  }

  async applyPeerReceptionEligibility(
    botAppId: string,
    enabled: boolean,
    expectedRevision: string,
  ): Promise<BotRecord> {
    const row = this.rows.find((candidate) => candidate.botAppId === botAppId);
    if (!row) throw new Error(`botAppId ${botAppId} not found`);
    if (!expectedRevision || row.revision !== expectedRevision) throw new BotRevisionConflictError();
    return this.saveUpdatedRow({
      ...row,
      peerReceptionEnabled: enabled,
      peerReceptionEligibilityApplied: true,
      updatedAt: Math.max(Date.now(), row.updatedAt + 1),
    }, expectedRevision);
  }

  async setPeerReceptionEnabled(
    botAppId: string,
    enabled: boolean,
    expectedRevision: string,
  ): Promise<BotRecord> {
    const row = this.rows.find((candidate) => candidate.botAppId === botAppId);
    if (!row) throw new Error(`botAppId ${botAppId} not found`);
    if (!expectedRevision || row.revision !== expectedRevision) throw new BotRevisionConflictError();
    return this.saveUpdatedRow({
      ...row,
      peerReceptionEnabled: enabled,
      // An explicit owner choice completes the one-time eligibility policy too.
      peerReceptionEligibilityApplied: true,
      updatedAt: Math.max(Date.now(), row.updatedAt + 1),
    }, expectedRevision);
  }

  /**
   * Refresh `ownerUpn` / `ownerDisplayName` on every bot owned by this OID
   * to match what AAD just returned at sign-in. Fixes two failure modes:
   *   1. Stale display name after the owner's AAD profile is updated.
   *   2. A bot row seeded with the wrong owner-name string (e.g. a manual
   *      out-of-band insert).
   * Skips rows that already match — no-op write avoidance keeps Table
   * Storage traffic low. Returns the number of rows actually refreshed.
   */
  async refreshOwnerOnSignIn(ownerOid: string, ownerUpn: string, ownerDisplayName: string): Promise<number> {
    if (!ownerOid) return 0;
    let refreshed = 0;
    for (const row of this.rows) {
      if (row.ownerOid !== ownerOid) continue;
      const upnChanged = ownerUpn && row.ownerUpn !== ownerUpn;
      const nameChanged = ownerDisplayName && row.ownerDisplayName !== ownerDisplayName;
      if (!upnChanged && !nameChanged) continue;
      try {
        await this.saveUpdatedRow({
          ...row,
          ownerUpn: upnChanged ? ownerUpn : row.ownerUpn,
          ownerDisplayName: nameChanged ? ownerDisplayName : row.ownerDisplayName,
          updatedAt: Math.max(Date.now(), row.updatedAt + 1),
        });
        refreshed += 1;
      } catch (err) {
        log.warn('[bots-repo] refreshOwnerOnSignIn upsert failed', {
          botAppId: row.botAppId,
          err: (err as Error).message,
        });
      }
    }
    if (refreshed > 0) {
      log.info('[bots-repo] refreshed owner on sign-in', {
        oid: ownerOid.slice(0, 8),
        rows: refreshed,
      });
    }
    return refreshed;
  }

  async deleteHard(botAppId: string): Promise<void> {
    const idx = this.rows.findIndex((b) => b.botAppId === botAppId);
    if (idx < 0) return;
    await this.backend.deleteBot(this.rows[idx].botAppId);
    this.rows.splice(idx, 1);
  }
}
