// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Durable, singleton settings owned by portal administrators.
//
// Cloud uses its own Azure Table (`adminsettings`), deliberately separate from
// the bot/user registry. Local development uses one adjacent JSON file with the
// same values and a revision token.

import { DefaultAzureCredential } from '@azure/identity';
import { TableClient, TableServiceClient, type TableEntity } from '@azure/data-tables';
import { closeSync, existsSync, mkdirSync, openSync, readFileSync, renameSync, statSync, unlinkSync, writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';

import type { AppConfig } from '../config.js';
import type { PresenceRetention } from '../registry/presence-history.js';
import { defaultBotOfflineAutoReply, DEFAULT_BOT_OFFLINE_AUTO_REPLY } from '../relay/offline-notice.js';
import { log } from '../shared/log.js';
import { instanceTableName } from '../shared/instance-config.js';
import { defaultTeamsManifestTemplate, normalizeTeamsManifestTemplate } from './teams-manifest-template.js';
import { ManifestVersions, ManifestVersionError } from './manifest-versions.js';

export const ADMIN_SETTINGS_TABLE_NAME = 'adminsettings';
export const ADMIN_SETTINGS_PARTITION_KEY = 'portal';
export const ADMIN_SETTINGS_ROW_KEY = 'settings';
export const ADMIN_SETTINGS_CACHE_TTL_MS = 30_000;
export const BOT_OFFLINE_AUTO_REPLY_MAX_LENGTH = 2_000;
export const DEFAULT_PEER_MESSAGE_RATE_LIMIT_PER_HOUR = 60;
const LEGACY_GENERIC_BOT_OFFLINE_AUTO_REPLY =
  DEFAULT_BOT_OFFLINE_AUTO_REPLY.replace('{{twinName}}', 'This Twin');
const LOCAL_UPDATE_LOCK_STALE_MS = 10_000;
export const STRONG_CSP_MODES = ['off', 'report-only', 'enforce-nonce', 'enforce-all'] as const;
export type StrongCspMode = typeof STRONG_CSP_MODES[number];
export const CSP_REPORT_URI_MAX_LENGTH = 256;

export interface StrongCspConfig {
  mode: StrongCspMode;
  reportUri?: string;
}

export interface AdminSettings {
  /** Absent only while an older singleton is being initialized. */
  teamsManifestTemplate?: string;
  botOfflineAutoReply: string;
  presenceNotificationsEnabled: boolean;
  peerMessagesEnabled: boolean;
  peerTeamsMessageIdEnabled: boolean;
  creatorSelfEnrollmentEnabled?: boolean;
  peerSelfEnrollmentEnabled?: boolean;
  peerMessageRateLimitEnabled: boolean;
  peerMessageRateLimitPerHour: number;
  connectorFallbackEnabled: boolean;
  strongCspMode: StrongCspMode;
  cspReportUri?: string;
  presenceRetention: PresenceRetention;
  /** Azure ETag in cloud; monotonic local revision in development. */
  revision: string;
}

export interface AdminSettingsInput {
  /** Older callers omit this field; preserve the saved template. */
  teamsManifestTemplate?: string;
  botOfflineAutoReply: string;
  /** Omitted by older clients: preserve the durable current value. */
  presenceNotificationsEnabled?: boolean;
  peerMessagesEnabled?: boolean;
  peerTeamsMessageIdEnabled?: boolean;
  creatorSelfEnrollmentEnabled?: boolean;
  peerSelfEnrollmentEnabled?: boolean;
  peerMessageRateLimitEnabled?: boolean;
  peerMessageRateLimitPerHour?: number;
  connectorFallbackEnabled?: boolean;
  strongCspMode?: StrongCspMode;
  /** Empty string clears the persisted report URI; undefined preserves it. */
  cspReportUri?: string;
  presenceRetention?: Partial<PresenceRetention>;
}

interface RetentionFields {
  presenceRetentionDays?: number;
  presenceMaxRecordsPerBot?: number;
}

interface AdminSettingsEntity extends TableEntity, RetentionFields {
  creatorSelfEnrollmentEnabled?: boolean;
  peerSelfEnrollmentEnabled?: boolean;
  teamsManifestTemplate?: string;
  botOfflineAutoReply: string;
  presenceNotificationsEnabled?: boolean;
  peerMessagesEnabled?: boolean;
  peerTeamsMessageIdEnabled?: boolean;
  peerMessageRateLimitEnabled?: boolean;
  peerMessageRateLimitPerHour?: number;
  connectorFallbackEnabled?: boolean;
  strongCspMode?: string;
  cspReportUri?: string;
}

interface LocalSettingsFile extends RetentionFields {
  creatorSelfEnrollmentEnabled?: boolean;
  peerSelfEnrollmentEnabled?: boolean;
  teamsManifestTemplate?: string;
  version: 1;
  revision: number;
  botOfflineAutoReply: string;
  presenceNotificationsEnabled?: boolean;
  peerMessagesEnabled?: boolean;
  peerTeamsMessageIdEnabled?: boolean;
  peerMessageRateLimitEnabled?: boolean;
  peerMessageRateLimitPerHour?: number;
  connectorFallbackEnabled?: boolean;
  strongCspMode?: StrongCspMode;
  cspReportUri?: string;
}

export class AdminSettingsConflictError extends Error {
  constructor() {
    super('Admin settings changed elsewhere. Reload and try again.');
    this.name = 'AdminSettingsConflictError';
  }
}

export class AdminSettingsValidationError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'AdminSettingsValidationError';
  }
}

export function normalizePeerMessageRateLimitPerHour(value: unknown): number {
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 1) {
    throw new AdminSettingsValidationError('Peer message rate limit must be a positive safe integer.');
  }
  return value;
}

export function normalizeStrongCspMode(value: unknown): StrongCspMode {
  if (typeof value !== 'string' || !STRONG_CSP_MODES.includes(value as StrongCspMode)) {
    throw new AdminSettingsValidationError('Choose Off, Report-Only, Enforce Nonces, or Enforce All for Strong CSP.');
  }
  return value as StrongCspMode;
}

export function normalizeCspReportUri(value: unknown): string {
  if (typeof value !== 'string') {
    throw new AdminSettingsValidationError('CSP report URI must be an HTTPS URL or empty.');
  }
  const trimmed = value.trim();
  if (!trimmed) return '';
  if (trimmed.length > CSP_REPORT_URI_MAX_LENGTH || /[\u0000-\u0020\u007f;,]/.test(trimmed)) {
    throw new AdminSettingsValidationError(
      `CSP report URI must be an HTTPS URL (${CSP_REPORT_URI_MAX_LENGTH} characters or fewer, no spaces or semicolons).`,
    );
  }
  let parsed: URL;
  try {
    parsed = new URL(trimmed);
  } catch {
    throw new AdminSettingsValidationError('CSP report URI must be a valid HTTPS URL.');
  }
  if (parsed.protocol !== 'https:' || parsed.username || parsed.password || parsed.hash) {
    throw new AdminSettingsValidationError('CSP report URI must be an HTTPS URL without credentials or fragments.');
  }
  return trimmed;
}

function storedStrongCspMode(_value: unknown): StrongCspMode {
  return 'enforce-all';
}

function storedCspReportUri(value: unknown): string | undefined {
  if (typeof value !== 'string' || !value.trim()) return undefined;
  try {
    return normalizeCspReportUri(value) || undefined;
  } catch {
    return undefined;
  }
}

export function normalizePresenceRetention(value: unknown, current?: PresenceRetention): PresenceRetention {
  if (!value || typeof value !== 'object' || Array.isArray(value)) {
    throw new AdminSettingsValidationError('Presence retention must specify retentionDays and maxRecordsPerBot.');
  }
  const { retentionDays, maxRecordsPerBot } = { ...current, ...value } as PresenceRetention;
  if (typeof retentionDays !== 'number' || !Number.isInteger(retentionDays) || retentionDays < 1 || retentionDays > 365) {
    throw new AdminSettingsValidationError('Presence retention days must be an integer from 1 to 365.');
  }
  if (typeof maxRecordsPerBot !== 'number' || !Number.isInteger(maxRecordsPerBot) || maxRecordsPerBot < 1 || maxRecordsPerBot > 10_000) {
    throw new AdminSettingsValidationError('Presence retention maximum records per bot must be an integer from 1 to 10000.');
  }
  return { retentionDays, maxRecordsPerBot };
}

function storedRetention(data: RetentionFields): PresenceRetention {
  return normalizePresenceRetention({
    retentionDays: data.presenceRetentionDays ?? 7,
    maxRecordsPerBot: data.presenceMaxRecordsPerBot ?? 100,
  });
}

type CompleteSettingsInput = Omit<Required<AdminSettingsInput>, 'presenceRetention' | 'cspReportUri'> & {
  cspReportUri: string;
  presenceRetention: PresenceRetention;
};

function persistedInput(input: CompleteSettingsInput) {
  const { presenceRetention, ...rest } = input;
  return {
    ...rest,
    presenceRetentionDays: presenceRetention.retentionDays,
    presenceMaxRecordsPerBot: presenceRetention.maxRecordsPerBot,
  };
}

/** Plain text only: normalize line endings, trim outer whitespace, retain
 * interior line breaks/tabs, and reject controls that Teams cannot safely use. */
export function normalizeBotOfflineAutoReply(value: unknown): string {
  if (typeof value !== 'string') {
    throw new AdminSettingsValidationError('Bot offline auto-reply is required.');
  }
  const text = value.replace(/\r\n?/g, '\n').trim();
  if (!text) {
    throw new AdminSettingsValidationError('Bot offline auto-reply cannot be empty.');
  }
  if (text.length > BOT_OFFLINE_AUTO_REPLY_MAX_LENGTH) {
    throw new AdminSettingsValidationError(
      `Bot offline auto-reply must be ${BOT_OFFLINE_AUTO_REPLY_MAX_LENGTH} characters or fewer.`,
    );
  }
  for (const char of text) {
    const code = char.codePointAt(0)!;
    if ((code <= 0x1f && code !== 0x09 && code !== 0x0a) || (code >= 0x7f && code <= 0x9f)) {
      throw new AdminSettingsValidationError(
        'Bot offline auto-reply may contain only plain text, spaces, tabs, and line breaks.',
      );
    }
  }
  return text;
}

function normalizeInput(input: AdminSettingsInput): AdminSettingsInput {
  for (const key of ['creatorSelfEnrollmentEnabled', 'peerSelfEnrollmentEnabled'] as const) {
    if (input[key] !== undefined && typeof input[key] !== 'boolean') {
      throw new AdminSettingsValidationError('Self-enrollment must be enabled or disabled.');
    }
  }
  if (input.presenceNotificationsEnabled !== undefined && typeof input.presenceNotificationsEnabled !== 'boolean') {
    throw new AdminSettingsValidationError('Presence notifications must be enabled or disabled.');
  }
  if (input.peerMessagesEnabled !== undefined && typeof input.peerMessagesEnabled !== 'boolean') {
    throw new AdminSettingsValidationError('Peer messages must be enabled or disabled.');
  }
  if (input.peerTeamsMessageIdEnabled !== undefined && typeof input.peerTeamsMessageIdEnabled !== 'boolean') {
    throw new AdminSettingsValidationError('Peer Teams message ID passthrough must be enabled or disabled.');
  }
  if (input.peerMessageRateLimitEnabled !== undefined && typeof input.peerMessageRateLimitEnabled !== 'boolean') {
    throw new AdminSettingsValidationError('Peer message rate limiting must be enabled or disabled.');
  }
  if (input.connectorFallbackEnabled !== undefined && typeof input.connectorFallbackEnabled !== 'boolean') {
    throw new AdminSettingsValidationError('Connector fallback must be enabled or disabled.');
  }
  return {
    teamsManifestTemplate: input.teamsManifestTemplate === undefined
      ? undefined : normalizeTeamsManifestTemplate(input.teamsManifestTemplate),
    botOfflineAutoReply: normalizeBotOfflineAutoReply(input.botOfflineAutoReply),
    presenceNotificationsEnabled: input.presenceNotificationsEnabled,
    peerMessagesEnabled: input.peerMessagesEnabled,
    peerTeamsMessageIdEnabled: input.peerTeamsMessageIdEnabled,
    creatorSelfEnrollmentEnabled: input.creatorSelfEnrollmentEnabled,
    peerSelfEnrollmentEnabled: input.peerSelfEnrollmentEnabled,
    peerMessageRateLimitEnabled: input.peerMessageRateLimitEnabled,
    peerMessageRateLimitPerHour: input.peerMessageRateLimitPerHour === undefined
      ? undefined : normalizePeerMessageRateLimitPerHour(input.peerMessageRateLimitPerHour),
    connectorFallbackEnabled: input.connectorFallbackEnabled,
    strongCspMode: input.strongCspMode === undefined
      ? undefined : normalizeStrongCspMode(input.strongCspMode),
    cspReportUri: input.cspReportUri === undefined
      ? undefined : normalizeCspReportUri(input.cspReportUri),
    presenceRetention: input.presenceRetention,
  };
}

function clone(settings: AdminSettings): AdminSettings {
  return { ...settings, presenceRetention: { ...settings.presenceRetention } };
}

function statusCode(err: unknown): number | undefined {
  return typeof err === 'object' && err !== null && 'statusCode' in err
    ? (err as { statusCode?: number }).statusCode
    : undefined;
}

function isAlreadyExists(err: unknown): boolean {
  return err instanceof AdminSettingsConflictError
    || statusCode(err) === 409
    || /EntityAlreadyExists|already exists/i.test(
    err instanceof Error ? err.message : String(err),
  );
}

function isTableAlreadyExists(err: unknown): boolean {
  return /TableAlreadyExists|already exists/i.test(err instanceof Error ? err.message : String(err));
}

function readLocalFile(path: string): LocalSettingsFile | null {
  if (!existsSync(path)) return null;
  try {
    const parsed = JSON.parse(readFileSync(path, 'utf8')) as Partial<LocalSettingsFile>;
    if (
      parsed.version !== 1
      || !Number.isSafeInteger(parsed.revision)
      || (parsed.revision ?? 0) < 1
      || typeof parsed.botOfflineAutoReply !== 'string'
    ) {
      throw new Error('invalid shape');
    }
    return parsed as LocalSettingsFile;
  } catch (err) {
    throw new Error(`admin settings file at ${path} is corrupt: ${(err as Error).message}`);
  }
}

function localSnapshot(data: LocalSettingsFile): AdminSettings {
  return {
    teamsManifestTemplate: data.teamsManifestTemplate === undefined
      ? undefined : normalizeTeamsManifestTemplate(data.teamsManifestTemplate),
    botOfflineAutoReply: storedOfflineReply(data.botOfflineAutoReply),
    presenceNotificationsEnabled: data.presenceNotificationsEnabled === true,
    peerMessagesEnabled: data.peerMessagesEnabled === true,
    peerTeamsMessageIdEnabled: data.peerTeamsMessageIdEnabled === true,
    creatorSelfEnrollmentEnabled: data.creatorSelfEnrollmentEnabled,
    peerSelfEnrollmentEnabled: data.peerSelfEnrollmentEnabled,
    peerMessageRateLimitEnabled: data.peerMessageRateLimitEnabled !== false,
    peerMessageRateLimitPerHour: normalizePeerMessageRateLimitPerHour(
      data.peerMessageRateLimitPerHour ?? DEFAULT_PEER_MESSAGE_RATE_LIMIT_PER_HOUR),
    connectorFallbackEnabled: data.connectorFallbackEnabled === true,
    strongCspMode: storedStrongCspMode(data.strongCspMode),
    ...(storedCspReportUri(data.cspReportUri) ? { cspReportUri: storedCspReportUri(data.cspReportUri) } : {}),
    presenceRetention: storedRetention(data),
    revision: `local:${data.revision}`,
  };
}

function storedOfflineReply(value: unknown): string {
  const normalized = normalizeBotOfflineAutoReply(value);
  const currentDefault = defaultBotOfflineAutoReply();
  if (normalized === LEGACY_GENERIC_BOT_OFFLINE_AUTO_REPLY || normalized === currentDefault.replace('{{twinName}}', 'This Twin')) {
    return currentDefault;
  }
  return normalized;
}

function localRevision(revision: string): number | null {
  const match = /^local:(\d+)$/.exec(revision);
  if (!match) return null;
  const value = Number(match[1]);
  return Number.isSafeInteger(value) && value >= 1 ? value : null;
}

function writeLocalFileAtomic(path: string, data: LocalSettingsFile): void {
  const tmp = `${path}.${process.pid}.tmp`;
  writeFileSync(tmp, JSON.stringify(data, null, 2), 'utf8');
  try {
    renameSync(tmp, path);
  } finally {
    if (existsSync(tmp)) unlinkSync(tmp);
  }
}

function processIsAlive(pid: unknown): boolean {
  if (typeof pid !== 'number' || !Number.isSafeInteger(pid) || pid <= 0) return false;
  try {
    process.kill(pid, 0);
    return true;
  } catch (err) {
    return (err as NodeJS.ErrnoException).code === 'EPERM';
  }
}

function recoverStaleLocalLock(lockPath: string): boolean {
  let mtimeMs: number;
  try {
    mtimeMs = statSync(lockPath).mtimeMs;
  } catch {
    return true;
  }
  if (Date.now() - mtimeMs < LOCAL_UPDATE_LOCK_STALE_MS) return false;

  let pid: unknown;
  try {
    pid = JSON.parse(readFileSync(lockPath, 'utf8')).pid;
  } catch {
    // A malformed lock is recoverable only after the same bounded age.
  }
  if (processIsAlive(pid)) return false;

  const stalePath = `${lockPath}.${process.pid}.${Date.now()}.stale`;
  try {
    renameSync(lockPath, stalePath);
  } catch {
    return false;
  }
  try {
    unlinkSync(stalePath);
  } catch {
    // The renamed lock is no longer blocking; leave cleanup to the OS/admin.
  }
  return true;
}

function openLocalUpdateLock(settingsPath: string): { fd: number; path: string } {
  const lockPath = `${settingsPath}.lock`;
  for (let attempt = 0; attempt < 2; attempt++) {
    try {
      const fd = openSync(lockPath, 'wx');
      try {
        writeFileSync(fd, JSON.stringify({ pid: process.pid, createdAt: Date.now() }), 'utf8');
      } catch (err) {
        closeSync(fd);
        try {
          unlinkSync(lockPath);
        } catch {
          // A failed lock cleanup is safer than deleting an unknown lock.
        }
        throw err;
      }
      return { fd, path: lockPath };
    } catch (err) {
      if ((err as NodeJS.ErrnoException).code !== 'EEXIST') throw err;
      if (attempt === 0 && recoverStaleLocalLock(lockPath)) continue;
      throw new AdminSettingsConflictError();
    }
  }
  throw new AdminSettingsConflictError();
}

/**
 * One deliberately small store, not a generic settings provider:
 * - Table mode uses one fixed singleton entity and ETag replace.
 * - Local mode mirrors the same compare-and-replace contract with a revision
 *   inside an adjacent inter-process lock.
 */
export class AdminSettingsStore {
  readonly manifestVersions: ManifestVersions;
  private readonly table: TableClient | null;
  private readonly tableService: TableServiceClient | null;
  private readonly localPath: string | null;
  private readonly tableName = instanceTableName(ADMIN_SETTINGS_TABLE_NAME);
  private cached: { value: AdminSettings; loadedAt: number } | null = null;
  private reloadInFlight: Promise<AdminSettings> | null = null;
  private cacheGeneration = 0;

  private constructor(opts: {
    table?: TableClient;
    tableService?: TableServiceClient;
    localPath?: string;
  }) {
    this.table = opts.table ?? null;
    this.tableService = opts.tableService ?? null;
    this.localPath = opts.localPath ?? null;
    this.manifestVersions = new ManifestVersions({
      table: this.table,
      localDir: this.localPath ? join(dirname(this.localPath), 'manifest-templates') : '',
      replaceLocalHead: (path, head, expectedRevision) => {
        let lock: ReturnType<typeof openLocalUpdateLock>;
        try { lock = openLocalUpdateLock(path); } catch (err) {
          if (err instanceof AdminSettingsConflictError) throw new ManifestVersionError(412, 'Another template activation is in progress. Refresh and retry.');
          throw err;
        }
        try {
          const current = JSON.parse(readFileSync(path, 'utf8')) as { revision: string };
          if (current.revision !== expectedRevision) throw new ManifestVersionError(412, 'Active template changed elsewhere. Refresh before enabling.');
          const tmp = `${path}.${process.pid}.tmp`;
          writeFileSync(tmp, JSON.stringify(head), 'utf8');
          try { renameSync(tmp, path); } finally { if (existsSync(tmp)) unlinkSync(tmp); }
        } finally {
          closeSync(lock.fd);
          unlinkSync(lock.path);
        }
      },
    });
  }

  static local(settingsPath: string): AdminSettingsStore {
    return new AdminSettingsStore({
      localPath: join(dirname(settingsPath), 'admin-settings.json'),
    });
  }

  static table(endpoint: string): AdminSettingsStore {
    const credential = new DefaultAzureCredential();
    return new AdminSettingsStore({
      table: new TableClient(endpoint, instanceTableName(ADMIN_SETTINGS_TABLE_NAME), credential),
      tableService: new TableServiceClient(endpoint, credential),
    });
  }

  describe(): string {
    return this.table
      ? `table:${this.tableName}`
      : `json:${this.localPath}`;
  }

  async init(): Promise<void> {
    if (this.tableService) {
      try {
        await this.tableService.createTable(this.tableName);
        log.info('[admin-settings/table] table ensured', { table: this.tableName });
      } catch (err) {
        if (!isTableAlreadyExists(err)) throw new Error(`createTable failed: ${(err as Error).message}`);
      }
    } else if (this.localPath) {
      mkdirSync(dirname(this.localPath), { recursive: true });
    }

    let settings = await this.readPersisted();
    if (!settings) {
      const initial: AdminSettingsInput = {
        botOfflineAutoReply: defaultBotOfflineAutoReply(),
        teamsManifestTemplate: defaultTeamsManifestTemplate(),
        presenceNotificationsEnabled: false,
        peerMessagesEnabled: false,
        peerTeamsMessageIdEnabled: false,
        connectorFallbackEnabled: false,
      };
      try {
        settings = await this.createInitial(initial);
      } catch (err) {
        if (!isAlreadyExists(err)) throw err;
        settings = await this.readPersisted();
        if (!settings) throw new Error('admin settings appeared concurrently but could not be read');
      }
    }
    for (let attempt = 0; settings.teamsManifestTemplate === undefined && attempt < 3; attempt++) {
      try {
        settings = await this.update({ ...settings, teamsManifestTemplate: defaultTeamsManifestTemplate() }, settings.revision);
      } catch (err) {
        if (!(err instanceof AdminSettingsConflictError)) throw err;
        const fresh = await this.readPersisted();
        if (!fresh) throw new Error('admin settings disappeared while initializing manifest template');
        settings = fresh;
      }
    }
    if (settings.teamsManifestTemplate === undefined) throw new Error('manifest template initialization conflicted; retry startup');
    await this.manifestVersions.init(settings.teamsManifestTemplate);
    this.cached = { value: settings, loadedAt: Date.now() };
    log.info('[admin-settings] loaded', {
      backend: this.describe(),
    });
  }

  getCached(): AdminSettings {
    if (!this.cached) throw new Error('AdminSettingsStore not initialized');
    return clone(this.cached.value);
  }

  /**
   * Offline replies allow up to 30 seconds of cross-worker convergence. A
   * single shared promise prevents a burst of offline messages from stampeding
   * Azure Table when the cache expires.
   */
  async reload(force = false): Promise<AdminSettings> {
    const now = Date.now();
    if (!force && this.cached && now - this.cached.loadedAt < ADMIN_SETTINGS_CACHE_TTL_MS) {
      return clone(this.cached.value);
    }
    if (!this.reloadInFlight) {
      const generation = this.cacheGeneration;
      this.reloadInFlight = (async () => {
        const current = await this.readPersisted();
        if (!current) throw new Error('admin settings are missing');
        // A slower read that began before our own conditional write must not
        // roll the cache back after that write commits.
        if (generation !== this.cacheGeneration && this.cached) return this.cached.value;
        this.cached = { value: current, loadedAt: Date.now() };
        return current;
      })().finally(() => {
        this.reloadInFlight = null;
      });
    }
    return clone(await this.reloadInFlight);
  }

  /** Re-read the durable gate immediately before any presence notification. */
  async readPresenceNotificationsEnabled(): Promise<boolean> {
    const current = await this.readPersisted();
    if (!current) throw new Error('admin settings are missing');
    return current.presenceNotificationsEnabled;
  }

  async readPeerMessagesEnabled(): Promise<boolean> {
    const current = await this.readPersisted();
    if (!current) throw new Error('admin settings are missing');
    return current.peerMessagesEnabled;
  }

  async readPeerTeamsMessageIdEnabled(): Promise<boolean> {
    const current = await this.readPersisted();
    if (!current) throw new Error('admin settings are missing');
    return current.peerTeamsMessageIdEnabled;
  }

  async readPeerMessageRateLimit(): Promise<{ enabled: boolean; perHour: number }> {
    const current = await this.readPersisted();
    if (!current) throw new Error('admin settings are missing');
    return { enabled: current.peerMessageRateLimitEnabled, perHour: current.peerMessageRateLimitPerHour };
  }

  async readConnectorFallbackEnabled(): Promise<boolean> {
    if (this.table) {
      const current = await this.table.getEntity<AdminSettingsEntity>(
        ADMIN_SETTINGS_PARTITION_KEY, ADMIN_SETTINGS_ROW_KEY,
        { queryOptions: { select: ['connectorFallbackEnabled'] } },
      );
      return current.connectorFallbackEnabled === true;
    }
    const current = await this.readPersisted();
    if (!current) throw new Error('admin settings are missing');
    return current.connectorFallbackEnabled;
  }

  async readPresenceRetention(): Promise<PresenceRetention> {
    const current = await this.readPersisted();
    if (!current) throw new Error('admin settings are missing');
    return current.presenceRetention;
  }

  /** Fast per-request Strong CSP view: always enforced at maximum (M2 + M3) in OSS. */
  getStrongCspConfig(): StrongCspConfig {
    const reportUri = storedCspReportUri(process.env.TWIN_CSP_REPORT_URI);
    return reportUri ? { mode: 'enforce-all', reportUri } : { mode: 'enforce-all' };
  }

  /** Package downloads must see the durable template, without a cache delay. */
  async readTeamsManifestTemplate(): Promise<string> {
    return this.manifestVersions.activeTemplate();
  }

  private async readLegacyManifestTemplate(): Promise<string> {
    const current = await this.readPersisted();
    if (current?.teamsManifestTemplate === undefined) throw new Error('Teams manifest template is not initialized');
    return current.teamsManifestTemplate;
  }

  async getOfflineAutoReply(): Promise<string> {
    try {
      return (await this.reload()).botOfflineAutoReply;
    } catch {
      // The offline path is advisory. A transient Table outage must not
      // suppress a useful reply when this worker has a valid recent value.
      return this.getCached().botOfflineAutoReply;
    }
  }

  async update(input: AdminSettingsInput, expectedRevision: string): Promise<AdminSettings> {
    const normalized = normalizeInput(input);
    if (!expectedRevision) throw new AdminSettingsConflictError();
    const rateLimit = await this.readPeerMessageRateLimit();
    const current = await this.readPersisted();
    if (!current) throw new Error('admin settings are missing');
    const next: CompleteSettingsInput = {
      ...normalized,
      teamsManifestTemplate: normalized.teamsManifestTemplate ?? await this.readLegacyManifestTemplate(),
      presenceNotificationsEnabled: normalized.presenceNotificationsEnabled
        ?? await this.readPresenceNotificationsEnabled(),
      peerMessagesEnabled: normalized.peerMessagesEnabled
        ?? await this.readPeerMessagesEnabled(),
      peerTeamsMessageIdEnabled: normalized.peerTeamsMessageIdEnabled
        ?? await this.readPeerTeamsMessageIdEnabled(),
      creatorSelfEnrollmentEnabled: normalized.creatorSelfEnrollmentEnabled
        ?? current.creatorSelfEnrollmentEnabled ?? (process.env.TWIN_CREATOR_SELF_ENROLLMENT_ENABLED === 'true'),
      peerSelfEnrollmentEnabled: normalized.peerSelfEnrollmentEnabled
        ?? current.peerSelfEnrollmentEnabled ?? true,
      peerMessageRateLimitEnabled: normalized.peerMessageRateLimitEnabled ?? rateLimit.enabled,
      peerMessageRateLimitPerHour: normalized.peerMessageRateLimitPerHour ?? rateLimit.perHour,
      connectorFallbackEnabled: normalized.connectorFallbackEnabled
        ?? await this.readConnectorFallbackEnabled(),
      strongCspMode: 'enforce-all',
      cspReportUri: '',
      presenceRetention: normalizePresenceRetention(
        normalized.presenceRetention === undefined ? {} : normalized.presenceRetention,
        await this.readPresenceRetention(),
      ),
    };
    const saved = this.table
      ? await this.updateTable(next, expectedRevision)
      : await this.updateLocal(next, expectedRevision);
    this.cacheGeneration++;
    this.cached = { value: saved, loadedAt: Date.now() };
    return clone(saved);
  }

  private async readPersisted(): Promise<AdminSettings | null> {
    if (this.table) {
      try {
        const entity = await this.table.getEntity<AdminSettingsEntity>(
          ADMIN_SETTINGS_PARTITION_KEY,
          ADMIN_SETTINGS_ROW_KEY,
        );
        return {
          teamsManifestTemplate: entity.teamsManifestTemplate === undefined
            ? undefined : normalizeTeamsManifestTemplate(entity.teamsManifestTemplate),
          botOfflineAutoReply: storedOfflineReply(entity.botOfflineAutoReply),
          presenceNotificationsEnabled: entity.presenceNotificationsEnabled === true,
          peerMessagesEnabled: entity.peerMessagesEnabled === true,
          peerTeamsMessageIdEnabled: entity.peerTeamsMessageIdEnabled === true,
          creatorSelfEnrollmentEnabled: entity.creatorSelfEnrollmentEnabled,
          peerSelfEnrollmentEnabled: entity.peerSelfEnrollmentEnabled,
          peerMessageRateLimitEnabled: entity.peerMessageRateLimitEnabled !== false,
          peerMessageRateLimitPerHour: normalizePeerMessageRateLimitPerHour(
            entity.peerMessageRateLimitPerHour ?? DEFAULT_PEER_MESSAGE_RATE_LIMIT_PER_HOUR),
          connectorFallbackEnabled: entity.connectorFallbackEnabled === true,
          strongCspMode: storedStrongCspMode(entity.strongCspMode),
          ...(storedCspReportUri(entity.cspReportUri) ? { cspReportUri: storedCspReportUri(entity.cspReportUri) } : {}),
          presenceRetention: storedRetention(entity),
          revision: entity.etag,
        };
      } catch (err) {
        if (statusCode(err) === 404) return null;
        throw err;
      }
    }
    if (!this.localPath) throw new Error('AdminSettingsStore has no backend');
    const local = readLocalFile(this.localPath);
    return local ? localSnapshot(local) : null;
  }

  private async createInitial(input: AdminSettingsInput): Promise<AdminSettings> {
    const next: CompleteSettingsInput = {
      ...normalizeInput(input),
      teamsManifestTemplate: normalizeTeamsManifestTemplate(input.teamsManifestTemplate ?? defaultTeamsManifestTemplate()),
      presenceNotificationsEnabled: input.presenceNotificationsEnabled ?? false,
      peerMessagesEnabled: input.peerMessagesEnabled ?? false,
      peerTeamsMessageIdEnabled: input.peerTeamsMessageIdEnabled ?? false,
      creatorSelfEnrollmentEnabled: input.creatorSelfEnrollmentEnabled ?? (process.env.TWIN_CREATOR_SELF_ENROLLMENT_ENABLED === 'true'),
      peerSelfEnrollmentEnabled: input.peerSelfEnrollmentEnabled ?? true,
      peerMessageRateLimitEnabled: input.peerMessageRateLimitEnabled ?? true,
      peerMessageRateLimitPerHour: input.peerMessageRateLimitPerHour ?? DEFAULT_PEER_MESSAGE_RATE_LIMIT_PER_HOUR,
      connectorFallbackEnabled: input.connectorFallbackEnabled ?? false,
      strongCspMode: 'enforce-all',
      cspReportUri: '',
      presenceRetention: normalizePresenceRetention({ ...storedRetention({}), ...input.presenceRetention }),
    };
    if (this.table) {
      const response = await this.table.createEntity({
        partitionKey: ADMIN_SETTINGS_PARTITION_KEY,
        rowKey: ADMIN_SETTINGS_ROW_KEY,
        ...persistedInput(next),
      } satisfies AdminSettingsEntity);
      return {
        ...next,
        cspReportUri: next.cspReportUri || undefined,
        revision: response.etag ?? (await this.readPersisted())?.revision ?? '',
      };
    }
    if (!this.localPath) throw new Error('AdminSettingsStore has no backend');
    const local: LocalSettingsFile = { version: 1, revision: 1, ...persistedInput(next) };
    try {
      const fd = openSync(this.localPath, 'wx');
      try {
        writeFileSync(fd, JSON.stringify(local, null, 2), 'utf8');
      } finally {
        closeSync(fd);
      }
    } catch (err) {
      if ((err as NodeJS.ErrnoException).code === 'EEXIST') throw new AdminSettingsConflictError();
      throw err;
    }
    return localSnapshot(local);
  }

  private async saveTable(input: CompleteSettingsInput, expectedRevision: string): Promise<AdminSettings> {
    try {
      const response = await this.table!.updateEntity({
        partitionKey: ADMIN_SETTINGS_PARTITION_KEY,
        rowKey: ADMIN_SETTINGS_ROW_KEY,
        ...persistedInput(input),
      } satisfies AdminSettingsEntity, 'Replace', { etag: expectedRevision });
      return {
        ...input,
        cspReportUri: input.cspReportUri || undefined,
        revision: response.etag ?? (await this.readPersisted())?.revision ?? expectedRevision,
      };
    } catch (err) {
      if (statusCode(err) === 412 || statusCode(err) === 404) throw new AdminSettingsConflictError();
      throw err;
    }
  }

  private saveLocal(input: CompleteSettingsInput, expectedRevision: string): AdminSettings {
    if (!this.localPath) throw new Error('AdminSettingsStore has no backend');
    const current = readLocalFile(this.localPath);
    if (!current || localRevision(expectedRevision) !== current.revision) {
      throw new AdminSettingsConflictError();
    }
    const next: LocalSettingsFile = {
      version: 1,
      revision: current.revision + 1,
      ...persistedInput(input),
    };
    writeLocalFileAtomic(this.localPath, next);
    return localSnapshot(next);
  }

  private async updateTable(input: CompleteSettingsInput, expectedRevision: string): Promise<AdminSettings> {
    return this.saveTable(input, expectedRevision);
  }

  private async updateLocal(input: CompleteSettingsInput, expectedRevision: string): Promise<AdminSettings> {
    if (!this.localPath) throw new Error('AdminSettingsStore has no backend');
    const lock = openLocalUpdateLock(this.localPath);
    try {
      return this.saveLocal(input, expectedRevision);
    } finally {
      closeSync(lock.fd);
      try {
        unlinkSync(lock.path);
      } catch {
        // Keep a leaked lock for stale-lock recovery; never remove an unknown lock.
      }
    }
  }
}

export async function openAdminSettings(
  cfg: Pick<AppConfig, 'settingsPath'>,
): Promise<AdminSettingsStore> {
  const mode = (process.env.TWIN_REGISTRY_BACKEND ?? 'json').toLowerCase();
  const store = mode === 'table'
    ? (() => {
      const endpoint = process.env.TWIN_TABLE_ENDPOINT ?? '';
      if (!endpoint) throw new Error('TWIN_REGISTRY_BACKEND=table but TWIN_TABLE_ENDPOINT is unset');
      return AdminSettingsStore.table(endpoint);
    })()
    : AdminSettingsStore.local(cfg.settingsPath);
  await store.init();
  return store;
}
