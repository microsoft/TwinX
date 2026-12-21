// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { DefaultAzureCredential } from '@azure/identity';
import { TableClient } from '@azure/data-tables';
import { mkdir, readFile, rename, writeFile } from 'node:fs/promises';
import { dirname, join } from 'node:path';
import { createHash, randomUUID } from 'node:crypto';
import type { AppConfig } from '../config.js';
import { getInstanceId } from '../shared/instance-config.js';
import { log } from '../shared/log.js';
import { parseAzureResourceId, SITE_RESOURCE_TYPE } from '../shared/azure-resource-id.js';

export function identityStoreScope(env: NodeJS.ProcessEnv = process.env) {
  const environment = env.TWIN_ENVIRONMENT?.toLowerCase() ?? (env.WEBSITE_SITE_NAME ? '' : 'local');
  if (!['test', 'prod', 'local'].includes(environment) || (env.WEBSITE_SITE_NAME && environment === 'local')) {
    throw new Error('Identity storage requires an explicit test/prod environment on App Service');
  }
  const instanceId = getInstanceId(env);
  const tableName = `identityproviders${environment}I${instanceId}`;
  if (tableName.length > 63) throw new Error('Identity storage table name is too long');
  return { environment, instanceId, tableName };
}

export interface IdentityProvider {
  id: string;
  url: string;
  audience: string;
  resourceId: string;
  enabled: boolean;
  /** Legacy storage key: optional display-only warning threshold, never a cap. */
  maxIdentities?: number;
}
export interface IdentityCatalog {
  providers: IdentityProvider[];
  defaultProviderId: string | null;
  /** Omitted uses the legacy default; present selects uniformly for new identities. */
  randomProviderIds?: string[];
}
export interface IdentityCreation {
  uamiName: string;
  azureBotName: string;
  providerId: string | null;
  /** Set after the bot binding is durable; unfinished reservations protect the group. */
  botAppId?: string;
}
export type MigrationPhase = 'preparing' | 'prepared' | 'switched' | 'finished' | 'rollbackCleanup' | 'rolledBack';
export interface IdentityBinding {
  botAppId: string;
  uamiResourceId: string;
  providerId: string | null;
  /** Creation group is immutable even when token routing later migrates. */
  resourceGroup?: string;
  /** Captured before creation so later lifecycle work never guesses from defaults. */
  azureBotResourceId?: string;
  migration?: { source: string | null; target: string | null; phase: MigrationPhase };
  lastError?: string;
  updatedAt: string;
}
type Document = IdentityCatalog | IdentityBinding | IdentityCreation;
export interface IdentityRow<T extends Document> { value: T; revision: string }
interface StoredRow { json: string; revision: string }

export class IdentityError extends Error {
  constructor(message: string, readonly status = 400) { super(message); }
}
export const EMPTY_CATALOG: IdentityCatalog = { providers: [], defaultProviderId: null };
const GUID = /^[a-f0-9]{8}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{4}-[a-f0-9]{12}$/i;

export function requireBotId(value: unknown): string {
  if (typeof value !== 'string' || !GUID.test(value)) throw new IdentityError('Invalid botAppId');
  return value.toLowerCase();
}

export function validateCatalog(value: unknown, cfg: Pick<AppConfig, 'azureSubscriptionId' | 'azureResourceGroup'>): IdentityCatalog {
  if (!value || typeof value !== 'object' || !('providers' in value) || !Array.isArray(value.providers) ||
      !('defaultProviderId' in value) || (value.defaultProviderId !== null && typeof value.defaultProviderId !== 'string')) {
    throw new IdentityError('Expected providers[] and defaultProviderId (null means local)');
  }
  if (value.providers.length > 50) throw new IdentityError('At most 50 identity groups per relay');
  const providers: IdentityProvider[] = value.providers.map((raw: unknown) => {
    if (!raw || typeof raw !== 'object' ||
        !('id' in raw) || typeof raw.id !== 'string' || !/^[a-z][a-z0-9-]{0,62}$/.test(raw.id) ||
        !('url' in raw) || typeof raw.url !== 'string' ||
        !('audience' in raw) || typeof raw.audience !== 'string' || !GUID.test(raw.audience) ||
        !('resourceId' in raw) || typeof raw.resourceId !== 'string' ||
        !('enabled' in raw) || typeof raw.enabled !== 'boolean') {
      throw new IdentityError('Invalid provider: id, url, audience, resourceId and enabled required');
    }
    const threshold = 'maxIdentities' in raw ? raw.maxIdentities : undefined;
    if (threshold !== undefined && threshold !== null &&
        (typeof threshold !== 'number' || !Number.isSafeInteger(threshold) || threshold < 1)) {
      throw new IdentityError('Warning threshold must be a positive integer or empty');
    }
    let target: ReturnType<typeof parseAzureResourceId>;
    try { target = parseAzureResourceId(raw.resourceId, SITE_RESOURCE_TYPE, cfg.azureSubscriptionId); }
    catch { throw new IdentityError('Provider must reference an App Service in this relay subscription'); }
    if (raw.url.toLowerCase() !== `https://${target.name.toLowerCase()}.azurewebsites.net`) {
      throw new IdentityError('Provider must use the HTTPS origin of its App Service');
    }
    return { id: raw.id, url: raw.url.toLowerCase(), audience: raw.audience.toLowerCase(), resourceId: raw.resourceId, enabled: raw.enabled,
      ...(typeof threshold === 'number' ? { maxIdentities: threshold } : {}) };
  });
  if (new Set(providers.map(p => p.id)).size !== providers.length ||
      new Set(providers.map(p => parseAzureResourceId(p.resourceId, SITE_RESOURCE_TYPE).resourceGroupId.toLowerCase())).size !== providers.length) {
    throw new IdentityError('Provider IDs must be unique and each provider group must have its own resource group');
  }
  if (value.defaultProviderId !== null && !providers.some(p => p.id === value.defaultProviderId && p.enabled)) {
    throw new IdentityError('Default provider must exist and be enabled');
  }
  let randomProviderIds: string[] | undefined;
  if ('randomProviderIds' in value) {
    const ids = value.randomProviderIds;
    if (!Array.isArray(ids) || !ids.length || ids.length > 50 ||
        ids.some(id => typeof id !== 'string') || new Set(ids).size !== ids.length) {
      throw new IdentityError('Random selection requires 1–50 unique provider IDs');
    }
    if (ids.some(id => !providers.some(p => p.id === id && p.enabled))) {
      throw new IdentityError('Every random candidate must exist and be enabled');
    }
    randomProviderIds = [...ids];
  }
  return { providers, defaultProviderId: value.defaultProviderId, ...(randomProviderIds ? { randomProviderIds } : {}) };
}

function creationKey(uamiName: string) {
  return `creation-${createHash('sha256').update(uamiName.toLowerCase()).digest('hex')}`;
}

function errorStatus(error: unknown): number | undefined {
  return error && typeof error === 'object' && 'statusCode' in error && typeof error.statusCode === 'number' ? error.statusCode : undefined;
}

function tableErrorCode(error: unknown): string | undefined {
  if (!error || typeof error !== 'object') return undefined;
  if ('code' in error && typeof error.code === 'string') return error.code;
  if ('details' in error && error.details && typeof error.details === 'object' &&
      'odataError' in error.details && error.details.odataError && typeof error.details.odataError === 'object' &&
      'code' in error.details.odataError && typeof error.details.odataError.code === 'string') return error.details.odataError.code;
  return undefined;
}

/** Separate instance-suffixed table. Config is one row; each bot has its own row. */
export class IdentityStore {
  private readonly cache = new Map<string, { at: number; row: StoredRow | null }>();
  private generation = 0;
  constructor(private readonly table?: TableClient, private readonly file?: string, readonly scope = identityStoreScope()) {}

  async init(): Promise<void> {
    if (this.table) {
      try { await this.table.createTable(); }
      catch (error) { if (errorStatus(error) !== 409) throw error; }
    } else if (this.file) {
      await mkdir(dirname(this.file), { recursive: true });
    } else throw new Error('IdentityStore requires table or file');
  }

  private async localRows(): Promise<Record<string, StoredRow>> {
    try { return JSON.parse(await readFile(this.file!, 'utf8')); }
    catch (error) {
      if (error && typeof error === 'object' && 'code' in error && error.code === 'ENOENT') return {};
      throw error;
    }
  }

  private async read<T extends Document>(key: string, fresh = false): Promise<IdentityRow<T> | null> {
    const cached = this.cache.get(key);
    let row = cached?.row;
    if (fresh || !cached || Date.now() - cached.at >= 30_000) {
      const generation = this.generation;
      if (this.table) {
        try {
          const entity = await this.table.getEntity<{ json: string }>('identity', key);
          row = { json: entity.json, revision: entity.etag! };
        } catch (error) {
          if (errorStatus(error) !== 404 || tableErrorCode(error) !== 'ResourceNotFound') {
            log.error('[identity-store] read failed', { key, status: errorStatus(error), code: tableErrorCode(error),
              stack: error instanceof Error ? error.stack?.split('\n').slice(1).join('\n') : undefined });
            throw error;
          }
          row = null;
        }
      } else row = (await this.localRows())[key] ?? null;
      // A read started before a supported write must not repopulate stale cache.
      if (generation !== this.generation) return this.read<T>(key, true);
      this.cache.set(key, { at: Date.now(), row });
    }
    return row ? { value: JSON.parse(row.json) as T, revision: row.revision } : null;
  }

  private async write<T extends Document>(key: string, value: T, revision: string): Promise<IdentityRow<T>> {
    const json = JSON.stringify(value);
    if (Buffer.byteLength(json, 'utf16le') > 60_000) throw new IdentityError('Identity configuration exceeds row capacity');
    try {
      if (this.table) {
        const entity = { partitionKey: 'identity', rowKey: key, json };
        if (revision === 'new') await this.table.createEntity(entity);
        else await this.table.updateEntity(entity, 'Replace', { etag: revision });
      } else {
        const rows = await this.localRows();
        if ((rows[key]?.revision ?? 'new') !== revision) throw new IdentityError('Identity state changed; reload and retry', 409);
        rows[key] = { json, revision: randomUUID() };
        const tmp = `${this.file}.${randomUUID()}.tmp`;
        await writeFile(tmp, JSON.stringify(rows), 'utf8');
        await rename(tmp, this.file!);
      }
    } catch (error) {
      if ([409, 412].includes(errorStatus(error) ?? 0)) throw new IdentityError('Identity state changed; reload and retry', 409);
      throw error;
    }
    this.generation++;
    this.cache.delete(key);
    return (await this.read<T>(key, true))!;
  }

  async catalog(fresh = false): Promise<IdentityRow<IdentityCatalog>> {
    return await this.read<IdentityCatalog>('catalog', fresh) ?? { value: structuredClone(EMPTY_CATALOG), revision: 'new' };
  }
  saveCatalog(value: IdentityCatalog, revision: string) { return this.write('catalog', value, revision); }
  binding(botAppId: string, fresh = false) { return this.read<IdentityBinding>(`bot-${requireBotId(botAppId)}`, fresh); }
  saveBinding(value: IdentityBinding, revision: string) {
    return this.write(`bot-${requireBotId(value.botAppId)}`, { ...value, updatedAt: new Date().toISOString() }, revision);
  }
  creation(uamiName: string) { return this.read<IdentityCreation>(creationKey(uamiName), true); }
  saveCreation(value: IdentityCreation, revision: string) { return this.write(creationKey(value.uamiName), value, revision); }
  async creations(): Promise<IdentityCreation[]> {
    if (!this.table) return Object.entries(await this.localRows()).filter(([key]) => key.startsWith('creation-')).map(([, row]) => JSON.parse(row.json));
    const values: IdentityCreation[] = [];
    for await (const entity of this.table.listEntities<{ json: string }>({ queryOptions: { filter: "PartitionKey eq 'identity' and RowKey ge 'creation-' and RowKey lt 'creation.'" } })) {
      values.push(JSON.parse(entity.json));
    }
    return values;
  }
  async bindings(): Promise<IdentityBinding[]> {
    if (!this.table) return Object.entries(await this.localRows()).filter(([key]) => key.startsWith('bot-')).map(([, row]) => JSON.parse(row.json));
    const values: IdentityBinding[] = [];
    for await (const entity of this.table.listEntities<{ json: string }>({ queryOptions: { filter: "PartitionKey eq 'identity' and RowKey ge 'bot-' and RowKey lt 'bot.'" } })) {
      values.push(JSON.parse(entity.json));
    }
    return values;
  }
}

export async function openIdentityStore(cfg: AppConfig): Promise<IdentityStore> {
  const scope = identityStoreScope();
  const tableMode = process.env.TWIN_REGISTRY_BACKEND?.toLowerCase() === 'table';
  const endpoint = process.env.TWIN_TABLE_ENDPOINT;
  if (tableMode && !endpoint) throw new Error('Identity provider table requires TWIN_TABLE_ENDPOINT');
  const store = tableMode
    ? new IdentityStore(new TableClient(endpoint!, scope.tableName,
      new DefaultAzureCredential()), undefined, scope)
    : new IdentityStore(undefined, join(dirname(cfg.registryDbPath), `identity-providers.${scope.environment}.${scope.instanceId}.json`), scope);
  await store.init();
  return store;
}
