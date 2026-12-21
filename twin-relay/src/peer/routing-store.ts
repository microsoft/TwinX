// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { DefaultAzureCredential } from '@azure/identity';
import { networkTableOptions } from '../shared/network-diagnostics.js';
import {
  TableClient,
  TableServiceClient,
  type TableEntity,
} from '@azure/data-tables';
import {
  closeSync,
  existsSync,
  mkdirSync,
  openSync,
  readFileSync,
  renameSync,
  unlinkSync,
  writeFileSync,
} from 'node:fs';
import { dirname, join } from 'node:path';

import type { AppConfig } from '../config.js';
import { instanceTableName } from '../shared/instance-config.js';

export const PEER_ROUTING_TABLE_NAME = 'peerrouting';
const PARTITION_KEY = 'peer';
const ROW_KEY = 'config';
const SERVICE_KEYS = ['test', 'prod'] as const;
const OID = /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i;
const MAX_SCOPE_LENGTH = 512;

export type PeerServiceKey = typeof SERVICE_KEYS[number];

export interface PeerServiceEntry {
  url: string;
  callerOid: string;
}

export interface PeerRoutingConfig {
  services: Partial<Record<PeerServiceKey, PeerServiceEntry>>;
  managementServiceKey: PeerServiceKey | null;
  conversationRoutes: Record<string, PeerServiceKey>;
  revision: string;
}

export interface PeerRoutingInput {
  services: Partial<Record<PeerServiceKey, PeerServiceEntry>>;
  managementServiceKey: PeerServiceKey | null;
  conversationRoutes: Record<string, PeerServiceKey>;
}

interface RoutingEntity extends TableEntity {
  servicesJson: string;
  managementServiceKey: string;
  conversationRoutesJson: string;
}

interface LocalRoutingFile extends PeerRoutingInput {
  version: 1;
  revision: number;
}

export class PeerRoutingConflictError extends Error {
  constructor() {
    super('Peer routing changed elsewhere. Reload and try again.');
    this.name = 'PeerRoutingConflictError';
  }
}

export class PeerRoutingValidationError extends Error {
  constructor(message: string) {
    super(message);
    this.name = 'PeerRoutingValidationError';
  }
}

function statusCode(error: unknown): number | undefined {
  return typeof error === 'object' && error !== null && 'statusCode' in error
    ? (error as { statusCode?: number }).statusCode
    : undefined;
}

function serviceKey(value: unknown, field: string): PeerServiceKey {
  if (typeof value !== 'string' || !SERVICE_KEYS.includes(value as PeerServiceKey)) {
    throw new PeerRoutingValidationError(`${field} must be test or prod.`);
  }
  return value as PeerServiceKey;
}

function serviceUrl(value: unknown, field: string): string {
  if (typeof value !== 'string') {
    throw new PeerRoutingValidationError(`${field} must be an HTTPS URL.`);
  }
  let parsed: URL;
  try {
    parsed = new URL(value.trim());
  } catch {
    throw new PeerRoutingValidationError(`${field} must be an HTTPS URL.`);
  }
  if (
    parsed.protocol !== 'https:'
    || parsed.username
    || parsed.password
    || parsed.search
    || parsed.hash
    || parsed.pathname !== '/'
  ) {
    throw new PeerRoutingValidationError(
      `${field} must be an HTTPS origin without credentials, path, query, or fragment.`,
    );
  }
  return parsed.origin;
}

function callerOid(value: unknown, field: string): string {
  if (typeof value !== 'string' || !OID.test(value.trim())) {
    throw new PeerRoutingValidationError(`${field} must be an AAD object ID.`);
  }
  return value.trim().toLowerCase();
}

function scopeId(value: unknown): string {
  if (typeof value !== 'string') {
    throw new PeerRoutingValidationError('Conversation route keys must be strings.');
  }
  const scope = value.trim();
  if (
    !scope
    || scope.length > MAX_SCOPE_LENGTH
    || scope.includes('*')
    || /[\u0000-\u001f\u007f]/.test(scope)
  ) {
    throw new PeerRoutingValidationError(
      'Conversation routes must use bounded exact scope IDs without wildcards.',
    );
  }
  return scope;
}

export function normalizePeerRouting(input: PeerRoutingInput): PeerRoutingInput {
  if (!input || typeof input !== 'object' || Array.isArray(input)) {
    throw new PeerRoutingValidationError('Peer routing must be an object.');
  }
  const rawServices = input.services;
  if (!rawServices || typeof rawServices !== 'object' || Array.isArray(rawServices)) {
    throw new PeerRoutingValidationError('Peer services must be an object.');
  }
  const services: PeerRoutingInput['services'] = {};
  const callerOids = new Set<string>();
  for (const [rawKey, rawEntry] of Object.entries(rawServices)) {
    const key = serviceKey(rawKey, 'Peer service key');
    if (!rawEntry || typeof rawEntry !== 'object' || Array.isArray(rawEntry)) {
      throw new PeerRoutingValidationError(`Peer service ${key} is invalid.`);
    }
    const normalizedCallerOid = callerOid(rawEntry.callerOid, `Peer service ${key} callerOid`);
    if (callerOids.has(normalizedCallerOid)) {
      throw new PeerRoutingValidationError('Each Peer service must use a distinct callerOid.');
    }
    callerOids.add(normalizedCallerOid);
    services[key] = {
      url: serviceUrl(rawEntry.url, `Peer service ${key} URL`),
      callerOid: normalizedCallerOid,
    };
  }
  const managementServiceKey = input.managementServiceKey === null
    ? null
    : serviceKey(input.managementServiceKey, 'Management service key');
  if (managementServiceKey && !services[managementServiceKey]) {
    throw new PeerRoutingValidationError('Management service key is not configured.');
  }
  const rawRoutes = input.conversationRoutes;
  if (!rawRoutes || typeof rawRoutes !== 'object' || Array.isArray(rawRoutes)) {
    throw new PeerRoutingValidationError('Conversation routes must be an object.');
  }
  const conversationRoutes: Record<string, PeerServiceKey> = {};
  for (const [rawScope, rawKey] of Object.entries(rawRoutes)) {
    const scope = scopeId(rawScope);
    const key = serviceKey(rawKey, `Conversation route ${scope}`);
    if (!services[key]) {
      throw new PeerRoutingValidationError(
        `Conversation route ${scope} references unconfigured service ${key}.`,
      );
    }
    conversationRoutes[scope] = key;
  }
  return { services, managementServiceKey, conversationRoutes };
}

function clone(config: PeerRoutingConfig): PeerRoutingConfig {
  return {
    services: Object.fromEntries(
      Object.entries(config.services).map(([key, value]) => [key, { ...value! }]),
    ),
    managementServiceKey: config.managementServiceKey,
    conversationRoutes: { ...config.conversationRoutes },
    revision: config.revision,
  };
}

function fromEntity(entity: RoutingEntity): PeerRoutingConfig {
  const normalized = normalizePeerRouting({
    services: JSON.parse(entity.servicesJson) as PeerRoutingInput['services'],
    managementServiceKey: entity.managementServiceKey
      ? serviceKey(entity.managementServiceKey, 'Management service key')
      : null,
    conversationRoutes: JSON.parse(entity.conversationRoutesJson) as Record<string, PeerServiceKey>,
  });
  return { ...normalized, revision: String(entity.etag ?? '') };
}

function fromLocal(file: LocalRoutingFile): PeerRoutingConfig {
  if (file.version !== 1 || !Number.isSafeInteger(file.revision) || file.revision < 1) {
    throw new Error('peer routing file has an invalid revision');
  }
  return { ...normalizePeerRouting(file), revision: `local:${file.revision}` };
}

export class PeerRoutingStore {
  private memory: PeerRoutingConfig | null = null;

  private constructor(
    private readonly table: TableClient | null,
    private readonly tableService: TableServiceClient | null,
    private readonly localPath: string | null,
  ) {}

  static table(endpoint: string): PeerRoutingStore {
    const credential = new DefaultAzureCredential();
    const tableName = instanceTableName(PEER_ROUTING_TABLE_NAME);
    return new PeerRoutingStore(
      new TableClient(endpoint, tableName, credential, networkTableOptions),
      new TableServiceClient(endpoint, credential),
      null,
    );
  }

  static local(settingsPath: string): PeerRoutingStore {
    return new PeerRoutingStore(
      null,
      null,
      join(dirname(settingsPath), 'peer-routing.json'),
    );
  }

  static memory(initial?: PeerRoutingInput): PeerRoutingStore {
    const store = new PeerRoutingStore(null, null, null);
    store.memory = {
      ...normalizePeerRouting(initial ?? {
        services: {},
        managementServiceKey: null,
        conversationRoutes: {},
      }),
      revision: 'memory:1',
    };
    return store;
  }

  async init(): Promise<void> {
    if (this.tableService) {
      try {
        await this.tableService.createTable(instanceTableName(PEER_ROUTING_TABLE_NAME));
      } catch (error) {
        if (!/TableAlreadyExists|already exists/i.test(
          error instanceof Error ? error.message : String(error),
        )) throw error;
      }
    } else if (this.localPath) {
      mkdirSync(dirname(this.localPath), { recursive: true });
    }
    if (await this.readOrNull()) return;
    const initial = normalizePeerRouting({
      services: {},
      managementServiceKey: null,
      conversationRoutes: {},
    });
    if (this.table) {
      try {
        await this.table.createEntity({
          partitionKey: PARTITION_KEY,
          rowKey: ROW_KEY,
          servicesJson: JSON.stringify(initial.services),
          managementServiceKey: '',
          conversationRoutesJson: JSON.stringify(initial.conversationRoutes),
        } satisfies RoutingEntity);
      } catch (error) {
        if (statusCode(error) !== 409) throw error;
      }
      return;
    }
    if (this.localPath) {
      const file: LocalRoutingFile = { version: 1, revision: 1, ...initial };
      try {
        const fd = openSync(this.localPath, 'wx');
        try {
          writeFileSync(fd, JSON.stringify(file, null, 2), 'utf8');
        } finally {
          closeSync(fd);
        }
      } catch (error) {
        if ((error as NodeJS.ErrnoException).code !== 'EEXIST') throw error;
      }
    }
  }

  async read(): Promise<PeerRoutingConfig> {
    const config = await this.readOrNull();
    if (!config) throw new Error('peer routing is not initialized');
    return clone(config);
  }

  async update(input: PeerRoutingInput, expectedRevision: string): Promise<PeerRoutingConfig> {
    const normalized = normalizePeerRouting(input);
    if (!expectedRevision) throw new PeerRoutingConflictError();
    if (this.memory) {
      if (this.memory.revision !== expectedRevision) throw new PeerRoutingConflictError();
      const nextRevision = Number(this.memory.revision.split(':')[1]) + 1;
      this.memory = { ...normalized, revision: `memory:${nextRevision}` };
      return clone(this.memory);
    }
    if (this.table) {
      try {
        const response = await this.table.updateEntity({
          partitionKey: PARTITION_KEY,
          rowKey: ROW_KEY,
          servicesJson: JSON.stringify(normalized.services),
          managementServiceKey: normalized.managementServiceKey ?? '',
          conversationRoutesJson: JSON.stringify(normalized.conversationRoutes),
        } satisfies RoutingEntity, 'Replace', { etag: expectedRevision });
        return {
          ...normalized,
          revision: response.etag ?? (await this.read()).revision,
        };
      } catch (error) {
        if (statusCode(error) === 404 || statusCode(error) === 412) {
          throw new PeerRoutingConflictError();
        }
        throw error;
      }
    }
    if (!this.localPath) throw new Error('peer routing store has no backend');
    const current = this.readLocal();
    if (!current || `local:${current.revision}` !== expectedRevision) {
      throw new PeerRoutingConflictError();
    }
    const next: LocalRoutingFile = {
      version: 1,
      revision: current.revision + 1,
      ...normalized,
    };
    const temporary = `${this.localPath}.${process.pid}.tmp`;
    writeFileSync(temporary, JSON.stringify(next, null, 2), 'utf8');
    try {
      renameSync(temporary, this.localPath);
    } finally {
      if (existsSync(temporary)) unlinkSync(temporary);
    }
    return fromLocal(next);
  }

  private async readOrNull(): Promise<PeerRoutingConfig | null> {
    if (this.memory) return clone(this.memory);
    if (this.table) {
      try {
        return fromEntity(await this.table.getEntity<RoutingEntity>(PARTITION_KEY, ROW_KEY));
      } catch (error) {
        if (statusCode(error) === 404) return null;
        throw error;
      }
    }
    const local = this.readLocal();
    return local ? fromLocal(local) : null;
  }

  private readLocal(): LocalRoutingFile | null {
    if (!this.localPath || !existsSync(this.localPath)) return null;
    return JSON.parse(readFileSync(this.localPath, 'utf8')) as LocalRoutingFile;
  }
}

export async function openPeerRoutingStore(
  cfg: Pick<AppConfig, 'settingsPath'>,
): Promise<PeerRoutingStore> {
  const mode = (process.env.TWIN_REGISTRY_BACKEND ?? 'json').toLowerCase();
  const store = mode === 'table'
    ? (() => {
      const endpoint = process.env.TWIN_TABLE_ENDPOINT ?? '';
      if (!endpoint) {
        throw new Error('TWIN_REGISTRY_BACKEND=table but TWIN_TABLE_ENDPOINT is unset');
      }
      return PeerRoutingStore.table(endpoint);
    })()
    : PeerRoutingStore.local(cfg.settingsPath);
  await store.init();
  return store;
}
