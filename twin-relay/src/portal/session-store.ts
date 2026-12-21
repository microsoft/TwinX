// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// One durable generation per user, not a cache of sessions. Revocation is an
// ETag-conditional replacement; reads always go to the primary backing store.
import { createHash, randomBytes } from 'node:crypto';
import { closeSync, mkdirSync, openSync, readFileSync, renameSync, unlinkSync, writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { DefaultAzureCredential } from '@azure/identity';
import { TableClient } from '@azure/data-tables';
import type { AppConfig } from '../config.js';
import { instanceTableName } from '../shared/instance-config.js';
import { networkTableOptions } from '../shared/network-diagnostics.js';

export interface PortalSessionStore {
  generation(oid: string): Promise<string>;
  isCurrent(oid: string, generation: string): Promise<boolean>;
  revoke(oid: string, generation: string): Promise<void>;
}

type Row = { generation: string; etag: string };
type SessionTable = Pick<TableClient, 'getEntity' | 'createEntity' | 'updateEntity'>;
const fresh = () => randomBytes(16).toString('hex');
const hash = (value: string) => createHash('sha256').update(value).digest('hex');
function validGeneration(value: unknown): value is string {
  return typeof value === 'string' && /^[0-9a-f]{32}$/.test(value);
}
function storageError(error: unknown, status: number, codes: string[]): boolean {
  const e = error as { statusCode?: number; code?: string; details?: { errorCode?: string; odataError?: { code?: string } } };
  return e?.statusCode === status && codes.includes(e.code ?? e.details?.errorCode ?? e.details?.odataError?.code ?? '');
}

export class DurablePortalSessionStore implements PortalSessionStore {
  constructor(private readonly partition: string, private readonly backend: { table: SessionTable } | { directory: string }) {}

  private async read(oid: string): Promise<Row | null> {
    let value: Row;
    if ('table' in this.backend) {
      try {
        const entity = await this.backend.table.getEntity<Row>(this.partition, hash(oid));
        value = { generation: entity.generation, etag: entity.etag! };
      } catch (error) {
        // A missing table, permission failure or outage must never reopen tokens.
        if (storageError(error, 404, ['ResourceNotFound', 'EntityNotFound'])) return null;
        throw error;
      }
    } else {
      try { value = JSON.parse(readFileSync(this.path(oid), 'utf8')) as Row; }
      catch (error) {
        if ((error as NodeJS.ErrnoException).code === 'ENOENT') return null;
        throw error;
      }
    }
    if (!validGeneration(value.generation) || typeof value.etag !== 'string' || !value.etag || value.etag === '*') {
      throw new Error('Invalid Portal session state');
    }
    return value;
  }

  private path(oid: string): string {
    if (!('directory' in this.backend)) throw new Error('Not a local session store');
    return join(this.backend.directory, `${this.partition}-${hash(oid)}.json`);
  }

  private async replace(oid: string, generation: string, expected: Row | null): Promise<boolean> {
    if ('table' in this.backend) {
      const entity = { partitionKey: this.partition, rowKey: hash(oid), generation };
      try {
        if (expected) await this.backend.table.updateEntity(entity, 'Replace', { etag: expected.etag });
        else await this.backend.table.createEntity(entity);
        return true;
      } catch (error) {
        if (storageError(error, 409, ['EntityAlreadyExists']) || storageError(error, 412, ['UpdateConditionNotSatisfied'])) return false;
        throw error;
      }
    }
    const path = this.path(oid);
    mkdirSync(dirname(path), { recursive: true });
    // Local development only. Contention/crash locks fail closed, never bypass
    // the lock; an abandoned lock requires operator cleanup with writers stopped.
    const lock = `${path}.lock`;
    const fd = openSync(lock, 'wx', 0o600);
    try {
      const current = await this.read(oid);
      if ((current?.etag ?? null) !== (expected?.etag ?? null)) return false;
      const tmp = `${path}.${fresh()}.tmp`;
      try {
        writeFileSync(tmp, JSON.stringify({ generation, etag: generation }), { mode: 0o600 });
        renameSync(tmp, path);
      } finally {
        try { unlinkSync(tmp); } catch (error) {
          if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error;
        }
      }
      return true;
    } finally {
      closeSync(fd);
      unlinkSync(lock);
    }
  }

  async generation(oid: string): Promise<string> {
    const current = await this.read(oid);
    if (current) return current.generation;
    const generation = fresh();
    if (await this.replace(oid, generation, null)) return generation;
    const winner = await this.read(oid);
    if (!winner) throw new Error('Portal session initialization unavailable');
    return winner.generation;
  }

  async isCurrent(oid: string, generation: string): Promise<boolean> {
    return validGeneration(generation) && (await this.read(oid))?.generation === generation;
  }

  async revoke(oid: string, generation: string): Promise<void> {
    const current = await this.read(oid);
    if (!current || current.generation !== generation) return;
    if (!await this.replace(oid, fresh(), current) && await this.isCurrent(oid, generation)) {
      throw new Error('Portal session revocation unavailable');
    }
  }
}

export function openPortalSessionStore(cfg: Pick<AppConfig, 'tenantId' | 'appRegClientId' | 'publicBaseUrl' | 'registryDbPath' | 'runningOnAzure'>,
  env: NodeJS.ProcessEnv = process.env): PortalSessionStore {
  // Same Portal origin/tenant/app and registry namespace across all its workers.
  // Separate Portal origins/environments do not acquire global sign-out authority.
  const partition = `portal-session-${hash(JSON.stringify([cfg.tenantId, cfg.appRegClientId, new URL(cfg.publicBaseUrl).origin]))}`;
  if (env.TWIN_REGISTRY_BACKEND?.toLowerCase() === 'table') {
    if (!env.TWIN_TABLE_ENDPOINT) throw new Error('Portal sessions require TWIN_TABLE_ENDPOINT');
    return new DurablePortalSessionStore(partition, {
      table: new TableClient(env.TWIN_TABLE_ENDPOINT, instanceTableName(env.TWIN_TABLE_NAME ?? 'registry', env),
        new DefaultAzureCredential(), networkTableOptions),
    });
  }
  if (cfg.runningOnAzure || env.WEBSITE_SITE_NAME) throw new Error('Cloud Portal sessions require the Table backend');
  if (!cfg.registryDbPath) throw new Error('Local Portal sessions require a registry data path');
  return new DurablePortalSessionStore(partition, { directory: join(dirname(cfg.registryDbPath), 'portal-sessions') });
}
