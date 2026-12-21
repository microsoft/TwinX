// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Durable persistence for Teams ConversationReferences.
//
// Cloud uses the dedicated `conversationrefs` Azure Table. On the first
// upgraded boot, the old /home/data/twin-refs.json file is imported and a
// durable marker is written; later boots never read or write that file.
// Local JSON-backed development keeps the existing file behavior.

import { DefaultAzureCredential } from '@azure/identity';
import {
  TableClient,
  TableServiceClient,
  TableTransaction,
  type TableEntity,
} from '@azure/data-tables';
import { existsSync, mkdirSync, readFileSync, renameSync, writeFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import type { ConversationReference } from '@microsoft/agents-activity';
import { getInstanceId, instanceTableName } from '../shared/instance-config.js';

export const CONVERSATION_REFS_TABLE_NAME = 'conversationrefs';
const META_PARTITION = 'meta';
const LEGACY_PARTITION = 'legacy';
const JSON_MIGRATION_ROW = 'json-import-v1';
const MIGRATION_BATCH_SIZE = 50;
const MAX_TABLE_STRING_CHARS = 32_767;

const REFS_AZURE = '/home/data/twin-refs.json';
const REFS_LOCAL = join(process.cwd(), '.twin-relay-refs.json');

interface RefEntity extends TableEntity {
  conversationId: string;
  value: string;
}

interface MigrationEntity extends TableEntity {
  completedAt: Date;
  imported: number;
}

export interface LoadedRefs {
  refs: Map<string, ConversationReference>;
  source: 'table' | 'json';
  imported: number;
}

export interface ConversationRefsStore {
  load(): Promise<LoadedRefs>;
  upsert(botAppId: string, conversationId: string, ref: ConversationReference): Promise<void>;
}

export function refCacheKey(botAppId: string | undefined, conversationId: string): string {
  return `${botAppId ?? LEGACY_PARTITION}\0${conversationId}`;
}

function pickPath(envName: string, azureDefault: string, localDefault: string): string {
  const v = process.env[envName];
  if (v && v.length > 0) return v;
  return process.env.RUNNING_ON_AZURE === '1' ? azureDefault : localDefault;
}

export const REFS_PATH = pickPath('TWIN_RELAY_REFS_PATH', REFS_AZURE, REFS_LOCAL);

function readJsonRefs(path: string): Map<string, ConversationReference> {
  if (!existsSync(path)) return new Map();
  try {
    const parsed = JSON.parse(readFileSync(path, 'utf8')) as Record<string, ConversationReference>;
    return new Map(Object.entries(parsed));
  } catch (err) {
    throw new Error(`legacy refs file at ${path} is corrupt: ${(err as Error).message}`);
  }
}

function writeJsonRefs(path: string, refs: Map<string, ConversationReference>): void {
  mkdirSync(dirname(path), { recursive: true });
  const tmp = `${path}.tmp`;
  writeFileSync(tmp, JSON.stringify(Object.fromEntries(refs), null, 2), 'utf8');
  renameSync(tmp, path);
}

function serializeRef(ref: ConversationReference): string {
  const value = JSON.stringify(ref);
  if (value.length > MAX_TABLE_STRING_CHARS) {
    throw new Error(`conversation reference exceeds Azure Table string limit (${value.length} chars)`);
  }
  return value;
}

function refEntity(
  botAppId: string | undefined,
  conversationId: string,
  ref: ConversationReference,
): RefEntity {
  return {
    partitionKey: botAppId ?? LEGACY_PARTITION,
    rowKey: Buffer.from(conversationId, 'utf8').toString('base64url'),
    conversationId,
    value: serializeRef(ref),
  };
}

export class TableConversationRefsStore implements ConversationRefsStore {
  private readonly writeChains = new Map<string, Promise<void>>();
  private readonly importLegacy = getInstanceId() === '0';

  constructor(
    private readonly client: TableClient,
    private readonly legacyPath: string,
  ) {}

  async load(): Promise<LoadedRefs> {
    const refs = new Map<string, ConversationReference>();
    const rows: RefEntity[] = [];
    for await (const row of this.client.listEntities<RefEntity>()) rows.push(row);
    // Azure Table lists by key, not recency. Reuse its server-managed Timestamp.
    const updatedAt = (row: RefEntity): number => {
      const time = row.timestamp instanceof Date ? row.timestamp.getTime()
        : typeof row.timestamp === 'string' ? Date.parse(row.timestamp) : 0;
      return Number.isFinite(time) ? time : 0;
    };
    rows.sort((a, b) => updatedAt(a) - updatedAt(b)
      || `${a.partitionKey}\0${a.rowKey}`.localeCompare(`${b.partitionKey}\0${b.rowKey}`));
    for (const row of rows) {
      if (row.partitionKey === META_PARTITION) continue;
      if (!row.conversationId || !row.value) {
        throw new Error(`invalid conversation ref row ${row.rowKey}`);
      }
      try {
        refs.set(
          refCacheKey(row.partitionKey === LEGACY_PARTITION ? undefined : row.partitionKey, row.conversationId),
          JSON.parse(row.value) as ConversationReference,
        );
      } catch (err) {
        throw new Error(`invalid conversation ref JSON in row ${row.rowKey}: ${(err as Error).message}`);
      }
    }

    if (!this.importLegacy || await this.migrationComplete()) {
      return { refs, source: 'table', imported: 0 };
    }

    const legacy = readJsonRefs(this.legacyPath);
    const missing = [...legacy].filter(
      ([conversationId]) => !refs.has(refCacheKey(undefined, conversationId)),
    );
    for (let i = 0; i < missing.length; i += MIGRATION_BATCH_SIZE) {
      const transaction = new TableTransaction();
      for (const [conversationId, ref] of missing.slice(i, i + MIGRATION_BATCH_SIZE)) {
        transaction.upsertEntity(refEntity(undefined, conversationId, ref), 'Replace');
      }
      await this.client.submitTransaction(transaction.actions);
    }
    for (const [conversationId, ref] of missing) {
      refs.set(refCacheKey(undefined, conversationId), ref);
    }

    await this.client.upsertEntity<MigrationEntity>({
      partitionKey: META_PARTITION,
      rowKey: JSON_MIGRATION_ROW,
      completedAt: new Date(),
      imported: missing.length,
    }, 'Replace');

    return { refs, source: 'table', imported: missing.length };
  }

  upsert(botAppId: string, conversationId: string, ref: ConversationReference): Promise<void> {
    const key = refCacheKey(botAppId, conversationId);
    const previous = this.writeChains.get(key) ?? Promise.resolve();
    const operation = previous
      .catch(() => undefined)
      .then(async () => {
        await this.client.upsertEntity(refEntity(botAppId, conversationId, ref), 'Replace');
      });
    let tracked: Promise<void>;
    tracked = operation.finally(() => {
      if (this.writeChains.get(key) === tracked) {
        this.writeChains.delete(key);
      }
    });
    this.writeChains.set(key, tracked);
    return tracked;
  }

  private async migrationComplete(): Promise<boolean> {
    try {
      await this.client.getEntity<MigrationEntity>(META_PARTITION, JSON_MIGRATION_ROW);
      return true;
    } catch (err) {
      if ((err as { statusCode?: number }).statusCode === 404) return false;
      throw err;
    }
  }
}

export class JsonConversationRefsStore implements ConversationRefsStore {
  private refsByConversation = new Map<string, ConversationReference>();

  constructor(private readonly path: string) {}

  async load(): Promise<LoadedRefs> {
    this.refsByConversation = readJsonRefs(this.path);
    return {
      refs: new Map(
        [...this.refsByConversation].map(([conversationId, ref]) => [
          conversationId.includes('\0') ? conversationId : refCacheKey(undefined, conversationId),
          ref,
        ]),
      ),
      source: 'json',
      imported: 0,
    };
  }

  async upsert(botAppId: string, conversationId: string, ref: ConversationReference): Promise<void> {
    this.refsByConversation.delete(refCacheKey(botAppId, conversationId));
    this.refsByConversation.set(refCacheKey(botAppId, conversationId), ref);
    writeJsonRefs(this.path, this.refsByConversation);
  }
}

export async function openConversationRefsStore(): Promise<ConversationRefsStore> {
  const mode = (process.env.TWIN_REGISTRY_BACKEND ?? 'json').toLowerCase();
  if (getInstanceId() !== '0' && mode !== 'table') {
    throw new Error('Nonzero TWIN_INSTANCE_ID requires the Table backend and an independent empty data directory');
  }
  if (mode !== 'table') return new JsonConversationRefsStore(REFS_PATH);

  const endpoint = (process.env.TWIN_TABLE_ENDPOINT ?? '').replace(/\/$/, '');
  if (!endpoint) throw new Error('TWIN_REGISTRY_BACKEND=table but TWIN_TABLE_ENDPOINT is unset');

  const credential = new DefaultAzureCredential();
  const tableName = instanceTableName(CONVERSATION_REFS_TABLE_NAME);
  const service = new TableServiceClient(endpoint, credential);
  try {
    await service.createTable(tableName);
  } catch (err) {
    const message = (err as Error).message;
    if (!/TableAlreadyExists|already exists/i.test(message)) {
      throw new Error(`create ${tableName} table failed: ${message}`);
    }
  }
  return new TableConversationRefsStore(
    new TableClient(endpoint, tableName, credential),
    REFS_PATH,
  );
}
