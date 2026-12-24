// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { createHash } from 'node:crypto';
import { DefaultAzureCredential } from '@azure/identity';
import {
  odata,
  TableClient,
  TableServiceClient,
  type TableEntity,
} from '@azure/data-tables';
import { getInstanceId, instanceTableName } from '../shared/instance-config.js';
import { Message as MessageCodec } from '@a2a-js/sdk';
import { TransientContent, RESULT_CONTENT_TTL_MS } from './content.js';
import type {
  AcceptedPeerInbox,
  PeerInboxRecord,
  PeerInboxStore,
} from './types.js';

export const PEER_INBOX_TABLE_NAME = 'peerinbox';

export class PeerInboxConflictError extends Error {}

function rowKey(messageId: string): string {
  return createHash('sha256').update(messageId).digest('base64url');
}

interface PeerInboxEntity extends TableEntity {
  messageId: string;
  senderBotId: string;
  senderOwnerOid?: string;
  targetBotId: string;
  scopeId: string;
  requestId?: string;
  contextId: string;
  messageJson: string;
  payloadHash: string;
  acknowledgementJson: string;
  text: string;
  replyTo?: string;
  teamsMessageId?: string;
  receivedAtMs: number;
  emittedAtMs?: number;
}

function toEntity(record: PeerInboxRecord): PeerInboxEntity {
  const ack = MessageCodec.fromJSON(JSON.parse(record.acknowledgementJson));
  return {
    partitionKey: record.targetBotId,
    rowKey: rowKey(record.messageId),
    ...record,
    messageJson: '',
    text: '',
    acknowledgementJson: JSON.stringify(MessageCodec.toJSON({ ...ack, parts: [] })),
  };
}

function fromEntity(entity: PeerInboxEntity): PeerInboxRecord {
  return {
    messageId: entity.messageId,
    senderBotId: entity.senderBotId,
    ...(entity.senderOwnerOid ? { senderOwnerOid: entity.senderOwnerOid } : {}),
    targetBotId: entity.targetBotId,
    scopeId: entity.scopeId,
    ...(entity.requestId ? { requestId: entity.requestId } : {}),
    contextId: entity.contextId,
    messageJson: entity.messageJson,
    payloadHash: entity.payloadHash,
    acknowledgementJson: entity.acknowledgementJson,
    text: entity.text,
    ...(entity.replyTo ? { replyTo: entity.replyTo } : {}),
    ...(entity.teamsMessageId ? { teamsMessageId: entity.teamsMessageId } : {}),
    receivedAtMs: entity.receivedAtMs,
    ...(entity.emittedAtMs === undefined ? {} : { emittedAtMs: entity.emittedAtMs }),
  };
}

function assertSame(existing: PeerInboxRecord, incoming: PeerInboxRecord): void {
  if (existing.messageId !== incoming.messageId || existing.payloadHash !== incoming.payloadHash) {
    throw new PeerInboxConflictError('messageId was already used with a different payload');
  }
}

export class InMemoryPeerInboxStore implements PeerInboxStore {
  private readonly rows = new Map<string, PeerInboxRecord>();

  async initialize(): Promise<void> {}

  async accept(record: PeerInboxRecord): Promise<AcceptedPeerInbox> {
    const key = `${record.targetBotId}\0${record.messageId}`;
    const existing = this.rows.get(key);
    if (existing) {
      assertSame(existing, record);
      return { record: structuredClone(existing), duplicate: true };
    }
    this.rows.set(key, structuredClone(record));
    return { record: structuredClone(record), duplicate: false };
  }

  async get(targetBotId: string, messageId: string): Promise<PeerInboxRecord | undefined> {
    const record = this.rows.get(`${targetBotId}\0${messageId}`);
    return record ? structuredClone(record) : undefined;
  }

  async listPending(targetBotId: string, receivedAfterMs?: number): Promise<PeerInboxRecord[]> {
    return [...this.rows.values()]
      .filter((record) => record.targetBotId === targetBotId
        && record.emittedAtMs === undefined
        && (receivedAfterMs === undefined || record.receivedAtMs > receivedAfterMs))
      .sort((left, right) => left.receivedAtMs - right.receivedAtMs)
      .map((record) => structuredClone(record));
  }

  async markEmitted(targetBotId: string, messageId: string, emittedAtMs: number): Promise<void> {
    const key = `${targetBotId}\0${messageId}`;
    const record = this.rows.get(key);
    if (!record) throw new Error('peer inbox row not found');
    record.emittedAtMs = emittedAtMs;
  }
}

export class TablePeerInboxStore implements PeerInboxStore {
  private readonly content = new TransientContent<Pick<PeerInboxRecord, 'messageJson' | 'text' | 'acknowledgementJson'>>();

  constructor(private readonly client: TableClient) {}

  async initialize(): Promise<void> {}

  async accept(record: PeerInboxRecord): Promise<AcceptedPeerInbox> {
    try {
      await this.content.write(`${record.targetBotId}\0${record.messageId}`, {
        messageJson: record.messageJson, text: record.text, acknowledgementJson: record.acknowledgementJson,
      }, RESULT_CONTENT_TTL_MS, () => this.client.createEntity(toEntity(record)));
      return { record, duplicate: false };
    } catch (error) {
      if ((error as { statusCode?: number }).statusCode !== 409) throw error;
      const existing = await this.get(record.targetBotId, record.messageId);
      if (!existing) throw new Error('conflicting peer inbox row disappeared');
      assertSame(existing, record);
      return { record: existing, duplicate: true };
    }
  }

  private async withContent(record: PeerInboxRecord): Promise<PeerInboxRecord> {
    return { ...record, ...await this.content.read(`${record.targetBotId}\0${record.messageId}`) };
  }

  async get(targetBotId: string, messageId: string): Promise<PeerInboxRecord | undefined> {
    try {
      return this.withContent(fromEntity(await this.client.getEntity<PeerInboxEntity>(
        targetBotId,
        rowKey(messageId),
      )));
    } catch (error) {
      if ((error as { statusCode?: number }).statusCode === 404) return undefined;
      throw error;
    }
  }

  async listPending(targetBotId: string, receivedAfterMs?: number): Promise<PeerInboxRecord[]> {
    let filter = odata`PartitionKey eq ${targetBotId}`;
    // A bare epoch-millisecond literal overflows Azure Table's Edm.Int32 parser.
    if (receivedAfterMs !== undefined) filter += ` and receivedAtMs gt ${receivedAfterMs.toFixed(1)}`;
    const records: PeerInboxRecord[] = [];
    for await (const entity of this.client.listEntities<PeerInboxEntity>({
      queryOptions: { filter },
    })) {
      const record = await this.withContent(fromEntity(entity));
      if (record.emittedAtMs === undefined) records.push(record);
    }
    return records.sort((left, right) => left.receivedAtMs - right.receivedAtMs);
  }

  async markEmitted(targetBotId: string, messageId: string, emittedAtMs: number): Promise<void> {
    await this.client.updateEntity({
      partitionKey: targetBotId,
      rowKey: rowKey(messageId),
      emittedAtMs,
    }, 'Merge');
    this.content.delete(`${targetBotId}\0${messageId}`);
  }
}

export async function openPeerInboxStore(): Promise<PeerInboxStore> {
  const mode = (process.env.TWIN_REGISTRY_BACKEND ?? 'json').toLowerCase();
  if (mode !== 'table') {
    throw new Error('Peer routing requires TWIN_REGISTRY_BACKEND=table for a durable peer inbox');
  }
  const endpoint = (process.env.TWIN_TABLE_ENDPOINT ?? '').replace(/\/$/, '');
  if (!endpoint) throw new Error('Peer routing requires TWIN_TABLE_ENDPOINT');
  if (getInstanceId() !== '0' && mode !== 'table') {
    throw new Error('Nonzero TWIN_INSTANCE_ID requires the Table backend');
  }
  const credential = new DefaultAzureCredential();
  const tableName = instanceTableName(PEER_INBOX_TABLE_NAME);
  const service = new TableServiceClient(endpoint, credential);
  try {
    await service.createTable(tableName);
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    if (!/TableAlreadyExists|already exists/i.test(message)) {
      throw new Error(`create ${tableName} table failed: ${message}`);
    }
  }
  const store = new TablePeerInboxStore(new TableClient(endpoint, tableName, credential));
  await store.initialize();
  return store;
}
