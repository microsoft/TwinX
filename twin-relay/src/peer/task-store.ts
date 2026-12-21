// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { createHash } from 'node:crypto';
import { DefaultAzureCredential } from '@azure/identity';
import { TaskState } from '@a2a-js/sdk';
import {
  TableClient,
  TableServiceClient,
  type TableEntity,
} from '@azure/data-tables';
import { instanceTableName } from '../shared/instance-config.js';
import type {
  AcceptedPeerTask,
  PeerTaskRecord,
  PeerTaskStore,
} from './types.js';
import type { PeerServiceKey } from './routing-store.js';
import { TransientContent, taskMetadataJson, restoreTaskContent, TASK_CONTENT_TTL_MS, RESULT_CONTENT_TTL_MS } from './content.js';

export const PEER_TASK_TABLE_NAME = 'peertasks';

function rowKey(taskId: string): string {
  return createHash('sha256').update(taskId).digest('base64url');
}

interface PeerTaskEntity extends TableEntity {
  taskId: string;
  centralTaskId?: string;
  contextId: string;
  submissionMessageId: string;
  requestId?: string;
  senderBotId: string;
  senderOwnerOid?: string;
  targetBotId: string;
  scopeId: string;
  payloadHash: string;
  inputMessageJson: string;
  inputText: string;
  taskJson: string;
  state: number;
  revision: number;
  receivedAtMs: number;
  updatedAtMs: number;
  admissionAttemptedAtMs?: number;
  resultTeamsMessageId?: string;
}

interface SourceTaskServiceEntity extends TableEntity {
  taskId: string;
  serviceKey: PeerServiceKey;
}

const SOURCE_SERVICE_PARTITION = 'source-service';

function toEntity(record: PeerTaskRecord): PeerTaskEntity {
  return {
    partitionKey: record.targetBotId,
    rowKey: rowKey(record.taskId),
    ...record,
    inputMessageJson: '',
    inputText: '',
    taskJson: taskMetadataJson(record.taskJson),
  };
}

function fromEntity(entity: PeerTaskEntity): PeerTaskRecord {
  const {
    partitionKey: _,
    rowKey: __,
    timestamp: ___,
    etag: ____,
    ...record
  } = entity;
  return record as PeerTaskRecord;
}

function assertSame(existing: PeerTaskRecord, incoming: PeerTaskRecord): void {
  if (
    existing.submissionMessageId !== incoming.submissionMessageId ||
    existing.payloadHash !== incoming.payloadHash ||
    existing.senderBotId !== incoming.senderBotId ||
    existing.targetBotId !== incoming.targetBotId ||
    existing.scopeId !== incoming.scopeId
  ) {
    throw new Error('task submission messageId was reused for different content');
  }

}

function needsRecovery(record: PeerTaskRecord, recoveryAfterMs?: number): boolean {
  return recoveryAfterMs === undefined
    || record.state === TaskState.TASK_STATE_SUBMITTED
    || record.state === TaskState.TASK_STATE_WORKING
    || record.state === TaskState.TASK_STATE_COMPLETED
      && !record.resultTeamsMessageId && record.updatedAtMs > recoveryAfterMs;
}

export class InMemoryPeerTaskStore implements PeerTaskStore {
  private readonly rows = new Map<string, PeerTaskRecord>();
  private readonly sourceServices = new Map<string, PeerServiceKey>();

  async initialize(): Promise<void> {}

  async rememberSourceService(taskId: string, serviceKey: PeerServiceKey): Promise<void> {
    this.sourceServices.set(taskId, serviceKey);
  }

  async getSourceService(taskId: string): Promise<PeerServiceKey | undefined> {
    return this.sourceServices.get(taskId);
  }

  async accept(record: PeerTaskRecord): Promise<AcceptedPeerTask> {
    const existing = this.rows.get(record.taskId);
    if (existing) {
      assertSame(existing, record);
      return { record: structuredClone(existing), duplicate: true };
    }
    this.rows.set(record.taskId, structuredClone(record));
    return { record: structuredClone(record), duplicate: false };
  }

  async get(taskId: string, targetBotId?: string): Promise<PeerTaskRecord | undefined> {
    const record = this.rows.get(taskId);
    return record && (targetBotId === undefined || record.targetBotId === targetBotId)
      ? structuredClone(record) : undefined;
  }

  async listForBot(targetBotId: string, recoveryAfterMs?: number): Promise<PeerTaskRecord[]> {
    return [...this.rows.values()]
      .filter((record) => record.targetBotId === targetBotId && needsRecovery(record, recoveryAfterMs))
      .sort((left, right) => left.receivedAtMs - right.receivedAtMs)
      .map((record) => structuredClone(record));
  }

  async update(
    taskId: string,
    expectedRevision: number,
    update: Partial<Pick<
      PeerTaskRecord,
      'taskJson' | 'state' | 'updatedAtMs' | 'admissionAttemptedAtMs'
    >>,
    targetBotId?: string,
  ): Promise<PeerTaskRecord | undefined> {
    const record = this.rows.get(taskId);
    if (!record || record.revision !== expectedRevision
      || targetBotId !== undefined && record.targetBotId !== targetBotId) return undefined;
    Object.assign(record, update);
    record.revision += 1;
    return structuredClone(record);
  }

  async setResultDisplay(
    taskId: string,
    teamsMessageId: string,
    targetBotId?: string,
  ): Promise<PeerTaskRecord | undefined> {
    const record = this.rows.get(taskId);
    if (!record || targetBotId !== undefined && record.targetBotId !== targetBotId) return undefined;
    record.resultTeamsMessageId ??= teamsMessageId;
    return structuredClone(record);
  }
}

export class TablePeerTaskStore implements PeerTaskStore {
  private readonly content = new TransientContent<Pick<PeerTaskRecord, 'inputMessageJson' | 'inputText' | 'taskJson'>>();

  constructor(private readonly client: TableClient) {}

  private async withContent(record: PeerTaskRecord): Promise<PeerTaskRecord> {
    const body = await this.content.read(`${record.targetBotId}\0${record.taskId}`);
    return { ...record, inputMessageJson: body?.inputMessageJson ?? record.inputMessageJson,
      inputText: body?.inputText ?? record.inputText,
      taskJson: restoreTaskContent(record.taskJson, body?.taskJson) };
  }

  private write<R>(record: PeerTaskRecord, persist: () => Promise<R>): Promise<R> {
    const terminal = [TaskState.TASK_STATE_COMPLETED, TaskState.TASK_STATE_FAILED,
      TaskState.TASK_STATE_CANCELED, TaskState.TASK_STATE_REJECTED].includes(record.state);
    return this.content.write(`${record.targetBotId}\0${record.taskId}`, {
      inputMessageJson: record.inputMessageJson, inputText: record.inputText, taskJson: record.taskJson,
    }, terminal ? RESULT_CONTENT_TTL_MS : TASK_CONTENT_TTL_MS, persist, record.revision);
  }

  async initialize(): Promise<void> {}

  async rememberSourceService(taskId: string, serviceKey: PeerServiceKey): Promise<void> {
    await this.client.upsertEntity({
      partitionKey: SOURCE_SERVICE_PARTITION,
      rowKey: rowKey(taskId),
      taskId,
      serviceKey,
    } satisfies SourceTaskServiceEntity, 'Replace');
  }

  async getSourceService(taskId: string): Promise<PeerServiceKey | undefined> {
    try {
      const entity = await this.client.getEntity<SourceTaskServiceEntity>(
        SOURCE_SERVICE_PARTITION,
        rowKey(taskId),
      );
      return entity.serviceKey === 'prod' || entity.serviceKey === 'test'
        ? entity.serviceKey
        : undefined;
    } catch (error) {
      if ((error as { statusCode?: number }).statusCode === 404) return undefined;
      throw error;
    }
  }

  async accept(record: PeerTaskRecord): Promise<AcceptedPeerTask> {
    try {
      await this.write(record, () => this.client.createEntity(toEntity(record)));
      return { record, duplicate: false };
    } catch (error) {
      if ((error as { statusCode?: number }).statusCode !== 409) throw error;
      const stored = await this.readEntity(record.taskId, record.targetBotId);
      if (!stored) throw new Error('conflicting peer task row disappeared');
      assertSame(fromEntity(stored), record);
      return { record: await this.withContent(fromEntity(stored)), duplicate: true };
    }
  }

  private async readEntity(taskId: string, targetBotId?: string): Promise<PeerTaskEntity | undefined> {
    if (targetBotId !== undefined) {
      try {
        return await this.client.getEntity<PeerTaskEntity>(targetBotId, rowKey(taskId));
      } catch (error) {
        if ((error as { statusCode?: number }).statusCode === 404) return undefined;
        throw error;
      }
    }
    const escaped = taskId.replace(/'/g, "''");
    for await (const entity of this.client.listEntities<PeerTaskEntity>({
      queryOptions: { filter: `taskId eq '${escaped}'` },
    })) {
      return entity;
    }
    return undefined;
  }

  async get(taskId: string, targetBotId?: string): Promise<PeerTaskRecord | undefined> {
    const entity = await this.readEntity(taskId, targetBotId);
    return entity ? this.withContent(fromEntity(entity)) : undefined;
  }

  async listForBot(targetBotId: string, recoveryAfterMs?: number): Promise<PeerTaskRecord[]> {
    const escaped = targetBotId.replace(/'/g, "''");
    let filter = `PartitionKey eq '${escaped}'`;
    if (recoveryAfterMs !== undefined) {
      filter += ` and (state eq ${TaskState.TASK_STATE_SUBMITTED} or state eq ${TaskState.TASK_STATE_WORKING}`
        + ` or (state eq ${TaskState.TASK_STATE_COMPLETED} and updatedAtMs gt ${recoveryAfterMs.toFixed(1)}))`;
    }
    const records: PeerTaskRecord[] = [];
    for await (const entity of this.client.listEntities<PeerTaskEntity>({
      queryOptions: { filter },
    })) {
      const record = await this.withContent(fromEntity(entity));
      if (needsRecovery(record, recoveryAfterMs)) records.push(record);
    }
    return records.sort((left, right) => left.receivedAtMs - right.receivedAtMs);
  }

  async update(
    taskId: string,
    expectedRevision: number,
    update: Partial<Pick<
      PeerTaskRecord,
      'taskJson' | 'state' | 'updatedAtMs' | 'admissionAttemptedAtMs'
    >>,
    targetBotId?: string,
  ): Promise<PeerTaskRecord | undefined> {
    const entity = await this.readEntity(taskId, targetBotId);
    if (!entity || entity.revision !== expectedRevision) return undefined;
    const next: PeerTaskRecord = {
      ...await this.withContent(fromEntity(entity)),
      ...update,
      revision: expectedRevision + 1,
    };
    try {
      await this.write(next, () => this.client.updateEntity(toEntity(next), 'Replace', {
        etag: typeof entity.etag === 'string' ? entity.etag : undefined,
      }));
      return next;
    } catch (error) {
      if ((error as { statusCode?: number }).statusCode === 412) return undefined;
      throw error;
    }
  }

  async setResultDisplay(
    taskId: string,
    teamsMessageId: string,
    targetBotId?: string,
  ): Promise<PeerTaskRecord | undefined> {
    const entity = await this.readEntity(taskId, targetBotId);
    if (!entity) return undefined;
    if (entity.resultTeamsMessageId) return this.withContent(fromEntity(entity));
    const next = { ...await this.withContent(fromEntity(entity)), resultTeamsMessageId: teamsMessageId };
    try {
      await this.client.updateEntity(toEntity(next), 'Replace', {
        etag: typeof entity.etag === 'string' ? entity.etag : undefined,
      });
      return next;
    } catch (error) {
      if ((error as { statusCode?: number }).statusCode === 412) return this.get(taskId, targetBotId);
      throw error;
    }
  }
}

export async function openPeerTaskStore(): Promise<PeerTaskStore> {
  const mode = (process.env.TWIN_REGISTRY_BACKEND ?? 'json').toLowerCase();
  if (mode !== 'table') {
    throw new Error('Peer routing requires TWIN_REGISTRY_BACKEND=table for durable tasks');
  }
  const endpoint = (process.env.TWIN_TABLE_ENDPOINT ?? '').replace(/\/$/, '');
  if (!endpoint) throw new Error('Peer routing requires TWIN_TABLE_ENDPOINT');
  const credential = new DefaultAzureCredential();
  const tableName = instanceTableName(PEER_TASK_TABLE_NAME);
  const service = new TableServiceClient(endpoint, credential);
  try {
    await service.createTable(tableName);
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    if (!/TableAlreadyExists|already exists/i.test(message)) throw error;
  }
  const store = new TablePeerTaskStore(new TableClient(endpoint, tableName, credential));
  await store.initialize();
  return store;
}
