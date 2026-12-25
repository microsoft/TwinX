// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import {
  odata,
  TableClient,
  TableTransaction,
  type TableEntity,
  type TableEntityResult,
  type TableServiceClientOptions,
} from '@azure/data-tables';
import type { TokenCredential } from '@azure/core-auth';
import { Task as TaskCodec, TaskState, Role } from '@a2a-js/sdk';
import { HttpError } from './errors.js';
import { MessageDue } from './message-due.js';
import { peerLog } from './log.js';
import { messageKey, stableKey } from './keys.js';
import { parseChannelMetadata } from './channel-metadata.js';
import { TransientContent, taskMetadataJson, restoreTaskContent, TASK_CONTENT_TTL_MS, RESULT_CONTENT_TTL_MS } from './content.js';
import type {
  AcceptedMessage,
  AcceptedTask,
  BotRecord,
  DeliveryAttempt,
  DurableMessage,
  DurableTask,
  ParticipationRecord,
  PeerStore,
  PeerTaskSummary,
  ScopeMetadata,
} from './types.js';

type BotEntity = Omit<BotRecord, 'iconUrl' | 'capabilityCard'> & {
  iconUrl?: string;
  capabilityCardJson?: string;
};
type ParticipationEntity = ParticipationRecord;
type ScopeMetadataEntity = Omit<ScopeMetadata, 'channelMetadata'> & {
  kind: 'scope-metadata'; channelMetadataJson?: string;
};
const SCOPE_METADATA_ROW = 'scope-metadata-v1';
type MessageEntity = Omit<
  DurableMessage,
  | 'etag'
  | 'acceptedAtMs'
  | 'expiresAtMs'
  | 'nextAttemptAtMs'
  | 'leaseUntilMs'
  | 'deliveredAtMs'
> & {
  kind: 'message';
  acceptedAt: Date;
  expiresAt: Date;
  nextAttemptAt: Date;
  leaseUntil: Date;
  deliveredAt?: Date;
  lastError?: string;
};
type AttemptEntity = Omit<DeliveryAttempt, 'startedAtMs' | 'completedAtMs'> & {
  kind: 'attempt';
  startedAt: Date;
  completedAt?: Date;
};
type TaskEntity = Omit<
  DurableTask,
  | 'etag'
  | 'createdAtMs'
  | 'updatedAtMs'
  | 'expiresAtMs'
  | 'nextActionAtMs'
  | 'leaseUntilMs'
> & {
  kind: 'task';
  createdAt: Date;
  updatedAt: Date;
  expiresAt: Date;
  nextActionAt: Date;
  leaseUntil: Date;
  taskState?: TaskState;
  taskStatusTimestamp?: string;
};

function storedCapabilityCard(value?: string): BotRecord['capabilityCard'] {
  if (!value) return undefined;
  const parsed = JSON.parse(value) as BotRecord['capabilityCard'] & { published?: boolean };
  if (typeof parsed.published === 'boolean') return parsed;
  return {
    ...parsed,
    published: true,
  };
}

function statusCode(error: unknown): number | undefined {
  if (typeof error !== 'object' || error === null) return undefined;
  const value = (error as { statusCode?: unknown }).statusCode;
  return typeof value === 'number' ? value : undefined;
}

function withoutKeys<T extends object>(
  entity: TableEntityResult<T>,
): T & { etag?: string } {
  const { partitionKey: _, rowKey: __, timestamp: ___, ...record } = entity;
  return record as T & { etag?: string };
}

function messageEntity(record: DurableMessage): TableEntity<MessageEntity> {
  const entity: TableEntity<MessageEntity> = {
    partitionKey: record.key,
    rowKey: 'message',
    kind: 'message',
    key: record.key,
    messageId: record.messageId,
    senderBotId: record.senderBotId,
    targetBotId: record.targetBotId,
    scopeId: record.scopeId,
    ...(record.requestId ? { requestId: record.requestId } : {}),
    contextId: record.contextId,
    acknowledgementId: record.acknowledgementId,
    payloadJson: '',
    payloadHash: record.payloadHash,
    status: record.status,
    attemptCount: record.attemptCount,
    acceptedAt: new Date(record.acceptedAtMs),
    expiresAt: new Date(record.expiresAtMs),
    nextAttemptAt: new Date(record.nextAttemptAtMs),
    leaseUntil: new Date(record.leaseUntilMs),
  };
  if (record.deliveredAtMs !== undefined) {
    entity.deliveredAt = new Date(record.deliveredAtMs);
  }
  if (record.lastError !== undefined) entity.lastError = record.lastError === 'CONTENT_UNAVAILABLE'
    ? record.lastError : 'DELIVERY_FAILED';
  return entity;
}

function durableMessage(entity: TableEntityResult<MessageEntity>): DurableMessage {
  const record = withoutKeys(entity);
  const {
    kind: _,
    acceptedAt,
    expiresAt,
    nextAttemptAt,
    leaseUntil,
    deliveredAt,
    ...message
  } = record;
  return {
    ...message,
    acceptedAtMs: acceptedAt.getTime(),
    expiresAtMs: expiresAt.getTime(),
    nextAttemptAtMs: nextAttemptAt.getTime(),
    leaseUntilMs: leaseUntil.getTime(),
    ...(deliveredAt ? { deliveredAtMs: deliveredAt.getTime() } : {}),
  };
}

function taskEntity(record: DurableTask): TableEntity<TaskEntity> {
  const task = TaskCodec.fromJSON(JSON.parse(record.taskJson));
  return {
    partitionKey: record.key,
    rowKey: 'task',
    kind: 'task',
    key: record.key,
    taskId: record.taskId,
    contextId: record.contextId,
    submissionMessageId: record.submissionMessageId,
    requestId: record.requestId,
    senderBotId: record.senderBotId,
    targetBotId: record.targetBotId,
    scopeId: record.scopeId,
    sourceRelayOid: record.sourceRelayOid,
    payloadJson: '',
    payloadHash: record.payloadHash,
    taskJson: taskMetadataJson(record.taskJson),
    taskState: task.status?.state ?? TaskState.TASK_STATE_UNSPECIFIED,
    ...(task.status?.timestamp ? { taskStatusTimestamp: task.status.timestamp } : {}),
    ...(record.executionTaskId ? { executionTaskId: record.executionTaskId } : {}),
    deliveryStatus: record.deliveryStatus,
    attemptCount: record.attemptCount,
    revision: record.revision,
    createdAt: new Date(record.createdAtMs),
    updatedAt: new Date(record.updatedAtMs),
    expiresAt: new Date(record.expiresAtMs),
    nextActionAt: new Date(record.nextActionAtMs),
    leaseUntil: new Date(record.leaseUntilMs),
    ...(record.lastError ? { lastError: record.lastError === 'CONTENT_UNAVAILABLE'
      ? record.lastError : 'DELIVERY_FAILED' } : {}),
  };
}

function durableTask(entity: TableEntityResult<TaskEntity>): DurableTask {
  const record = withoutKeys(entity);
  const {
    kind: _,
    createdAt,
    updatedAt,
    expiresAt,
    nextActionAt,
    leaseUntil,
    ...task
  } = record;
  return {
    ...task,
    createdAtMs: createdAt.getTime(),
    updatedAtMs: updatedAt.getTime(),
    expiresAtMs: expiresAt.getTime(),
    nextActionAtMs: nextActionAt.getTime(),
    leaseUntilMs: leaseUntil.getTime(),
  };
}

function botEntityRecord(record: BotRecord): BotEntity {
  const { capabilityCard, ...base } = record;
  return {
    ...base,
    ...(capabilityCard ? { capabilityCardJson: JSON.stringify(capabilityCard) } : {}),
  };
}

const DEFAULT_TABLE_ATTEMPT_TIMEOUT_MS = 10_000;
const DEFAULT_TABLE_OPERATION_TIMEOUT_MS = 15_000;
const TABLE_RETRY_OPTIONS = {
  maxRetries: 1,
  retryDelayInMs: 500,
  maxRetryDelayInMs: 1_500,
};

function combineAbortSignal(previous: unknown, deadlineMs: number): AbortSignal {
  const timeoutSignal = AbortSignal.timeout(deadlineMs);
  return previous instanceof AbortSignal
    ? AbortSignal.any([previous, timeoutSignal])
    : timeoutSignal;
}

/**
 * Bound every Azure Table operation (including 429 Retry-After waits) and HTTP
 * attempt, and disable gzip decompression.
 * @typespec/ts-http-runtime defaults request.timeout to 0 (infinite), honors
 * 429 Retry-After outside perRetry timeouts, and pipes compressed responses
 * through zlib without propagating abort/upstream errors, leaving
 * streamToText() pending indefinitely on a stalled gzip body.
 */
export function createTableClientOptions(
  options: {
    timeoutMs?: number;
    operationTimeoutMs?: number;
    allowInsecureConnection?: boolean;
  } = {},
): TableServiceClientOptions {
  const attemptTimeoutMs = options.timeoutMs ?? DEFAULT_TABLE_ATTEMPT_TIMEOUT_MS;
  const operationTimeoutMs = options.operationTimeoutMs
    ?? (options.timeoutMs !== undefined
      ? Math.max(attemptTimeoutMs, Math.round(attemptTimeoutMs * 1.5))
      : DEFAULT_TABLE_OPERATION_TIMEOUT_MS);
  return {
    ...(options.allowInsecureConnection ? { allowInsecureConnection: true } : {}),
    retryOptions: TABLE_RETRY_OPTIONS,
    additionalPolicies: [
      {
        position: 'perCall',
        policy: {
          name: 'peerTableBoundedOperationPolicy',
          async sendRequest(request, next) {
            const previousSignal = request.abortSignal;
            request.abortSignal = combineAbortSignal(previousSignal, operationTimeoutMs);
            try {
              return await next(request);
            } finally {
              request.abortSignal = previousSignal;
            }
          },
        },
      },
      {
        position: 'perRetry',
        policy: {
          name: 'peerTableBoundedAttemptPolicy',
          async sendRequest(request, next) {
            if (request.method !== 'HEAD') {
              request.headers.set('Accept-Encoding', 'identity');
            }
            const previousSignal = request.abortSignal;
            request.abortSignal = combineAbortSignal(previousSignal, attemptTimeoutMs);
            try {
              return await next(request);
            } finally {
              request.abortSignal = previousSignal;
            }
          },
        },
      },
    ],
  };
}

export function boundedTokenCredential(
  inner: TokenCredential,
  timeoutMs = DEFAULT_TABLE_ATTEMPT_TIMEOUT_MS,
): TokenCredential {
  return {
    getToken(scopes, options) {
      const attemptSignal = AbortSignal.timeout(timeoutMs);
      const callerSignal = options?.abortSignal;
      const abortSignal = callerSignal instanceof AbortSignal
        ? AbortSignal.any([callerSignal, attemptSignal])
        : attemptSignal;
      const pending = inner.getToken(scopes, { ...options, abortSignal });
      return new Promise((resolve, reject) => {
        const timer = setTimeout(() => {
          pending.catch(() => undefined);
          const error = new Error(`Token acquisition timed out after ${timeoutMs}ms`);
          error.name = 'AbortError';
          reject(error);
        }, timeoutMs);
        timer.unref();
        pending.then(
          (value) => { clearTimeout(timer); resolve(value); },
          (error) => { clearTimeout(timer); reject(error); },
        );
      });
    },
  };
}

export class AzureTablePeerStore implements PeerStore {
  private readonly content = new TransientContent<{ payloadJson: string; taskJson?: string }>();
  private readonly dueReadLogAfter: Record<string, number> = {};
  private readonly bots: TableClient;
  private readonly participations: TableClient;
  private readonly messages: TableClient;
  private readonly tasks: TableClient;
  private readonly due: MessageDue;

  private logDueRead(kind: string, fields: {
    candidateCount: number; hydratedCount: number; latencyMs: number; oldestDueAgeMs: number;
  }): void {
    const now = Date.now();
    if (now < (this.dueReadLogAfter[kind] ?? 0) && fields.latencyMs < 1_000) return;
    this.dueReadLogAfter[kind] = now + 60_000;
    peerLog.info('peer-storage', `${kind}.due-read`, fields);
  }

  constructor(
    endpoint: string,
    tablePrefix: string,
    credential: TokenCredential,
    options?: {
      timeoutMs?: number;
      operationTimeoutMs?: number;
      allowInsecureConnection?: boolean;
    },
  ) {
    const boundedCredential = boundedTokenCredential(
      credential,
      options?.timeoutMs ?? DEFAULT_TABLE_ATTEMPT_TIMEOUT_MS,
    );
    const clientOptions = createTableClientOptions(options);
    this.due = new MessageDue(new TableClient(endpoint, `${tablePrefix}MessageDue`, boundedCredential, clientOptions));
    this.bots = new TableClient(endpoint, `${tablePrefix}Bots`, boundedCredential, clientOptions);
    this.participations = new TableClient(
      endpoint,
      `${tablePrefix}Participation`,
      boundedCredential,
      clientOptions,
    );
    this.messages = new TableClient(endpoint, `${tablePrefix}Messages`, boundedCredential, clientOptions);
    this.tasks = new TableClient(endpoint, `${tablePrefix}Tasks`, boundedCredential, clientOptions);
  }

  async initialize(): Promise<void> {
    await Promise.all([
      this.bots.createTable(),
      this.participations.createTable(),
      this.messages.createTable(),
      this.tasks.createTable(),
    ]);
    await this.due.initialize(this.messages);
  }

  async registerBot(
    relayOid: string,
    bot: Omit<BotRecord,
      'relayOid' | 'createdAt' | 'updatedAt' | 'capabilityCard' | 'acceptPeerMessages' | 'receptionVersion'>,
    now: string,
    expectedPreviousRelayOid?: string,
    initialReception?: boolean,
  ): Promise<BotRecord> {
    const partitionKey = 'bot';
    const rowKey = stableKey(bot.botId);
    let existing: TableEntityResult<BotEntity> | undefined;
    try {
      existing = await this.bots.getEntity<BotEntity>(partitionKey, rowKey);
    } catch (error) {
      if (statusCode(error) !== 404) throw error;
    }
    if (
      existing?.relayOid
      && existing.relayOid !== relayOid
      && existing.relayOid !== expectedPreviousRelayOid
    ) {
      throw new HttpError(403, 'bot is owned by another relay');
    }
    const recordFrom = (current?: TableEntityResult<BotEntity>): BotRecord => ({
      ...bot,
      relayOid,
      acceptPeerMessages: (current?.receptionVersion ?? 0) >= 1
        ? current?.acceptPeerMessages === true
        : initialReception === true,
      ...((current?.receptionVersion ?? 0) >= 1 || initialReception !== undefined
        ? { receptionVersion: current?.receptionVersion ?? 1 }
        : {}),
      ...(current?.capabilityCardJson
        ? { capabilityCard: storedCapabilityCard(current.capabilityCardJson) }
        : {}),
      createdAt: current?.createdAt ?? now,
      updatedAt: now,
    });
    const updateExisting = async (
      initial: TableEntityResult<BotEntity>,
    ): Promise<BotRecord> => {
      let current = initial;
      for (let attempt = 0; attempt < 3; attempt += 1) {
        if (
          current.relayOid !== relayOid
          && current.relayOid !== expectedPreviousRelayOid
        ) {
          throw new HttpError(403, 'bot is owned by another relay');
        }
        const record = recordFrom(current);
        try {
          await this.bots.updateEntity(
            { partitionKey, rowKey, ...botEntityRecord(record) },
            'Replace',
            { etag: current.etag },
          );
          return record;
        } catch (error) {
          if (statusCode(error) !== 412) throw error;
          current = await this.bots.getEntity<BotEntity>(partitionKey, rowKey);
        }
      }
      throw new HttpError(409, 'bot registration conflict');
    };
    if (existing) {
      return updateExisting(existing);
    }
    const record = recordFrom();
    const entity: TableEntity<BotEntity> = {
      partitionKey,
      rowKey,
      ...botEntityRecord(record),
    };
    try {
      await this.bots.createEntity(entity);
      return record;
    } catch (error) {
      if (statusCode(error) !== 409) throw error;
      const raced = await this.bots.getEntity<BotEntity>(partitionKey, rowKey);
      if (raced.relayOid !== relayOid) {
        throw new HttpError(403, 'bot is owned by another relay');
      }
      return updateExisting(raced);
    }
  }

  async getBot(botId: string): Promise<BotRecord | undefined> {
    try {
      const entity = await this.bots.getEntity<BotEntity>('bot', stableKey(botId));
      const record = withoutKeys(entity);
      return {
        botId: record.botId,
        relayOid: record.relayOid,
        homeRelayUrl: record.homeRelayUrl,
        displayName: record.displayName,
        ...(record.ownerOid ? { ownerOid: record.ownerOid } : {}),
        acceptPeerMessages:
          (record.receptionVersion ?? 0) >= 1 && record.acceptPeerMessages === true,
        ...((record.receptionVersion ?? 0) >= 1
          ? { receptionVersion: record.receptionVersion }
          : {}),
        ...(record.iconUrl ? { iconUrl: record.iconUrl } : {}),
        ...(record.capabilityCardJson
          ? { capabilityCard: storedCapabilityCard(record.capabilityCardJson) }
          : {}),
        createdAt: record.createdAt,
        updatedAt: record.updatedAt,
      };
    } catch (error) {
      if (statusCode(error) === 404) return undefined;
      throw error;
    }
  }

  async setReception(
    relayOid: string,
    botId: string,
    enabled: boolean,
    automatic = false,
  ): Promise<boolean> {
    const partitionKey = 'bot';
    const rowKey = stableKey(botId);
    const bot = await this.bots.getEntity<BotEntity>(partitionKey, rowKey);
    if (bot.relayOid !== relayOid) throw new HttpError(403, 'bot is not owned by this relay');
    if (automatic && (bot.receptionVersion ?? 0) >= 2) {
      return bot.acceptPeerMessages === true;
    }
    try {
      await this.bots.updateEntity({
        partitionKey, rowKey, acceptPeerMessages: enabled, receptionVersion: 2,
      },
        'Merge', { etag: bot.etag });
    } catch (error) {
      if (statusCode(error) === 412 && automatic) {
        const current = await this.bots.getEntity<BotEntity>(partitionKey, rowKey);
        if ((current.receptionVersion ?? 0) >= 2) return current.acceptPeerMessages === true;
      }
      if (statusCode(error) === 412) throw new HttpError(409, 'bot changed; reload and try again');
      throw error;
    }
    return enabled;
  }

  async setCapabilityCard(
      relayOid: string,
      botId: string,
      expectedVersion: number,
      card: import('./types.js').CapabilityCard,
    ): Promise<import('./types.js').CapabilityCard> {
      const partitionKey = 'bot';
      const rowKey = stableKey(botId);
      let existing: TableEntityResult<BotEntity>;
      try {
        existing = await this.bots.getEntity<BotEntity>(partitionKey, rowKey);
      } catch (error) {
        if (statusCode(error) === 404) throw new HttpError(403, 'bot is not owned by this relay');
        throw error;
      }
      for (let attempt = 0; attempt < 3; attempt += 1) {
        if (existing.relayOid !== relayOid) {
          throw new HttpError(403, 'bot is not owned by this relay');
        }
        const current = storedCapabilityCard(existing.capabilityCardJson);
        if ((current?.version ?? 0) !== expectedVersion) {
          throw new HttpError(409, 'capability card version conflict');
        }
        try {
          await this.bots.updateEntity({
            partitionKey,
            rowKey,
            capabilityCardJson: JSON.stringify(card),
            updatedAt: card.updatedAt,
          }, 'Merge', { etag: existing.etag });
          return card;
        } catch (error) {
          if (statusCode(error) !== 412) throw error;
          existing = await this.bots.getEntity<BotEntity>(partitionKey, rowKey);
        }
      }
      throw new HttpError(409, 'capability card version conflict');
  }

  async setParticipation(record: ParticipationRecord): Promise<void> {
    await this.participations.upsertEntity(
      {
        partitionKey: stableKey(record.scopeId),
        rowKey: stableKey(record.botId),
        ...record,
      },
      'Replace',
    );
  }

  async removeParticipation(botId: string, scopeId: string): Promise<void> {
    try {
      await this.participations.deleteEntity(stableKey(scopeId), stableKey(botId));
    } catch (error) {
      if (statusCode(error) !== 404) throw error;
    }
  }

  async hasParticipation(botId: string, scopeId: string, notBefore?: string): Promise<boolean> {
    try {
      const entity = await this.participations.getEntity<ParticipationEntity>(
        stableKey(scopeId),
        stableKey(botId),
      );
      return !notBefore || entity.reportedAt >= notBefore;
    } catch (error) {
      if (statusCode(error) === 404) return false;
      throw error;
    }
  }

  async listParticipants(scopeId: string, notBefore?: string): Promise<string[]> {
    const botIds: string[] = [];
    for await (const entity of this.participations.listEntities<ParticipationEntity>({
      queryOptions: {
        filter: `PartitionKey eq '${stableKey(scopeId)}'`,
        select: ['botId', 'reportedAt'],
      },
    })) {
      if (
        typeof entity.botId === 'string'
        && (!notBefore || entity.reportedAt >= notBefore)
      ) {
        botIds.push(entity.botId);
      }
    }
    return botIds;
  }

  async listParticipationsForBot(botId: string): Promise<ParticipationRecord[]> {
    const escaped = botId.replace(/'/g, "''");
    const records: ParticipationRecord[] = [];
    for await (const entity of this.participations.listEntities<ParticipationEntity>({
      queryOptions: {
        filter: `botId eq '${escaped}'`,
        select: ['botId', 'scopeId', 'reportedAt'],
      },
    })) {
      records.push({
        botId: entity.botId,
        scopeId: entity.scopeId,
        reportedAt: entity.reportedAt,
      });
    }
    return records.sort((left, right) => right.reportedAt.localeCompare(left.reportedAt));
  }

  async getScopeMetadata(scopeId: string): Promise<ScopeMetadata | undefined> {
    try {
      const entity = await this.participations.getEntity<ScopeMetadataEntity>(
        stableKey(scopeId),
        SCOPE_METADATA_ROW,
      );
      return {
        scopeId: entity.scopeId,
        displayNameOverride: entity.displayNameOverride,
        updatedAt: entity.updatedAt,
        updatedByBotId: entity.updatedByBotId,
        ...(entity.channelMetadataJson ? {
          channelMetadata: parseChannelMetadata(JSON.parse(entity.channelMetadataJson), entity.scopeId),
          channelMetadataUpdatedAt: entity.channelMetadataUpdatedAt,
        } : {}),
      };
    } catch (error) {
      if (statusCode(error) === 404) return undefined;
      throw error;
    }
  }

  async setScopeMetadata(record: ScopeMetadata): Promise<ScopeMetadata> {
    const { channelMetadata, ...fields } = record;
    await this.participations.upsertEntity({
      partitionKey: stableKey(record.scopeId),
      rowKey: SCOPE_METADATA_ROW,
      kind: 'scope-metadata',
      ...fields,
      ...(channelMetadata ? { channelMetadataJson: JSON.stringify(channelMetadata) } : {}),
    }, 'Merge');
    return (await this.getScopeMetadata(record.scopeId))!;
  }

  async acceptMessage(record: DurableMessage): Promise<AcceptedMessage> {
    let accepted: AcceptedMessage;
    try {
      await this.content.write(`message:${record.key}`, { payloadJson: record.payloadJson },
        Math.max(0, record.expiresAtMs - Date.now()), () => this.messages.createEntity(messageEntity(record)));
      accepted = { record, duplicate: false };
    } catch (error) {
      if (statusCode(error) !== 409) throw error;
      const existing = durableMessage(
        await this.messages.getEntity<MessageEntity>(record.key, 'message'),
      );
      if (
        existing.messageId !== record.messageId ||
        existing.payloadHash !== record.payloadHash ||
        existing.senderBotId !== record.senderBotId ||
        existing.targetBotId !== record.targetBotId ||
        existing.scopeId !== record.scopeId
      ) {
        throw new HttpError(409, 'messageId was already used for different content');
      }
      accepted = { record: await this.messageWithContent(existing), duplicate: true };
    }
    await this.due.sync(accepted.record);
    return accepted;
  }

  private async messageWithContent(record: DurableMessage): Promise<DurableMessage> {
    const body = await this.content.read(`message:${record.key}`);
    return { ...record, payloadJson: body?.payloadJson ?? record.payloadJson };
  }

  private async taskWithContent(record: DurableTask): Promise<DurableTask> {
    const body = await this.content.read(`task:${record.key}`);
    const task = TaskCodec.fromJSON(JSON.parse(restoreTaskContent(record.taskJson, body?.taskJson)));
    if (record.lastError === 'CONTENT_UNAVAILABLE' && task.status) {
      task.status.message = {
        messageId: `${record.taskId}-content-unavailable`, contextId: record.contextId, taskId: record.taskId,
        role: Role.ROLE_AGENT, parts: [{
          content: { $case: 'text', value: 'Task tracking failed: content is unavailable. Execution outcome may be unknown; the task was not replayed.' },
          metadata: undefined, filename: '', mediaType: 'text/plain',
        }], metadata: undefined, extensions: [], referenceTaskIds: [],
      };
    }
    return { ...record, payloadJson: body?.payloadJson ?? record.payloadJson,
      taskJson: JSON.stringify(TaskCodec.toJSON(task)) };
  }

  private writeTask<R>(record: DurableTask, persist: () => Promise<R>): Promise<R> {
    return this.content.write(`task:${record.key}`, { payloadJson: record.payloadJson, taskJson: record.taskJson },
      ['terminal', 'failed'].includes(record.deliveryStatus) ? RESULT_CONTENT_TTL_MS : TASK_CONTENT_TTL_MS, persist, record.revision);
  }

  private async syncAfterCommit(next: DurableMessage, previous: DurableMessage): Promise<void> {
    try { await this.due.sync(next, previous); }
    catch (e) {
      // Delivery already committed. A pointer error must never turn success into a retry.
      peerLog.error('peer-storage', 'messages.due-sync-failed', { key: next.key, statusCode: statusCode(e) });
    }
  }

  async listDueMessages(nowMs: number, limit: number): Promise<DurableMessage[]> {
    const startedAtMs = Date.now();
    const due = await this.due.list(nowMs, limit, id => this.getMessage(id));
    this.logDueRead('messages', { candidateCount: due.length, hydratedCount: due.length,
      latencyMs: Date.now() - startedAtMs, oldestDueAgeMs: due.length
        ? nowMs - (due[0]!.status === 'delivering' ? due[0]!.leaseUntilMs : due[0]!.nextAttemptAtMs) : 0 });
    return due;
  }

  async beginAttempt(
    candidate: DurableMessage,
    nowMs: number,
    leaseUntilMs: number,
  ): Promise<DurableMessage | undefined> {
    if (!candidate.etag) return undefined;
    const claimed: DurableMessage = {
      ...candidate,
      status: 'delivering',
      attemptCount: candidate.attemptCount + 1,
      leaseUntilMs,
    };
    const attempt: TableEntity<AttemptEntity> = {
      partitionKey: candidate.key,
      rowKey: `attempt-${String(claimed.attemptCount).padStart(6, '0')}`,
      kind: 'attempt',
      messageKey: candidate.key,
      attemptNumber: claimed.attemptCount,
      startedAt: new Date(nowMs),
      outcome: 'started',
    };
    const transaction = new TableTransaction();
    if (candidate.status === 'delivering' && candidate.attemptCount > 0) {
      const previousRowKey = `attempt-${String(candidate.attemptCount).padStart(6, '0')}`;
      try {
        const previous = await this.messages.getEntity<AttemptEntity>(
          candidate.key,
          previousRowKey,
        );
        if (previous.outcome === 'started') {
          transaction.updateEntity(
            {
              partitionKey: candidate.key,
              rowKey: previousRowKey,
              kind: 'attempt',
              messageKey: candidate.key,
              attemptNumber: candidate.attemptCount,
              startedAt: previous.startedAt,
              completedAt: new Date(nowMs),
              outcome: 'retry',
              error: 'delivery lease expired',
            },
            'Replace',
            { etag: previous.etag },
          );
        }
      } catch (error) {
        if (statusCode(error) !== 404) throw error;
      }
    }
    transaction.updateEntity(messageEntity(claimed), 'Replace', {
      etag: candidate.etag,
    });
    transaction.createEntity(attempt);
    try {
      const persist = () => this.messages.submitTransaction(transaction.actions);
      if (candidate.payloadJson && !this.content.get(`message:${candidate.key}`)) {
        await this.content.write(`message:${candidate.key}`, { payloadJson: candidate.payloadJson },
          Math.max(0, candidate.expiresAtMs - Date.now()), persist);
      } else {
        await persist();
      }
      await this.syncAfterCommit(claimed, candidate);
      return this.messageWithContent(claimed);
    } catch (error) {
      if (statusCode(error) === 409 || statusCode(error) === 412) return undefined;
      throw error;
    }
  }

  async finishAttempt(
    key: string,
    attemptNumber: number,
    update: {
      status: DurableMessage['status'];
      completedAtMs: number;
      nextAttemptAtMs: number;
      deliveredAtMs?: number;
      error?: string;
    },
  ): Promise<void> {
    const currentEntity = await this.messages.getEntity<MessageEntity>(key, 'message');
    const current = durableMessage(currentEntity);
    if (
      current.attemptCount !== attemptNumber
      || current.status === 'delivered'
      || current.status === 'failed'
      || current.status === 'expired'
    ) {
      return;
    }
    const attemptRowKey = `attempt-${String(attemptNumber).padStart(6, '0')}`;
    const attemptEntity = await this.messages.getEntity<AttemptEntity>(key, attemptRowKey);
    const next: DurableMessage = {
      ...current,
      status: update.status,
      nextAttemptAtMs: update.nextAttemptAtMs,
      leaseUntilMs: 0,
      ...(update.deliveredAtMs !== undefined
        ? { deliveredAtMs: update.deliveredAtMs }
        : {}),
      lastError: update.error,
    };
    const outcome: DeliveryAttempt['outcome'] =
      update.status === 'delivered'
        ? 'delivered'
        : update.status === 'failed'
          ? 'failed'
          : update.status === 'expired'
            ? 'expired'
            : 'retry';
    const transaction = new TableTransaction();
    transaction.updateEntity(messageEntity(next), 'Replace', {
      etag: currentEntity.etag,
    });
    transaction.updateEntity(
      {
        partitionKey: key,
        rowKey: attemptRowKey,
        kind: 'attempt',
        messageKey: key,
        attemptNumber,
        startedAt: attemptEntity.startedAt,
        completedAt: new Date(update.completedAtMs),
        outcome,
        ...(update.error !== undefined ? { error: update.error === 'CONTENT_UNAVAILABLE'
          ? update.error : 'DELIVERY_FAILED' } : {}),
      },
      'Replace',
      { etag: attemptEntity.etag },
    );
    await this.messages.submitTransaction(transaction.actions);
    await this.syncAfterCommit(next, current);
    if (update.status !== 'pending') this.content.delete(`message:${key}`);
  }

  async expireMessage(key: string, nowMs: number): Promise<void> {
    const entity = await this.messages.getEntity<MessageEntity>(key, 'message');
    const current = durableMessage(entity);
    if (current.status === 'delivered') return;
    await this.messages.updateEntity(
      messageEntity({
        ...current,
        status: 'expired',
        leaseUntilMs: 0,
        nextAttemptAtMs: nowMs,
      }),
      'Replace',
      { etag: entity.etag },
    );
    await this.syncAfterCommit({ ...current, status: 'expired' }, current);
    this.content.delete(`message:${key}`);
  }

  async getMessage(id: string): Promise<DurableMessage | undefined> {
    try {
      return this.messageWithContent(durableMessage(
        await this.messages.getEntity<MessageEntity>(messageKey(id), 'message'),
      ));
    } catch (error) {
      if (statusCode(error) === 404) return undefined;
      throw error;
    }
  }

  async listAttempts(id: string): Promise<DeliveryAttempt[]> {
    const key = messageKey(id);
    const attempts: DeliveryAttempt[] = [];
    for await (const entity of this.messages.listEntities<AttemptEntity>({
      queryOptions: {
        filter: `PartitionKey eq '${key}' and kind eq 'attempt'`,
      },
    })) {
      const record = withoutKeys(entity);
      const { kind: _, startedAt, completedAt, ...attempt } = record;
      attempts.push({
        ...attempt,
        startedAtMs: startedAt.getTime(),
        ...(completedAt ? { completedAtMs: completedAt.getTime() } : {}),
      });
    }
    return attempts.sort((left, right) => left.attemptNumber - right.attemptNumber);
  }

  async acceptTask(record: DurableTask): Promise<AcceptedTask> {
    try {
      await this.writeTask(record, () => this.tasks.createEntity(taskEntity(record)));
      return { record, duplicate: false };
    } catch (error) {
      if (statusCode(error) !== 409) throw error;
      const existing = durableTask(
        await this.tasks.getEntity<TaskEntity>(record.key, 'task'),
      );
      if (
        existing.submissionMessageId !== record.submissionMessageId ||
        existing.payloadHash !== record.payloadHash ||
        existing.senderBotId !== record.senderBotId ||
        existing.targetBotId !== record.targetBotId ||
        existing.scopeId !== record.scopeId
      ) {
        throw new HttpError(409, 'task submission messageId was reused for different content');
      }
      return { record: await this.taskWithContent(existing), duplicate: true };
    }
  }

  async getTask(taskId: string): Promise<DurableTask | undefined> {
    try {
      return this.taskWithContent(durableTask(
        await this.tasks.getEntity<TaskEntity>(messageKey(taskId), 'task'),
      ));
    } catch (error) {
      if (statusCode(error) === 404) return undefined;
      throw error;
    }
  }

  async listTasks(sourceRelayOid: string): Promise<DurableTask[]> {
    const records: DurableTask[] = [];
    const escaped = sourceRelayOid.replace(/'/g, "''");
    for await (const entity of this.tasks.listEntities<TaskEntity>({
      queryOptions: { filter: `RowKey eq 'task' and sourceRelayOid eq '${escaped}'` },
    })) {
      records.push(await this.taskWithContent(durableTask(entity)));
    }
    return records.sort((left, right) => right.updatedAtMs - left.updatedAtMs);
  }

  async listTaskSummaries(sourceRelayOid: string): Promise<PeerTaskSummary[]> {
    const records: PeerTaskSummary[] = [];
    const filter = odata`RowKey eq 'task' and sourceRelayOid eq ${sourceRelayOid}`;
    for await (const entity of this.tasks.listEntities<Pick<
      TaskEntity, 'taskId' | 'contextId' | 'createdAt' | 'taskState' | 'taskStatusTimestamp'
    >>({
      queryOptions: { filter, select: ['PartitionKey', 'RowKey', 'taskId', 'contextId', 'createdAt', 'taskState', 'taskStatusTimestamp'] },
    })) {
      let status = entity.taskState;
      let statusTimestamp = entity.taskStatusTimestamp;
      if (status === undefined) {
        if (typeof entity.partitionKey !== 'string' || typeof entity.rowKey !== 'string') {
          throw new Error('Task summary projection omitted its Table keys');
        }
        const record = await this.getTask(entity.taskId);
        if (!record) continue;
        const task = TaskCodec.fromJSON(JSON.parse(record.taskJson));
        status = task.status?.state ?? TaskState.TASK_STATE_UNSPECIFIED;
        statusTimestamp = task.status?.timestamp;
        if (record.etag === entity.etag) {
          try {
            await this.tasks.updateEntity({
              partitionKey: entity.partitionKey, rowKey: entity.rowKey,
              taskState: status,
              ...(statusTimestamp ? { taskStatusTimestamp: statusTimestamp } : {}),
            }, 'Merge', { etag: entity.etag });
          } catch (error) {
            if (statusCode(error) !== 412) throw error;
          }
        }
      }
      records.push({
        taskId: entity.taskId, contextId: entity.contextId,
        createdAtMs: entity.createdAt.getTime(), status,
        ...(statusTimestamp ? { statusTimestamp } : {}),
      });
    }
    return records;
  }

  async listDueTasks(nowMs: number, limit: number): Promise<DurableTask[]> {
    const startedAtMs = Date.now();
    const now = new Date(nowMs);
    const filter = odata`RowKey eq 'task' and (deliveryStatus eq 'pending' or deliveryStatus eq 'delivering' or deliveryStatus eq 'tracking') and nextActionAt le ${now} and leaseUntil le ${now}`;
    const candidates: Array<TableEntityResult<Pick<TaskEntity, 'taskId' | 'nextActionAt'>>> = [];
    for await (const entity of this.tasks.listEntities<Pick<TaskEntity, 'taskId' | 'nextActionAt'>>({
      queryOptions: { filter, select: ['taskId', 'nextActionAt'] },
    })) {
      candidates.push(entity);
    }
    candidates.sort((left, right) => left.nextActionAt.getTime() - right.nextActionAt.getTime());
    const due: DurableTask[] = [];
    for (const candidate of candidates.slice(0, limit)) {
      const record = await this.getTask(candidate.taskId);
      if (record && record.etag === candidate.etag) due.push(record);
    }
    this.logDueRead('tasks', {
      candidateCount: candidates.length, hydratedCount: due.length,
      latencyMs: Date.now() - startedAtMs,
      oldestDueAgeMs: candidates.length ? Math.max(0, nowMs - candidates[0]!.nextActionAt.getTime()) : 0,
    });
    return due;
  }

  async claimTask(
    candidate: DurableTask,
    nowMs: number,
    leaseUntilMs: number,
  ): Promise<DurableTask | undefined> {
    if (!candidate.etag) return undefined;
    const claimed: DurableTask = {
      ...candidate,
      revision: candidate.revision + 1,
      attemptCount: candidate.attemptCount + 1,
      deliveryStatus: 'delivering',
      updatedAtMs: nowMs,
      leaseUntilMs,
    };
    try {
      await this.writeTask(claimed, () => this.tasks.updateEntity(taskEntity(claimed), 'Replace', {
        etag: candidate.etag,
      }));
      return claimed;
    } catch (error) {
      if (statusCode(error) === 409 || statusCode(error) === 412) return undefined;
      throw error;
    }
  }

  async updateTask(
    key: string,
    claimedRevision: number,
    update: Partial<Pick<
      DurableTask,
      | 'taskJson'
      | 'executionTaskId'
      | 'deliveryStatus'
      | 'updatedAtMs'
      | 'nextActionAtMs'
      | 'leaseUntilMs'
      | 'lastError'
      | 'attemptCount'
    >>,
  ): Promise<boolean> {
    let entity: TableEntityResult<TaskEntity>;
    try {
      entity = await this.tasks.getEntity<TaskEntity>(key, 'task');
    } catch (error) {
      if (statusCode(error) === 404) return false;
      throw error;
    }
    const current = await this.taskWithContent(durableTask(entity));
    if (current.revision !== claimedRevision) return false;
    const next: DurableTask = {
      ...current,
      ...update,
      revision: current.revision + 1,
    };
    try {
      await this.writeTask(next, () => this.tasks.updateEntity(taskEntity(next), 'Replace', {
        etag: entity.etag,
      }));
      return true;
    } catch (error) {
      if (statusCode(error) === 409 || statusCode(error) === 412) return false;
      throw error;
    }
  }
}
