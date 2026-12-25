// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { Message, Task, TaskState } from '@a2a-js/sdk';

export interface RelayPrincipal {
  oid: string;
}

export interface BotRecord {
  botId: string;
  relayOid: string;
  homeRelayUrl: string;
  displayName: string;
  ownerOid?: string;
  acceptPeerMessages?: boolean;
  receptionVersion?: number;
  iconUrl?: string;
  capabilityCard?: CapabilityCard;
  createdAt: string;
  updatedAt: string;
}

export interface CapabilityCard {
  capabilities: string[];
  interests: string[];
  availability: 'available' | 'limited' | 'unavailable';
  published: boolean;
  version: number;
  updatedAt: string;
  publishedAt?: string;
}

export type PublishedCapabilityCard = Omit<CapabilityCard, 'published' | 'publishedAt'> & {
  publishedAt: string;
};

export interface ParticipationRecord {
  botId: string;
  scopeId: string;
  reportedAt: string;
}

export interface ScopeMetadata {
  scopeId: string;
  displayNameOverride?: string;
  updatedAt: string;
  updatedByBotId: string;
  channelMetadata?: ChannelMetadata;
  channelMetadataUpdatedAt?: string;
}

export interface ChannelMetadata {
  teamId: string;
  teamName: string | null;
  channelId: string;
  channelName: string | null;
  channelNameStatus: 'available' | 'default' | 'missing';
}

export type DeliveryStatus =
  | 'pending'
  | 'delivering'
  | 'delivered'
  | 'expired'
  | 'failed';

export interface DurableMessage {
  key: string;
  messageId: string;
  senderBotId: string;
  targetBotId: string;
  scopeId: string;
  requestId?: string;
  contextId: string;
  acknowledgementId: string;
  payloadJson: string;
  payloadHash: string;
  status: DeliveryStatus;
  attemptCount: number;
  acceptedAtMs: number;
  expiresAtMs: number;
  nextAttemptAtMs: number;
  leaseUntilMs: number;
  deliveredAtMs?: number;
  lastError?: string;
  etag?: string;
}

export interface DeliveryAttempt {
  messageKey: string;
  attemptNumber: number;
  startedAtMs: number;
  completedAtMs?: number;
  outcome: 'started' | 'delivered' | 'retry' | 'failed' | 'expired';
  error?: string;
}

export interface AcceptedMessage {
  record: DurableMessage;
  duplicate: boolean;
}

export type TaskDeliveryStatus =
  | 'pending'
  | 'delivering'
  | 'tracking'
  | 'terminal'
  | 'failed';

export interface DurableTask {
  key: string;
  taskId: string;
  contextId: string;
  submissionMessageId: string;
  requestId: string;
  senderBotId: string;
  targetBotId: string;
  scopeId: string;
  sourceRelayOid: string;
  payloadJson: string;
  payloadHash: string;
  taskJson: string;
  executionTaskId?: string;
  deliveryStatus: TaskDeliveryStatus;
  attemptCount: number;
  revision: number;
  createdAtMs: number;
  updatedAtMs: number;
  expiresAtMs: number;
  nextActionAtMs: number;
  leaseUntilMs: number;
  lastError?: string;
  etag?: string;
}

export interface AcceptedTask {
  record: DurableTask;
  duplicate: boolean;
}

export interface PeerTaskSummary {
  taskId: string;
  contextId: string;
  createdAtMs: number;
  status: TaskState;
  statusTimestamp?: string;
}

export interface WorkerHealth {
  started: boolean;
  ready: boolean;
  running: boolean;
  healthy: boolean;
  stalled: boolean;
  startedAtMs?: number;
  lastProgressAtMs?: number;
  stalledMs?: number;
}

export interface PeerWorkersHealth {
  retry: WorkerHealth;
  task: WorkerHealth;
}

export interface PeerStore {
  initialize(): Promise<void>;
  registerBot(
    relayOid: string,
    bot: Omit<BotRecord,
      'relayOid' | 'createdAt' | 'updatedAt' | 'capabilityCard' | 'acceptPeerMessages' | 'receptionVersion'>,
    now: string,
    expectedPreviousRelayOid?: string,
    initialReception?: boolean,
  ): Promise<BotRecord>;
  getBot(botId: string): Promise<BotRecord | undefined>;
  setReception(
    relayOid: string,
    botId: string,
    enabled: boolean,
    automatic?: boolean,
  ): Promise<boolean>;
  setCapabilityCard(
    relayOid: string,
    botId: string,
    expectedVersion: number,
    card: CapabilityCard,
  ): Promise<CapabilityCard>;
  setParticipation(record: ParticipationRecord): Promise<void>;
  removeParticipation(botId: string, scopeId: string): Promise<void>;
  hasParticipation(botId: string, scopeId: string, notBefore?: string): Promise<boolean>;
  listParticipants(scopeId: string, notBefore?: string): Promise<string[]>;
  listParticipationsForBot(botId: string): Promise<ParticipationRecord[]>;
  getScopeMetadata(scopeId: string): Promise<ScopeMetadata | undefined>;
  setScopeMetadata(record: ScopeMetadata): Promise<ScopeMetadata>;
  acceptMessage(record: DurableMessage): Promise<AcceptedMessage>;
  listDueMessages(nowMs: number, limit: number): Promise<DurableMessage[]>;
  beginAttempt(
    candidate: DurableMessage,
    nowMs: number,
    leaseUntilMs: number,
  ): Promise<DurableMessage | undefined>;
  finishAttempt(
    messageKey: string,
    attemptNumber: number,
    update: {
      status: DeliveryStatus;
      completedAtMs: number;
      nextAttemptAtMs: number;
      deliveredAtMs?: number;
      error?: string;
    },
  ): Promise<void>;
  expireMessage(messageKey: string, nowMs: number): Promise<void>;
  getMessage(messageId: string): Promise<DurableMessage | undefined>;
  listAttempts(messageId: string): Promise<DeliveryAttempt[]>;
  acceptTask(record: DurableTask): Promise<AcceptedTask>;
  getTask(taskId: string): Promise<DurableTask | undefined>;
  listTasks(sourceRelayOid: string): Promise<DurableTask[]>;
  listTaskSummaries?(sourceRelayOid: string): Promise<PeerTaskSummary[]>;
  listDueTasks(nowMs: number, limit: number): Promise<DurableTask[]>;
  claimTask(
    candidate: DurableTask,
    nowMs: number,
    leaseUntilMs: number,
  ): Promise<DurableTask | undefined>;
  updateTask(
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
  ): Promise<boolean>;
}

export interface RelayDeliveryClient {
  send(
    homeRelayUrl: string,
    message: Message,
    routing: {
      senderBotId: string;
      senderOwnerOid?: string;
      targetBotId: string;
      scopeId: string;
      requestId?: string;
      attemptNumber?: number;
    },
  ): Promise<void>;
  startTask(
    homeRelayUrl: string,
    message: Message,
    routing: {
      senderBotId: string;
      senderOwnerOid?: string;
      targetBotId: string;
      scopeId: string;
      requestId: string;
      centralTaskId: string;
      attemptNumber: number;
    },
  ): Promise<Task>;
  getTask(homeRelayUrl: string, taskId: string): Promise<Task>;
  cancelTask(
    homeRelayUrl: string,
    taskId: string,
    routing: {
      senderBotId: string;
      targetBotId: string;
      scopeId: string;
      centralTaskId: string;
    },
  ): Promise<Task>;
}

export interface RelayDirectoryClient {
  getChannelMetadata?(homeRelayUrl: string, botId: string, scopeId: string): Promise<ChannelMetadata>;
  probeMembership(homeRelayUrl: string, botId: string, scopeId: string): Promise<boolean>;
  getDisplayMetadata(
    homeRelayUrl: string,
    botId: string,
    scopeId: string,
  ): Promise<{ botId: string; displayName: string; online?: boolean | null }>;
  getDisplayMetadataBatch(
    homeRelayUrl: string,
    botIds: string[],
    scopeId: string,
  ): Promise<Array<{ botId: string; online: boolean | null; status?: 'deprovisioned' }>>;
}
