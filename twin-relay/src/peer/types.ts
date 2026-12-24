// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { ListTasksResponse, Message, Task, TaskState } from '@a2a-js/sdk';
import type { PeerCapabilityCard, PeerDirectoryEntry } from '../../../protocol/peer.js';
export type { PeerCapabilityCard, PeerDirectoryEntry } from '../../../protocol/peer.js';
import type { PeerServiceKey } from './routing-store.js';

export interface PeerRouting {
  senderBotId: string;
  senderOwnerOid?: string;
  targetBotId: string;
  scopeId: string;
  requestId?: string;
  centralTaskId?: string;
}

export interface PeerCapabilityCardRecord extends Omit<PeerCapabilityCard, 'publishedAt'> {
  published: boolean;
  publishedAt?: string;
}

export interface PeerMembership {
  botId: string;
  scopeId: string;
  reportedAt: string;
  current: boolean;
  displayNameOverride?: string;
  channelMetadata?: {
    teamId: string; teamName: string | null; channelId: string;
    channelName: string | null; channelNameStatus: 'available' | 'default' | 'missing';
  };
}

export interface PeerInboxRecord extends PeerRouting {
  messageId: string;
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

export interface AcceptedPeerInbox {
  record: PeerInboxRecord;
  duplicate: boolean;
}

export interface PeerTaskRecord extends PeerRouting {
  taskId: string;
  centralTaskId?: string;
  contextId: string;
  submissionMessageId: string;
  payloadHash: string;
  inputMessageJson: string;
  inputText: string;
  taskJson: string;
  state: TaskState;
  revision: number;
  receivedAtMs: number;
  updatedAtMs: number;
  admissionAttemptedAtMs?: number;
  resultTeamsMessageId?: string;
}

export interface AcceptedPeerTask {
  record: PeerTaskRecord;
  duplicate: boolean;
}

export interface PeerTaskStore {
  initialize(): Promise<void>;
  rememberSourceService(taskId: string, serviceKey: PeerServiceKey): Promise<void>;
  getSourceService(taskId: string): Promise<PeerServiceKey | undefined>;
  accept(record: PeerTaskRecord): Promise<AcceptedPeerTask>;
  get(taskId: string, targetBotId?: string): Promise<PeerTaskRecord | undefined>;
  listForBot(targetBotId: string, recoveryAfterMs?: number): Promise<PeerTaskRecord[]>;
  update(
    taskId: string,
    expectedRevision: number,
    update: Partial<Pick<
      PeerTaskRecord,
      | 'taskJson'
      | 'state'
      | 'updatedAtMs'
      | 'admissionAttemptedAtMs'
    >>,
    targetBotId?: string,
  ): Promise<PeerTaskRecord | undefined>;
  setResultDisplay(taskId: string, teamsMessageId: string, targetBotId?: string): Promise<PeerTaskRecord | undefined>;
}

export interface PeerInboxStore {
  initialize(): Promise<void>;
  accept(record: PeerInboxRecord): Promise<AcceptedPeerInbox>;
  get(targetBotId: string, messageId: string): Promise<PeerInboxRecord | undefined>;
  listPending(targetBotId: string, receivedAfterMs?: number): Promise<PeerInboxRecord[]>;
  markEmitted(targetBotId: string, messageId: string, emittedAtMs: number): Promise<void>;
}

export interface PeerCentralClient {
  registerBot(input: {
    botId: string;
    homeRelayUrl: string;
    displayName: string;
    ownerOid?: string;
    iconUrl?: string;
    acceptPeerMessages?: boolean;
  }): Promise<void>;
  reportParticipation(botId: string, scopeId: string): Promise<void>;
  getReception(botId: string): Promise<boolean>;
  setReception(botId: string, enabled: boolean, automatic?: boolean): Promise<boolean>;
  listPeers(botId: string, scopeId: string, includePresence?: boolean): Promise<PeerDirectoryEntry[]>;
  listMemberships(botId: string): Promise<PeerMembership[]>;
  setScopeDisplayName(
    botId: string,
    scopeId: string,
    displayName: string,
  ): Promise<{ scopeId: string; displayName: string; updatedAt: string }>;
  getCapabilityCard(botId: string): Promise<PeerCapabilityCardRecord | undefined>;
  setCapabilityCard(
    botId: string,
    input: {
      expectedVersion: number;
      capabilities: string[];
      interests: string[];
      availability: PeerCapabilityCardRecord['availability'];
      published: boolean;
    },
  ): Promise<PeerCapabilityCardRecord>;
  migrateCapabilityCard(
    botId: string,
    card: PeerCapabilityCardRecord,
  ): Promise<{ capabilityCard: PeerCapabilityCardRecord; imported: boolean }>;
  sendMessage(message: Message, routing: PeerRouting): Promise<Message>;
  startTask(message: Message, routing: PeerRouting): Promise<Task>;
  getTask(taskId: string): Promise<Task>;
  listTasks(input: {
    contextId: string;
    pageSize?: number;
    pageToken?: string;
  }): Promise<ListTasksResponse>;
  cancelTask(
    taskId: string,
    routing: Pick<PeerRouting, 'senderBotId' | 'scopeId'>,
  ): Promise<Task>;
}

export interface RosterBot {
  botId: string;
  mri: string;
  displayName: string;
}

export interface FreshScopeRoster {
  botAppId: string;
  conversationId: string;
  bots: Map<string, RosterBot>;
}

export type FreshRosterReader = (
  botAppId: string,
  conversationId: string,
) => Promise<FreshScopeRoster>;

export type PeerTaskDisplay =
  | { kind: 'request'; senderName: string; requestId: string }
  | { kind: 'result'; senderName: string; taskId?: string };

export type PeerMentionPoster = (
  botAppId: string,
  conversationId: string,
  mentioned: RosterBot,
  text: string,
  taskDisplay?: PeerTaskDisplay,
) => Promise<string>;
