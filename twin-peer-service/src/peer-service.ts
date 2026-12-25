// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { randomUUID } from 'node:crypto';
import {
  Message as MessageCodec,
  Role,
  Task as TaskCodec,
  TaskState,
  type Message,
  type SendMessageRequest,
  type Task,
} from '@a2a-js/sdk';
import { HttpError } from './errors.js';
import {
  acknowledgementId,
  messageKey,
  payloadHash,
  stableKey,
} from './keys.js';
import { errorFields, peerLog } from './log.js';
import { membershipScopeId, parseChannelMetadata } from './channel-metadata.js';
import type {
  BotRecord,
  CapabilityCard,
  ChannelMetadata,
  ParticipationRecord,
  PublishedCapabilityCard,
  DurableMessage,
  DurableTask,
  RelayDeliveryClient,
  RelayDirectoryClient,
  PeerStore,
} from './types.js';

export const ROUTING_METADATA = {
  senderBotId: 'twin.peer.senderBotId',
  targetBotId: 'twin.peer.targetBotId',
  scopeId: 'twin.peer.scopeId',
  requestId: 'twin.peer.requestId',
  centralTaskId: 'twin.peer.centralTaskId',
} as const;
const MESSAGE_METADATA = {
  conversationId: 'twin.peer.conversationId',
  legacyHop: 'twin.peer.hop',
  replyTo: 'twin.peer.replyTo',
  teamsMessageId: 'twin.peer.teamsMessageId',
} as const;

function messageJsonForHash(message: Message): string {
  if (!message.metadata || !(MESSAGE_METADATA.teamsMessageId in message.metadata)) {
    return JSON.stringify(MessageCodec.toJSON(message));
  }
  const { [MESSAGE_METADATA.teamsMessageId]: _ignored, ...rest } = message.metadata;
  return JSON.stringify(MessageCodec.toJSON({
    ...message,
    metadata: Object.keys(rest).length > 0 ? rest : undefined,
  }));
}

export interface PeerServiceOptions {
  messageTtlMs: number;
  maxMessageChars: number;
  allowedRelayOrigins?: string[];
  relayOriginsByOid?: Record<string, string[]>;
  legacyRelayOids?: string[];
  allowInsecureRelayUrls?: boolean;
  onTaskAccepted?: () => void;
  now?: () => number;
}

export interface DisplayPeer {
  botId: string;
  displayName: string;
  online?: boolean | null;
  sameOwner?: boolean;
  homePortalUrl?: string;
  acceptPeerMessages: boolean;
  iconUrl?: string;
  capabilityCard?: PublishedCapabilityCard;
}

export class PeerService {
  private readonly now: () => number;
  private readonly memberCache = new Map<string, { expiresAt: number; members: Promise<Set<string>> }>();
  private readonly probeAfter = new Map<string, number>();
  private readonly metadataAfter = new Map<string, number>();

  constructor(
    private readonly store: PeerStore,
    private readonly options: PeerServiceOptions,
    private readonly directory?: RelayDirectoryClient & Partial<RelayDeliveryClient>,
  ) {
    this.now = options.now ?? Date.now;
  }

  private async members(scopeId: string): Promise<Set<string>> {
    scopeId = membershipScopeId(scopeId);
    let entry = this.memberCache.get(scopeId);
    if (!entry || entry.expiresAt <= this.now()) {
      entry = {
        expiresAt: this.now() + 600_000,
        members: this.store.listParticipants(scopeId).then((ids) => new Set(ids)),
      };
      this.memberCache.set(scopeId, entry);
    }
    try {
      const members = await entry.members;
      // A concurrent inbound write invalidates an older database snapshot.
      return this.memberCache.get(scopeId) === entry ? members : this.members(scopeId);
    } catch (error) {
      if (this.memberCache.get(scopeId) === entry) this.memberCache.delete(scopeId);
      throw error;
    }
  }

  async refreshMemberships(): Promise<void> {
    for (const [key, until] of this.probeAfter) {
      if (until <= this.now()) this.probeAfter.delete(key);
    }
    for (const scopeId of this.memberCache.keys()) {
      await this.members(scopeId);
    }
  }

  private async participates(botId: string, scopeId: string, probe = false): Promise<boolean> {
    scopeId = membershipScopeId(scopeId);
    if ((await this.members(scopeId)).has(botId)) return true;
    if (!probe || !this.directory) return false;
    const key = `${botId}\0${scopeId}`;
    if ((this.probeAfter.get(key) ?? 0) > this.now()) return false;
    this.probeAfter.set(key, this.now() + 600_000);
    const bot = await this.store.getBot(botId);
    if (!bot) return false;
    let belongs = false;
    try {
      belongs = await this.directory.probeMembership(bot.homeRelayUrl, botId, scopeId);
    } catch (error) {
      peerLog.warn('peer-membership', 'probe.failed', { botId, scopeId, ...errorFields(error) });
    }
    if (belongs) {
      await this.reportParticipation(bot.relayOid, { botId, scopeId });
      return true;
    }
    // A failed in-flight probe must not negate a genuine inbound update.
    return (await this.members(scopeId)).has(botId);
  }

  private async requireParticipation(botId: string, scopeId: string): Promise<void> {
    if (!await this.participates(botId, scopeId, true)) {
      throw new HttpError(403, 'You do not currently belong to this chat');
    }
  }

  async registerBot(
    relayOid: string,
    input: {
      botId: unknown;
      homeRelayUrl: unknown;
      displayName: unknown;
      ownerOid?: unknown;
      iconUrl?: unknown;
      acceptPeerMessages?: unknown;
    },
  ): Promise<BotRecord> {
    const botId = this.botIdentifier(input.botId, 'botId');
    const homeRelayUrl = this.relayUrl(input.homeRelayUrl);
    const relayOrigin = new URL(homeRelayUrl).origin;
    if (
      this.options.allowedRelayOrigins &&
      !this.options.allowedRelayOrigins.includes(relayOrigin)
    ) {
      throw new HttpError(403, 'home relay origin is not allowed');
    }
    const boundOrigins = this.options.relayOriginsByOid?.[relayOid.toLowerCase()];
    if (this.options.relayOriginsByOid && !boundOrigins?.includes(relayOrigin)) {
      throw new HttpError(403, 'home relay origin is not bound to the authenticated relay');
    }
    const displayName = this.displayName(input.displayName);
    const ownerOid = input.ownerOid === undefined
      ? undefined
      : this.botIdentifier(input.ownerOid, 'ownerOid');
    const iconUrl =
      input.iconUrl === undefined || input.iconUrl === null || input.iconUrl === ''
        ? undefined
        : this.httpsUrl(input.iconUrl, 'iconUrl');
    if (
      input.acceptPeerMessages !== undefined
      && typeof input.acceptPeerMessages !== 'boolean'
    ) {
      throw new HttpError(400, 'acceptPeerMessages must be a boolean');
    }
    const existing = await this.store.getBot(botId);
    if (
      existing
      && existing.relayOid === relayOid
      && existing.homeRelayUrl === homeRelayUrl
      && existing.displayName === displayName
      && existing.ownerOid === ownerOid
      && existing.iconUrl === iconUrl
      && ((existing.receptionVersion ?? 0) >= 1 || input.acceptPeerMessages === undefined)
    ) {
      return existing;
    }
    const expectedPreviousRelayOid = existing
      && existing.relayOid !== relayOid
      && existing.homeRelayUrl === homeRelayUrl
      && this.options.legacyRelayOids?.includes(existing.relayOid.toLowerCase())
      ? existing.relayOid
      : undefined;
    return this.store.registerBot(
      relayOid,
      {
        botId,
        homeRelayUrl,
        displayName,
        ...(ownerOid ? { ownerOid } : {}),
        ...(iconUrl ? { iconUrl } : {}),
      },
      new Date(this.now()).toISOString(),
      expectedPreviousRelayOid,
      input.acceptPeerMessages,
    );
  }

  async getReception(relayOid: string, botIdValue: unknown): Promise<boolean> {
    const bot = await this.assertOwned(relayOid, this.botIdentifier(botIdValue, 'botId'));
    return (bot.receptionVersion ?? 0) >= 1 && bot.acceptPeerMessages === true;
  }

  async setReception(
    relayOid: string,
    botIdValue: unknown,
    enabled: unknown,
    automatic: unknown = false,
  ): Promise<boolean> {
    const botId = this.botIdentifier(botIdValue, 'botId');
    await this.assertOwned(relayOid, botId);
    if (typeof enabled !== 'boolean') throw new HttpError(400, 'enabled must be a boolean');
    if (typeof automatic !== 'boolean' || (automatic && !enabled)) {
      throw new HttpError(400, 'automatic is valid only for enabling reception');
    }
    const saved = await this.store.setReception(relayOid, botId, enabled, automatic);
    peerLog.info('peer-reception', 'saved', { botId, relayOid, enabled: saved, automatic });
    return saved;
  }

  async getCapabilityCard(relayOid: string, botIdValue: unknown): Promise<CapabilityCard | undefined> {
    const botId = this.botIdentifier(botIdValue, 'botId');
    await this.assertOwned(relayOid, botId);
    return (await this.store.getBot(botId))?.capabilityCard;
  }

  async setCapabilityCard(
    relayOid: string,
    botIdValue: unknown,
    input: {
      expectedVersion: unknown;
      capabilities: unknown;
      interests: unknown;
      availability: unknown;
      published: unknown;
    },
  ): Promise<CapabilityCard> {
    const botId = this.botIdentifier(botIdValue, 'botId');
    await this.assertOwned(relayOid, botId);
    if (!Number.isInteger(input.expectedVersion) || Number(input.expectedVersion) < 0) {
      throw new HttpError(400, 'expectedVersion is invalid');
    }
    const current = (await this.store.getBot(botId))?.capabilityCard;
    const expectedVersion = Number(input.expectedVersion);
    if ((current?.version ?? 0) !== expectedVersion) {
      throw new HttpError(409, 'capability card version conflict');
    }
    const card = this.capabilityCardInput(input, current);
    const saved = await this.store.setCapabilityCard(relayOid, botId, expectedVersion, card);
    peerLog.info('capability-card', 'saved', {
      botId,
      relayOid,
      version: saved.version,
      published: saved.published,
      capabilityCount: saved.capabilities.length,
      interestCount: saved.interests.length,
    });
    return saved;
  }

  async migrateCapabilityCard(
    relayOid: string,
    botIdValue: unknown,
    value: unknown,
  ): Promise<{ capabilityCard: CapabilityCard; imported: boolean }> {
    const botId = this.botIdentifier(botIdValue, 'botId');
    await this.assertOwned(relayOid, botId);
    const candidate = this.migrationCapabilityCard(value);
    const current = (await this.store.getBot(botId))?.capabilityCard;
    if (current && current.version >= candidate.version) {
      return { capabilityCard: current, imported: false };
    }
    try {
      const capabilityCard = await this.store.setCapabilityCard(
        relayOid,
        botId,
        current?.version ?? 0,
        candidate,
      );
      peerLog.info('capability-card', 'migration-imported', {
        botId,
        relayOid,
        version: capabilityCard.version,
        published: capabilityCard.published,
      });
      return { capabilityCard, imported: true };
    } catch (error) {
      if (!(error instanceof HttpError) || error.status !== 409) throw error;
      const raced = (await this.store.getBot(botId))?.capabilityCard;
      if (!raced || raced.version < candidate.version) throw error;
      return { capabilityCard: raced, imported: false };
    }
  }

  async reportParticipation(
    relayOid: string,
    input: { botId: unknown; scopeId: unknown; active?: unknown },
  ): Promise<void> {
    const botId = this.botIdentifier(input.botId, 'botId');
    const scopeId = membershipScopeId(this.identifier(input.scopeId, 'scopeId'));
    await this.assertOwned(relayOid, botId);
    if (input.active === false) {
      await this.store.removeParticipation(botId, scopeId);
      this.memberCache.delete(scopeId);
      return;
    }
    if (input.active !== undefined && input.active !== true) {
      throw new HttpError(400, 'active must be a boolean');
    }
    await this.store.setParticipation({
      botId,
      scopeId,
      reportedAt: new Date(this.now()).toISOString(),
    });
    this.memberCache.delete(scopeId);
    this.probeAfter.delete(`${botId}\0${scopeId}`);
    if ((this.metadataAfter.get(scopeId) ?? 0) > this.now() + 600_000) this.metadataAfter.delete(scopeId);
    peerLog.info('peer-membership', 'participation.saved', { botId, scopeId });
    void this.refreshChannelMetadata(botId, scopeId);
  }

  private refreshChannelMetadata(botId: string, scopeId: string): Promise<void> {
    const directory = this.directory;
    if (!/^19:[A-Za-z0-9_-]+@thread\.tacv2$/.test(scopeId)
      || !directory?.getChannelMetadata || (this.metadataAfter.get(scopeId) ?? 0) > this.now()) {
      return Promise.resolve();
    }
    const readMetadata = directory.getChannelMetadata.bind(directory);
    this.metadataAfter.set(scopeId, this.now() + 600_000);
    return (async () => {
      const existing = await this.store.getScopeMetadata(scopeId);
      if (existing?.channelMetadataUpdatedAt
        && Date.parse(existing.channelMetadataUpdatedAt) + 600_000 > this.now()) return;
      const bot = await this.store.getBot(botId);
      if (!bot) throw new Error('Metadata source bot is unavailable');
      const channelMetadata = parseChannelMetadata(
        await readMetadata(bot.homeRelayUrl, botId, scopeId), scopeId,
      );
      const now = new Date(this.now()).toISOString();
      await this.store.setScopeMetadata({
        scopeId, channelMetadata, channelMetadataUpdatedAt: now, updatedAt: now, updatedByBotId: botId,
      });
    })().catch(error => {
      if (error && typeof error === 'object' && 'status' in error && (error as { status?: unknown }).status === 404) {
        this.metadataAfter.set(scopeId, this.now() + 6 * 3_600_000);
      }
      peerLog.warn('scope-metadata', 'refresh.failed', { botId, scopeId, ...errorFields(error) });
    });
  }

  async listPeers(
    relayOid: string,
    botIdValue: unknown,
    scopeIdValue: unknown,
    includePresence = false,
  ): Promise<DisplayPeer[]> {
    const botId = this.botIdentifier(botIdValue, 'botId');
    const scopeId = membershipScopeId(this.identifier(scopeIdValue, 'scopeId'));
    await this.assertOwned(relayOid, botId);
    await this.requireParticipation(botId, scopeId);
    this.refreshChannelMetadata(botId, scopeId);
    const peerIds = [...await this.members(scopeId)];
    const peers = await Promise.all(peerIds.map((id) => this.store.getBot(id)));
    const records = peers.filter((peer): peer is BotRecord => peer !== undefined);
    const source = records.find((peer) => peer.botId === botId);
    const presence = new Map<string, boolean | null>();
    const deprovisioned = new Set<string>();
    let presenceBatchRequests = 0;
    if (includePresence && this.directory) {
      const byRelay = new Map<string, string[]>();
      for (const peer of records) {
        const origin = new URL(peer.homeRelayUrl).origin;
        const ids = byRelay.get(origin) ?? [];
        ids.push(peer.botId);
        byRelay.set(origin, ids);
      }
      await Promise.all([...byRelay].map(async ([origin, ids]) => {
        // Relay wire limit: 100 IDs; chunks on a relay are read sequentially.
        for (let offset = 0; offset < ids.length; offset += 100) {
          const botIds = ids.slice(offset, offset + 100);
          try {
            presenceBatchRequests++;
            const entries = await this.directory!.getDisplayMetadataBatch(origin, botIds, scopeId);
            for (const entry of entries) {
              if (entry.status === 'deprovisioned') deprovisioned.add(entry.botId);
              else presence.set(entry.botId, entry.online);
            }
          } catch (error) {
            peerLog.warn('peer-directory', 'online.batch.read.failed', {
              homeRelayOrigin: origin, botCount: botIds.length, scopeId, ...errorFields(error),
            });
          }
        }
      }));
    }
    peerLog.info('peer-directory', 'read.completed', {
      scopeId, includePresence, peerCount: records.length, presenceBatchRequests,
      deprovisionedCount: deprovisioned.size,
    });
    if (deprovisioned.has(botId)) throw new HttpError(403, 'querying bot is deprovisioned');
    return records.filter(peer => !deprovisioned.has(peer.botId)).map(peer => {
      return {
        botId: peer.botId,
        displayName: peer.displayName,
        online: presence.get(peer.botId) ?? null,
        acceptPeerMessages:
          (peer.receptionVersion ?? 0) >= 1 && peer.acceptPeerMessages === true,
        ...(source?.ownerOid && source.ownerOid === peer.ownerOid
          ? { homePortalUrl: new URL(`/portal?tab=network&focus=${encodeURIComponent(peer.botId)}`, peer.homeRelayUrl).href }
          : {}),
        ...(source?.ownerOid && peer.ownerOid
          ? { sameOwner: source.ownerOid === peer.ownerOid }
          : {}),
        ...(peer.iconUrl ? { iconUrl: peer.iconUrl } : {}),
        ...(this.publishedCapabilityCard(peer.capabilityCard)
          ? { capabilityCard: this.publishedCapabilityCard(peer.capabilityCard)! }
          : {}),
      };
    }).sort((left, right) => left.botId.localeCompare(right.botId));
  }

  async listMemberships(
    relayOid: string,
    botIdValue: unknown,
  ): Promise<Array<ParticipationRecord & { current: boolean; displayNameOverride?: string; channelMetadata?: ChannelMetadata }>> {
    const botId = this.botIdentifier(botIdValue, 'botId');
    await this.assertOwned(relayOid, botId);
    const participations = await this.store.listParticipationsForBot(botId);
    void (async () => {
      for (const record of participations) await this.refreshChannelMetadata(botId, record.scopeId);
    })();
    const metadata = await Promise.all(
      participations.map((record) => this.store.getScopeMetadata(record.scopeId)),
    );
    return participations.map((record, index) => ({
      ...record,
      current: true,
      ...(metadata[index]?.channelMetadata ? { channelMetadata: metadata[index]!.channelMetadata } : {}),
      ...(metadata[index]?.displayNameOverride
        ? { displayNameOverride: metadata[index]!.displayNameOverride }
        : {}),
    }));
  }

  async setScopeDisplayName(
    relayOid: string,
    botIdValue: unknown,
    scopeIdValue: unknown,
    displayNameValue: unknown,
  ) {
    const botId = this.botIdentifier(botIdValue, 'botId');
    const scopeId = membershipScopeId(this.identifier(scopeIdValue, 'scopeId'));
    await this.assertOwned(relayOid, botId);
    await this.requireParticipation(botId, scopeId);
    if (typeof displayNameValue !== 'string') {
      throw new HttpError(400, 'displayName must be a string');
    }
    const displayNameOverride = displayNameValue.trim();
    if (!displayNameOverride || displayNameOverride.length > 80) {
      throw new HttpError(400, 'displayName must be 1 to 80 characters');
    }
    const metadata = await this.store.setScopeMetadata({
      scopeId,
      displayNameOverride,
      updatedAt: new Date(this.now()).toISOString(),
      updatedByBotId: botId,
    });
    peerLog.info('scope-metadata', 'display-name.saved', {
      scopeId,
      botId,
      relayOid,
      displayNameLength: displayNameOverride.length,
    });
    return metadata;
  }

  async acceptMessage(
    relayOid: string,
    request: SendMessageRequest,
  ): Promise<Message | Task> {
    if (request.configuration?.returnImmediately === true) {
      return this.acceptTask(relayOid, request);
    }
    return this.acceptImmediateMessage(relayOid, request);
  }

    async getTask(
      relayOid: string,
      taskIdValue: unknown,
      historyLength?: number,
    ): Promise<Task> {
      const taskId = this.identifier(taskIdValue, 'taskId', 256);
      const record = await this.store.getTask(taskId);
      if (!record) throw new HttpError(404, 'task not found');
      if (record.sourceRelayOid !== relayOid) {
        throw new HttpError(403, 'caller does not own task');
      }
      const task = TaskCodec.fromJSON(JSON.parse(record.taskJson));
      return this.limitTaskHistory(task, historyLength);
    }

    async listTasks(
      relayOid: string,
      input: {
        contextId?: string;
        status?: TaskState;
        pageSize?: number;
        pageToken?: string;
        historyLength?: number;
        includeArtifacts?: boolean;
        statusTimestampAfter?: string;
      },
    ): Promise<{ tasks: Task[]; nextPageToken: string; pageSize: number; totalSize: number }> {
      const limit = Math.min(Math.max(input.pageSize ?? 50, 1), 100);
      let afterCreatedAtMs: number | undefined;
      let afterTaskId: string | undefined;
      if (input.pageToken) {
        try {
          const cursor = JSON.parse(Buffer.from(input.pageToken, 'base64url').toString('utf8')) as {
            version?: unknown;
            createdAtMs?: unknown;
            taskId?: unknown;
            contextId?: unknown;
            status?: unknown;
            statusTimestampAfter?: unknown;
          };
          if (
            cursor.version !== 2 ||
            !Number.isFinite(cursor.createdAtMs) ||
            typeof cursor.taskId !== 'string' ||
            cursor.contextId !== (input.contextId ?? '') ||
            cursor.status !== (input.status ?? TaskState.TASK_STATE_UNSPECIFIED) ||
            cursor.statusTimestampAfter !== (input.statusTimestampAfter ?? '')
          ) {
            throw new Error('invalid cursor');
          }
          afterCreatedAtMs = Number(cursor.createdAtMs);
          afterTaskId = cursor.taskId;
        } catch {
          throw new HttpError(400, 'pageToken is invalid for this task query');
        }
      }
      let records = this.store.listTaskSummaries
        ? await this.store.listTaskSummaries(relayOid)
        : (await this.store.listTasks(relayOid)).map(record => {
            const task = TaskCodec.fromJSON(JSON.parse(record.taskJson));
            return {
              taskId: record.taskId, contextId: record.contextId,
              createdAtMs: record.createdAtMs,
              status: task.status?.state ?? TaskState.TASK_STATE_UNSPECIFIED,
              statusTimestamp: task.status?.timestamp,
            };
          });
      if (input.contextId) records = records.filter((record) => record.contextId === input.contextId);
      const filtered = records
        .filter(record =>
          (!input.status || record.status === input.status) &&
          (!input.statusTimestampAfter ||
            (record.statusTimestamp ?? '') >= input.statusTimestampAfter))
        .sort((left, right) =>
          right.createdAtMs - left.createdAtMs ||
          left.taskId.localeCompare(right.taskId));
      const remaining = afterCreatedAtMs === undefined
        ? filtered
        : filtered.filter(record =>
            record.createdAtMs < afterCreatedAtMs ||
            record.createdAtMs === afterCreatedAtMs &&
              record.taskId.localeCompare(afterTaskId!) > 0);
      const page = remaining.slice(0, limit);
      const tasks = await Promise.all(page
        .map(async summary => {
          const record = await this.store.getTask(summary.taskId);
          if (!record) throw new HttpError(404, 'listed task not found');
          if (record.sourceRelayOid !== relayOid) throw new HttpError(403, 'caller does not own task');
          const task = TaskCodec.fromJSON(JSON.parse(record.taskJson));
          const limited = this.limitTaskHistory(task, input.historyLength);
          return input.includeArtifacts === true ? limited : { ...limited, artifacts: [] };
        }));
      const last = page.at(-1);
      return {
        tasks,
        nextPageToken: remaining.length > page.length && last
          ? Buffer.from(JSON.stringify({
              version: 2,
              createdAtMs: last.createdAtMs,
              taskId: last.taskId,
              contextId: input.contextId ?? '',
              status: input.status ?? TaskState.TASK_STATE_UNSPECIFIED,
              statusTimestampAfter: input.statusTimestampAfter ?? '',
            })).toString('base64url')
          : '',
        pageSize: limit,
        totalSize: filtered.length,
      };
    }

    async cancelTask(
      relayOid: string,
      taskIdValue: unknown,
      metadata: Record<string, unknown> | undefined,
    ): Promise<Task> {
      const taskId = this.identifier(taskIdValue, 'taskId', 256);
      const record = await this.store.getTask(taskId);
      if (!record) throw new HttpError(404, 'task not found');
      if (record.sourceRelayOid !== relayOid) {
        throw new HttpError(403, 'caller does not own task');
      }
      const senderBotId = this.botIdentifier(
        metadata?.[ROUTING_METADATA.senderBotId],
        ROUTING_METADATA.senderBotId,
      );
      const scopeId = this.identifier(
        metadata?.[ROUTING_METADATA.scopeId],
        ROUTING_METADATA.scopeId,
      );
      if (record.senderBotId !== senderBotId || record.scopeId !== scopeId) {
        throw new HttpError(403, 'task is outside the requesting bot or scope');
      }
      const existing = TaskCodec.fromJSON(JSON.parse(record.taskJson));
      const state = existing.status?.state ?? TaskState.TASK_STATE_UNSPECIFIED;
      if ([
        TaskState.TASK_STATE_COMPLETED,
        TaskState.TASK_STATE_FAILED,
        TaskState.TASK_STATE_CANCELED,
        TaskState.TASK_STATE_REJECTED,
      ].includes(state)) {
        return existing;
      }
      if (!record.executionTaskId) {
        if (record.deliveryStatus === 'delivering') {
          throw new HttpError(409, 'task delivery is in progress; retry cancellation');
        }
        existing.status = {
          state: TaskState.TASK_STATE_CANCELED,
          timestamp: new Date(this.now()).toISOString(),
          message: this.taskStatusMessage(
            existing.id,
            existing.contextId,
            'Task canceled before destination execution.',
            'canceled',
          ),
        };
        const updated = await this.store.updateTask(record.key, record.revision, {
          taskJson: JSON.stringify(TaskCodec.toJSON(existing)),
          deliveryStatus: 'terminal',
          updatedAtMs: this.now(),
          nextActionAtMs: record.expiresAtMs + 1,
          leaseUntilMs: 0,
        });
        if (!updated) throw new HttpError(409, 'task changed concurrently; retry cancellation');
        peerLog.info('peer-task', 'task.cancel.confirmed', {
          taskId,
          requestId: record.requestId,
          correlationId: record.contextId,
          senderBotId,
          targetBotId: record.targetBotId,
          scopeId,
          cancellationMode: 'before-destination',
        });
        return existing;
      }
      const target = await this.store.getBot(record.targetBotId);
      if (!target) throw new HttpError(409, 'target bot is no longer registered');
      if (!this.directory?.cancelTask) {
        throw new HttpError(503, 'task cancellation delivery is unavailable');
      }
      const destination = await this.directory.cancelTask(
        target.homeRelayUrl,
        record.executionTaskId,
        {
          senderBotId: record.senderBotId,
          targetBotId: record.targetBotId,
          scopeId: record.scopeId,
          centralTaskId: record.taskId,
        },
      );
      const rewrite = (message: Message | undefined): Message | undefined =>
        message ? { ...message, taskId: record.taskId, contextId: record.contextId } : undefined;
      const mapped: Task = {
        ...destination,
        id: record.taskId,
        contextId: record.contextId,
        status: destination.status
          ? { ...destination.status, message: rewrite(destination.status.message) }
          : undefined,
        history: destination.history.map((message) => rewrite(message)!),
        metadata: {
          ...(destination.metadata ?? {}),
          'twin.peer.executionTaskId': destination.id,
          [ROUTING_METADATA.senderBotId]: record.senderBotId,
          [ROUTING_METADATA.targetBotId]: record.targetBotId,
          [ROUTING_METADATA.scopeId]: record.scopeId,
          [ROUTING_METADATA.requestId]: record.requestId,
        },
      };
      const terminal = [
        TaskState.TASK_STATE_COMPLETED,
        TaskState.TASK_STATE_FAILED,
        TaskState.TASK_STATE_CANCELED,
        TaskState.TASK_STATE_REJECTED,
      ].includes(mapped.status?.state ?? TaskState.TASK_STATE_UNSPECIFIED);
      const latest = await this.store.getTask(record.taskId);
      if (!latest) throw new HttpError(404, 'task not found');
      const latestTask = TaskCodec.fromJSON(JSON.parse(latest.taskJson));
      if ([
        TaskState.TASK_STATE_COMPLETED,
        TaskState.TASK_STATE_FAILED,
        TaskState.TASK_STATE_CANCELED,
        TaskState.TASK_STATE_REJECTED,
      ].includes(latestTask.status?.state ?? TaskState.TASK_STATE_UNSPECIFIED)) {
        return latestTask;
      }
      const updated = await this.store.updateTask(latest.key, latest.revision, {
        taskJson: JSON.stringify(TaskCodec.toJSON(mapped)),
        deliveryStatus: terminal ? 'terminal' : 'tracking',
        updatedAtMs: this.now(),
        nextActionAtMs: terminal ? latest.expiresAtMs + 1 : this.now(),
        leaseUntilMs: 0,
      });
      if (!updated) throw new HttpError(409, 'task changed concurrently; retry cancellation');
      peerLog.info('peer-task', terminal ? 'task.cancel.confirmed' : 'task.cancel.not-confirmed', {
        taskId,
        executionTaskId: record.executionTaskId,
        requestId: record.requestId,
        correlationId: record.contextId,
        senderBotId,
        targetBotId: record.targetBotId,
        scopeId,
        taskState: TaskState[mapped.status?.state ?? TaskState.TASK_STATE_UNSPECIFIED],
      });
      return mapped;
    }

    private async acceptTask(
      relayOid: string,
      request: SendMessageRequest,
    ): Promise<Task> {
      const startedAtMs = this.now();
      if (!request.message) throw new HttpError(400, 'message is required');
      const message = request.message;
      if (message.role !== Role.ROLE_USER) {
        throw new HttpError(400, 'incoming task message role must be ROLE_USER');
      }
      if (!message.messageId) throw new HttpError(400, 'messageId is required');
      if (message.taskId) throw new HttpError(400, 'new task message must not include taskId');
      if (
        message.parts.length === 0 ||
        message.parts.some((part) => part.content?.$case !== 'text') ||
        message.extensions.length > 0 ||
        message.referenceTaskIds.length > 0
      ) {
        throw new HttpError(400, 'phase two tasks accept text Messages without extensions only');
      }
      const metadata = request.metadata ?? {};
      if (!Object.keys(metadata).every((key) => Object.values(ROUTING_METADATA).includes(
        key as typeof ROUTING_METADATA[keyof typeof ROUTING_METADATA],
      ))) {
        throw new HttpError(400, 'request routing metadata is invalid');
      }
      const senderBotId = this.botIdentifier(
        metadata[ROUTING_METADATA.senderBotId],
        ROUTING_METADATA.senderBotId,
      );
      const targetBotId = this.botIdentifier(
        metadata[ROUTING_METADATA.targetBotId],
        ROUTING_METADATA.targetBotId,
      );
      const scopeId = this.identifier(
        metadata[ROUTING_METADATA.scopeId],
        ROUTING_METADATA.scopeId,
      );
      if (membershipScopeId(scopeId).endsWith('@thread.tacv2')) {
        throw new HttpError(400, 'Channel tracked Tasks are not supported; use an ordinary Bot mention');
      }
      const requestIdValue = metadata[ROUTING_METADATA.requestId];
      const requestId = requestIdValue === undefined
        ? message.messageId
        : this.identifier(requestIdValue, ROUTING_METADATA.requestId, 200);
      if (senderBotId === targetBotId) {
        throw new HttpError(400, 'source and target bot must differ');
      }
      await this.assertOwned(relayOid, senderBotId);
      const target = await this.store.getBot(targetBotId);
      if (!target) throw new HttpError(404, 'target bot is not registered');
      this.assertReception(target);
      const [senderParticipates, targetParticipates] = await Promise.all([
        this.participates(senderBotId, scopeId, true),
        this.participates(targetBotId, scopeId),
      ]);
      if (!senderParticipates || !targetParticipates) {
        throw new HttpError(403, 'You or the recipient do not currently belong to this chat');
      }
      const payloadJson = JSON.stringify(MessageCodec.toJSON(message));
      if (payloadJson.length > this.options.maxMessageChars) {
        throw new HttpError(
          413,
          `task message exceeds the ${this.options.maxMessageChars}-character limit (got ${payloadJson.length} characters)`,
        );
      }
      const contextId = message.contextId ||
        `peer-context-${stableKey(`${scopeId}\0${senderBotId}\0${targetBotId}`).slice(0, 48)}`;
      const taskId = `peer-task-${stableKey(
        `${message.messageId}\0${senderBotId}\0${targetBotId}\0${scopeId}`,
      ).slice(0, 48)}`;
      const nowMs = this.now();
      const task: Task = {
        id: taskId,
        contextId,
        status: {
          state: TaskState.TASK_STATE_SUBMITTED,
          message: this.taskStatusMessage(
            taskId,
            contextId,
            `Task ${taskId} accepted.`,
            'submitted',
          ),
          timestamp: new Date(nowMs).toISOString(),
        },
        artifacts: [],
        history: [{ ...message, contextId, taskId }],
        metadata: {
          [ROUTING_METADATA.senderBotId]: senderBotId,
          [ROUTING_METADATA.targetBotId]: targetBotId,
          [ROUTING_METADATA.scopeId]: scopeId,
          [ROUTING_METADATA.requestId]: requestId,
        },
      };
      const routingJson = JSON.stringify({ senderBotId, targetBotId, scopeId });
      const record: DurableTask = {
        key: messageKey(taskId),
        taskId,
        contextId,
        submissionMessageId: message.messageId,
        requestId,
        senderBotId,
        targetBotId,
        scopeId,
        sourceRelayOid: relayOid,
        payloadJson,
        payloadHash: payloadHash(payloadJson, routingJson),
        taskJson: JSON.stringify(TaskCodec.toJSON(task)),
        deliveryStatus: 'pending',
        attemptCount: 0,
        revision: 0,
        createdAtMs: nowMs,
        updatedAtMs: nowMs,
        expiresAtMs: nowMs + this.options.messageTtlMs,
        nextActionAtMs: nowMs,
        leaseUntilMs: 0,
      };
      const accepted = await this.store.acceptTask(record);
      if (!accepted.duplicate) this.options.onTaskAccepted?.();
      peerLog.info('peer-task', 'task.persisted', {
        taskId,
        messageId: message.messageId,
        requestId,
        correlationId: contextId,
        senderBotId,
        targetBotId,
        scopeId,
        duplicate: accepted.duplicate,
        taskState: accepted.record.deliveryStatus,
        latencyMs: this.now() - startedAtMs,
      });
      return TaskCodec.fromJSON(JSON.parse(accepted.record.taskJson));
    }

    private taskStatusMessage(
      taskId: string,
      contextId: string,
      text: string,
      suffix: string,
    ): Message {
      return {
        messageId: `${taskId}-${suffix}`,
        contextId,
        taskId,
        role: Role.ROLE_AGENT,
        parts: [{
          content: { $case: 'text', value: text },
          metadata: undefined,
          filename: '',
          mediaType: 'text/plain',
        }],
        metadata: undefined,
        extensions: [],
        referenceTaskIds: [],
      };
    }

    private limitTaskHistory(task: Task, historyLength?: number): Task {
      if (historyLength === undefined) return task;
      const length = Math.max(0, Math.floor(historyLength));
      return { ...task, history: length === 0 ? [] : task.history.slice(-length) };
    }
    private async acceptImmediateMessage(
      relayOid: string,
      request: SendMessageRequest,
    ): Promise<Message> {
      const startedAtMs = this.now();
      if (!request.message) throw new HttpError(400, 'message is required');
      const message = request.message;
      if (message.role !== Role.ROLE_USER) {
        throw new HttpError(400, 'incoming message role must be ROLE_USER');
      }
    if (!message.messageId) throw new HttpError(400, 'messageId is required');
    if (message.taskId) throw new HttpError(400, 'task-bound messages are not supported');
    if (message.parts.length === 0) {
      throw new HttpError(400, 'message must contain at least one part');
    }
    if (
      message.parts.some((part) => part.content?.$case !== 'text') ||
      message.extensions.length > 0 ||
      message.referenceTaskIds.length > 0
    ) {
      throw new HttpError(400, 'phase one accepts text Messages without extensions only');
    }
    if (!Object.keys(message.metadata ?? {}).every((key) =>
      Object.values(MESSAGE_METADATA).includes(
        key as typeof MESSAGE_METADATA[keyof typeof MESSAGE_METADATA],
      ))) {
      throw new HttpError(400, 'message metadata is invalid');
    }
    const replyTo = message.metadata?.[MESSAGE_METADATA.replyTo];
    if (replyTo !== undefined) {
      this.identifier(replyTo, MESSAGE_METADATA.replyTo);
    }
    const teamsMessageId = message.metadata?.[MESSAGE_METADATA.teamsMessageId];
    if (teamsMessageId !== undefined) {
      if (
        typeof teamsMessageId !== 'string'
        || !teamsMessageId
        || teamsMessageId.length > 512
        || /[\s\u0000-\u001f\u007f]/.test(teamsMessageId)
      ) {
        throw new HttpError(400, `${MESSAGE_METADATA.teamsMessageId} is invalid`);
      }
    }
    const metadata = request.metadata ?? {};
    if (!Object.keys(metadata).every((key) => Object.values(ROUTING_METADATA).includes(
      key as typeof ROUTING_METADATA[keyof typeof ROUTING_METADATA],
    ))) {
      throw new HttpError(400, 'request routing metadata is invalid');
    }
    const senderBotId = this.botIdentifier(
      metadata[ROUTING_METADATA.senderBotId],
      ROUTING_METADATA.senderBotId,
    );
    const targetBotId = this.botIdentifier(
      metadata[ROUTING_METADATA.targetBotId],
      ROUTING_METADATA.targetBotId,
    );
    const scopeId = this.identifier(
      metadata[ROUTING_METADATA.scopeId],
      ROUTING_METADATA.scopeId,
    );
    const conversationId = this.identifier(message.metadata?.[MESSAGE_METADATA.conversationId] ?? scopeId, 'conversationId');
    if (membershipScopeId(conversationId) !== membershipScopeId(scopeId)
      || membershipScopeId(scopeId).endsWith('@thread.tacv2')
        && !/^19:[A-Za-z0-9_-]+@thread\.tacv2;messageid=[0-9]+$/.test(conversationId)) {
      throw new HttpError(400, 'Peer delivery conversation must identify a thread within its channel');
    }
    const requestIdValue = metadata[ROUTING_METADATA.requestId];
    const requestId = requestIdValue === undefined
      ? message.messageId
      : this.identifier(requestIdValue, ROUTING_METADATA.requestId, 200);
    if (senderBotId === targetBotId) {
      peerLog.warn('peer-route', 'message.rejected', {
        messageId: message.messageId,
        requestId,
        correlationId: message.contextId || undefined,
        senderBotId,
        targetBotId,
        scopeId,
        decision: 'deny',
        reason: 'self-target',
        latencyMs: this.now() - startedAtMs,
      });
      throw new HttpError(400, 'source and target bot must differ');
    }
    try {
      await this.assertOwned(relayOid, senderBotId);
    } catch (error) {
      peerLog.warn('peer-route', 'message.rejected', {
        messageId: message.messageId,
        requestId,
        correlationId: message.contextId || undefined,
        senderBotId,
        targetBotId,
        scopeId,
        decision: 'deny',
        reason: 'sender-not-owned',
        latencyMs: this.now() - startedAtMs,
      });
      throw error;
    }
    const target = await this.store.getBot(targetBotId);
    if (!target) {
      peerLog.warn('peer-route', 'message.rejected', {
        messageId: message.messageId,
        requestId,
        correlationId: message.contextId || undefined,
        senderBotId,
        targetBotId,
        scopeId,
        decision: 'deny',
        reason: 'target-unregistered',
        latencyMs: this.now() - startedAtMs,
      });
      throw new HttpError(404, 'target bot is not registered');
    }
    this.assertReception(target);
    const [senderParticipates, targetParticipates] = await Promise.all([
      this.participates(senderBotId, scopeId, true),
      this.participates(targetBotId, scopeId),
    ]);
    peerLog.info('peer-route', 'eligibility.decided', {
      messageId: message.messageId,
      requestId,
      correlationId: message.contextId || undefined,
      sourceRelayOid: relayOid,
      senderBotId,
      targetBotId,
      scopeId,
      senderParticipates,
      targetParticipates,
      decision: senderParticipates && targetParticipates ? 'allow' : 'deny',
      latencyMs: this.now() - startedAtMs,
    });
    if (!senderParticipates || !targetParticipates) {
      throw new HttpError(403, 'You or the recipient do not currently belong to this chat');
    }

    const payloadJson = JSON.stringify(MessageCodec.toJSON(message));
    if (payloadJson.length > this.options.maxMessageChars) {
      throw new HttpError(
        413,
        `message exceeds the ${this.options.maxMessageChars}-character limit (got ${payloadJson.length} characters)`,
      );
    }
    const nowMs = this.now();
    const contextId = message.contextId || randomUUID();
    const routingJson = JSON.stringify({ senderBotId, targetBotId, scopeId });
    const record: DurableMessage = {
      key: messageKey(message.messageId),
      messageId: message.messageId,
      senderBotId,
      targetBotId,
      scopeId,
      requestId,
      contextId,
      acknowledgementId: acknowledgementId(message.messageId),
      payloadJson,
      payloadHash: payloadHash(messageJsonForHash(message), routingJson),
      status: 'pending',
      attemptCount: 0,
      acceptedAtMs: nowMs,
      expiresAtMs: nowMs + this.options.messageTtlMs,
      nextAttemptAtMs: nowMs,
      leaseUntilMs: 0,
    };
    const accepted = await this.store.acceptMessage(record);
    peerLog.info('peer-route', 'message.persisted', {
      messageId: accepted.record.messageId,
      requestId: accepted.record.requestId ?? accepted.record.messageId,
      correlationId: accepted.record.contextId,
      senderBotId,
      targetBotId,
      scopeId,
      duplicate: accepted.duplicate,
      deliveryState: accepted.record.status,
      latencyMs: this.now() - startedAtMs,
    });
    return {
      messageId: accepted.record.acknowledgementId,
      contextId: accepted.record.contextId,
      taskId: '',
      role: Role.ROLE_AGENT,
      parts: [
        {
          content: {
            $case: 'text',
            value: `Message ${message.messageId} accepted.`,
          },
          metadata: { 'twin.peer.targetDisplayName': target.displayName },
          filename: '',
          mediaType: 'text/plain',
        },
      ],
      metadata: undefined,
      extensions: [],
      referenceTaskIds: [],
    };
  }

  private assertReception(bot: BotRecord): void {
    if ((bot.receptionVersion ?? 0) >= 1 && bot.acceptPeerMessages === true) return;
    peerLog.info('peer-reception', 'rejected', { botId: bot.botId, reason: 'reception-disabled' });
    throw new HttpError(403, 'Recipient has disabled Peer messages');
  }

  private async assertOwned(relayOid: string, botId: string): Promise<BotRecord> {
    const bot = await this.store.getBot(botId);
    if (!bot) throw new HttpError(404, 'bot is not registered');
    if (bot.relayOid !== relayOid) {
      throw new HttpError(403, 'caller does not own bot');
    }
    return bot;
  }

  private identifier(value: unknown, name: string, max = 512): string {
    if (typeof value !== 'string') throw new HttpError(400, `${name} is required`);
    const result = value.trim();
    if (result.length === 0 || result.length > max || /[\u0000-\u001f]/.test(result)) {
      throw new HttpError(400, `${name} is invalid`);
    }
    return result;
  }

  private displayName(value: unknown): string {
    if (typeof value !== 'string') {
      throw new HttpError(400, 'displayName is required');
    }
    const result = value.trim();
    if (result.length === 0 || result.length > 120) {
      throw new HttpError(400, 'displayName is invalid');
    }
    return result;
  }

  private capabilityCardInput(
    input: {
      capabilities: unknown;
      interests: unknown;
      availability: unknown;
      published: unknown;
    },
    previous?: CapabilityCard,
  ): CapabilityCard {
    const card = input as Record<string, unknown>;
    const items = (field: 'capabilities' | 'interests'): string[] => {
      const list = card[field];
      if (!Array.isArray(list)) {
        throw new HttpError(400, `capabilityCard.${field} is invalid`);
      }
      const normalized = [...new Set(list.map((entry) =>
        this.identifier(entry, `capabilityCard.${field}`, 80)))];
      if (normalized.length > 8) {
        throw new HttpError(400, `capabilityCard.${field} is invalid`);
      }
      return normalized;
    };
    const capabilities = items('capabilities');
    const published = card.published === true;
    if (typeof card.published !== 'boolean') {
      throw new HttpError(400, 'capabilityCard.published is invalid');
    }
    if (published && capabilities.length === 0) {
      throw new HttpError(400, 'published capabilityCard requires a capability');
    }
    const interests = items('interests');
    const availability = String(card.availability ?? '');
    if (!['available', 'limited', 'unavailable'].includes(availability)) {
      throw new HttpError(400, 'capabilityCard.availability is invalid');
    }
    const now = new Date(this.now()).toISOString();
    return {
      capabilities,
      interests,
      availability: availability as CapabilityCard['availability'],
      published,
      version: (previous?.version ?? 0) + 1,
      updatedAt: now,
      ...(published
        ? { publishedAt: previous?.published ? previous.publishedAt ?? now : now }
        : {}),
    };
  }

  private migrationCapabilityCard(value: unknown): CapabilityCard {
    if (!value || typeof value !== 'object' || Array.isArray(value)) {
      throw new HttpError(400, 'capabilityCard is invalid');
    }
    const card = value as Record<string, unknown>;
    const base = this.capabilityCardInput({
      capabilities: card.capabilities,
      interests: card.interests,
      availability: card.availability,
      published: card.published,
    });
    if (!Number.isInteger(card.version) || Number(card.version) < 1) {
      throw new HttpError(400, 'capabilityCard.version is invalid');
    }
    const timestamp = (name: 'updatedAt' | 'publishedAt'): string => {
      const result = this.identifier(card[name], `capabilityCard.${name}`, 64);
      if (!Number.isFinite(Date.parse(result))) {
        throw new HttpError(400, `capabilityCard.${name} is invalid`);
      }
      return result;
    };
    if (base.published && card.publishedAt === undefined) {
      throw new HttpError(400, 'published capabilityCard requires publishedAt');
    }
    return {
      ...base,
      version: Number(card.version),
      updatedAt: timestamp('updatedAt'),
      ...(base.published ? { publishedAt: timestamp('publishedAt') } : {}),
    };
  }

  private publishedCapabilityCard(card?: CapabilityCard): PublishedCapabilityCard | undefined {
    if (!card?.published || !card.publishedAt) return undefined;
    return {
      capabilities: card.capabilities,
      interests: card.interests,
      availability: card.availability,
      version: card.version,
      updatedAt: card.updatedAt,
      publishedAt: card.publishedAt,
    };
  }

  private botIdentifier(value: unknown, name: string): string {
    const result = this.identifier(value, name);
    return /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(
      result,
    )
      ? result.toLowerCase()
      : result;
  }

  private relayUrl(value: unknown): string {
    const result = this.absoluteUrl(value, 'homeRelayUrl');
    if (
      result.protocol !== 'https:' &&
      !(this.options.allowInsecureRelayUrls && result.protocol === 'http:')
    ) {
      throw new HttpError(400, 'homeRelayUrl must use HTTPS');
    }
    return result.toString();
  }

  private httpsUrl(value: unknown, name: string): string {
    const result = this.absoluteUrl(value, name);
    if (result.protocol !== 'https:') {
      throw new HttpError(400, `${name} must use HTTPS`);
    }
    return result.toString();
  }

  private absoluteUrl(value: unknown, name: string): URL {
    if (typeof value !== 'string') throw new HttpError(400, `${name} is required`);
    try {
      const result = new URL(value);
      if (result.username || result.password) throw new Error('credentials forbidden');
      return result;
    } catch {
      throw new HttpError(400, `${name} must be an absolute URL without credentials`);
    }
  }
}
