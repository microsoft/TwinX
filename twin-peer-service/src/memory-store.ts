// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { HttpError } from './errors.js';
import { messageKey } from './keys.js';
import type {
  AcceptedMessage,
  AcceptedTask,
  BotRecord,
  DeliveryAttempt,
  DurableMessage,
  DurableTask,
  ParticipationRecord,
  PeerStore,
  ScopeMetadata,
} from './types.js';

function clone<T>(value: T): T {
  return structuredClone(value);
}

export interface PeerStoreState {
  bots: Map<string, BotRecord>;
  participations: Map<string, ParticipationRecord>;
  scopes: Map<string, ScopeMetadata>;
  messages: Map<string, DurableMessage>;
  attempts: Map<string, DeliveryAttempt[]>;
  tasks: Map<string, DurableTask>;
}

export class InMemoryPeerStore implements PeerStore {
  private bots = new Map<string, BotRecord>();
  private participations = new Map<string, ParticipationRecord>();
  private scopes = new Map<string, ScopeMetadata>();
  private messages = new Map<string, DurableMessage>();
  private attempts = new Map<string, DeliveryAttempt[]>();
  private tasks = new Map<string, DurableTask>();

  async initialize(): Promise<void> {}

  protected snapshot(): PeerStoreState {
    return clone({ bots: this.bots, participations: this.participations, scopes: this.scopes,
      messages: this.messages, attempts: this.attempts, tasks: this.tasks });
  }

  protected restore(state: PeerStoreState): void {
    const copy = clone(state);
    this.bots = copy.bots; this.participations = copy.participations; this.scopes = copy.scopes;
    this.messages = copy.messages; this.attempts = copy.attempts; this.tasks = copy.tasks;
  }

  protected checkpoint(): void {}

  async registerBot(
    relayOid: string,
    bot: Omit<BotRecord,
      'relayOid' | 'createdAt' | 'updatedAt' | 'capabilityCard' | 'acceptPeerMessages' | 'receptionVersion'>,
    now: string,
    expectedPreviousRelayOid?: string,
    initialReception?: boolean,
  ): Promise<BotRecord> {
    const existing = this.bots.get(bot.botId);
    if (
      existing
      && existing.relayOid !== relayOid
      && existing.relayOid !== expectedPreviousRelayOid
    ) {
      throw new HttpError(403, 'bot is owned by another relay');
    }
    const record: BotRecord = {
      ...bot,
      relayOid,
      acceptPeerMessages: (existing?.receptionVersion ?? 0) >= 1
        ? existing?.acceptPeerMessages === true
        : initialReception === true,
      ...((existing?.receptionVersion ?? 0) >= 1 || initialReception !== undefined
        ? { receptionVersion: existing?.receptionVersion ?? 1 }
        : {}),
      ...(existing?.capabilityCard ? { capabilityCard: existing.capabilityCard } : {}),
      createdAt: existing?.createdAt ?? now,
      updatedAt: now,
    };
    this.bots.set(bot.botId, record);
    this.checkpoint();
    return clone(record);
  }

  async getBot(botId: string): Promise<BotRecord | undefined> {
    const record = this.bots.get(botId);
    return record && clone(record);
  }

  async setReception(
    relayOid: string,
    botId: string,
    enabled: boolean,
    automatic = false,
  ): Promise<boolean> {
    const bot = this.bots.get(botId);
    if (!bot || bot.relayOid !== relayOid) throw new HttpError(403, 'bot is not owned by this relay');
    if (automatic && (bot.receptionVersion ?? 0) >= 2) return bot.acceptPeerMessages === true;
    bot.acceptPeerMessages = enabled;
    bot.receptionVersion = 2;
    this.checkpoint();
    return enabled;
  }

  async setCapabilityCard(
    relayOid: string,
    botId: string,
    expectedVersion: number,
    card: import('./types.js').CapabilityCard,
  ): Promise<import('./types.js').CapabilityCard> {
    const existing = this.bots.get(botId);
    if (!existing || existing.relayOid !== relayOid) {
      throw new HttpError(403, 'bot is not owned by this relay');
    }
    if ((existing.capabilityCard?.version ?? 0) !== expectedVersion) {
      throw new HttpError(409, 'capability card version conflict');
    }
    existing.capabilityCard = clone(card);
    existing.updatedAt = card.updatedAt;
    this.checkpoint();
    return clone(card);
  }

  async setParticipation(record: ParticipationRecord): Promise<void> {
    this.participations.set(this.participationKey(record.botId, record.scopeId), clone(record));
    this.checkpoint();
  }

  async removeParticipation(botId: string, scopeId: string): Promise<void> {
    this.participations.delete(this.participationKey(botId, scopeId));
    this.checkpoint();
  }

  async hasParticipation(botId: string, scopeId: string, notBefore?: string): Promise<boolean> {
    const record = this.participations.get(this.participationKey(botId, scopeId));
    return !!record && (!notBefore || record.reportedAt >= notBefore);
  }

  async listParticipants(scopeId: string, notBefore?: string): Promise<string[]> {
    return [...this.participations.values()]
      .filter((record) =>
        record.scopeId === scopeId && (!notBefore || record.reportedAt >= notBefore))
      .map((record) => record.botId);
  }

  async listParticipationsForBot(botId: string): Promise<ParticipationRecord[]> {
    return [...this.participations.values()]
      .filter((record) => record.botId === botId)
      .sort((left, right) => right.reportedAt.localeCompare(left.reportedAt))
      .map(clone);
  }

  async getScopeMetadata(scopeId: string): Promise<ScopeMetadata | undefined> {
    const record = this.scopes.get(scopeId);
    return record && clone(record);
  }

  async setScopeMetadata(record: ScopeMetadata): Promise<ScopeMetadata> {
    const merged = { ...this.scopes.get(record.scopeId), ...clone(record) };
    this.scopes.set(record.scopeId, merged);
    this.checkpoint();
    return clone(merged);
  }

  async acceptMessage(record: DurableMessage): Promise<AcceptedMessage> {
    const existing = this.messages.get(record.key);
    if (existing) {
      if (
        existing.messageId !== record.messageId ||
        existing.payloadHash !== record.payloadHash ||
        existing.senderBotId !== record.senderBotId ||
        existing.targetBotId !== record.targetBotId ||
        existing.scopeId !== record.scopeId
      ) {
        throw new HttpError(409, 'messageId was already used for different content');
      }
      return { record: clone(existing), duplicate: true };
    }
    this.messages.set(record.key, clone(record));
    this.checkpoint();
    return { record: clone(record), duplicate: false };
  }

  async listDueMessages(nowMs: number, limit: number): Promise<DurableMessage[]> {
    return [...this.messages.values()]
      .filter(
        (record) =>
          (record.status === 'pending' && record.nextAttemptAtMs <= nowMs) ||
          (record.status === 'delivering' && record.leaseUntilMs <= nowMs),
      )
      .sort((left, right) => left.nextAttemptAtMs - right.nextAttemptAtMs)
      .slice(0, limit)
      .map(clone);
  }

  async beginAttempt(
    candidate: DurableMessage,
    nowMs: number,
    leaseUntilMs: number,
  ): Promise<DurableMessage | undefined> {
    const current = this.messages.get(candidate.key);
    if (
      !current ||
      !(
        (current.status === 'pending' && current.nextAttemptAtMs <= nowMs) ||
        (current.status === 'delivering' && current.leaseUntilMs <= nowMs)
      )
    ) {
      return undefined;
    }
    if (current.status === 'delivering' && current.attemptCount > 0) {
      const abandoned = this.attempts
        .get(current.key)
        ?.find((item) => item.attemptNumber === current.attemptCount);
      if (abandoned?.outcome === 'started') {
        abandoned.completedAtMs = nowMs;
        abandoned.outcome = 'retry';
        abandoned.error = 'delivery lease expired';
      }
    }
    current.status = 'delivering';
    current.attemptCount += 1;
    current.leaseUntilMs = leaseUntilMs;
    const attempts = this.attempts.get(current.key) ?? [];
    attempts.push({
      messageKey: current.key,
      attemptNumber: current.attemptCount,
      startedAtMs: nowMs,
      outcome: 'started',
    });
    this.attempts.set(current.key, attempts);
    this.checkpoint();
    return clone(current);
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
    const record = this.messages.get(key);
    if (
      !record
      || record.attemptCount !== attemptNumber
      || record.status === 'delivered'
      || record.status === 'failed'
      || record.status === 'expired'
    ) {
      return;
    }
    Object.assign(record, {
      status: update.status,
      nextAttemptAtMs: update.nextAttemptAtMs,
      leaseUntilMs: 0,
      deliveredAtMs: update.deliveredAtMs,
      lastError: update.error,
    });
    const attempt = this.attempts
      .get(key)
      ?.find((item) => item.attemptNumber === attemptNumber);
    if (attempt) {
      attempt.completedAtMs = update.completedAtMs;
      attempt.outcome =
        update.status === 'delivered'
          ? 'delivered'
          : update.status === 'failed'
            ? 'failed'
            : update.status === 'expired'
              ? 'expired'
              : 'retry';
      attempt.error = update.error;
    }
    this.checkpoint();
  }

  async expireMessage(key: string, nowMs: number): Promise<void> {
    const record = this.messages.get(key);
    if (!record || record.status === 'delivered') return;
    record.status = 'expired';
    record.leaseUntilMs = 0;
    record.nextAttemptAtMs = nowMs;
    this.checkpoint();
  }

  async getMessage(id: string): Promise<DurableMessage | undefined> {
    const record = this.messages.get(messageKey(id));
    return record && clone(record);
  }

  async listAttempts(id: string): Promise<DeliveryAttempt[]> {
    return clone(this.attempts.get(messageKey(id)) ?? []);
  }

  async acceptTask(record: DurableTask): Promise<AcceptedTask> {
    const existing = this.tasks.get(record.key);
    if (existing) {
      if (
        existing.submissionMessageId !== record.submissionMessageId ||
        existing.payloadHash !== record.payloadHash ||
        existing.senderBotId !== record.senderBotId ||
        existing.targetBotId !== record.targetBotId ||
        existing.scopeId !== record.scopeId
      ) {
        throw new HttpError(409, 'task submission messageId was reused for different content');
      }
      return { record: clone(existing), duplicate: true };
    }
    this.tasks.set(record.key, clone(record));
    this.checkpoint();
    return { record: clone(record), duplicate: false };
  }

  async getTask(taskId: string): Promise<DurableTask | undefined> {
    const record = this.tasks.get(messageKey(taskId));
    return record && clone(record);
  }

  async listTasks(sourceRelayOid: string): Promise<DurableTask[]> {
    return [...this.tasks.values()]
      .filter((record) => record.sourceRelayOid === sourceRelayOid)
      .sort((left, right) => right.updatedAtMs - left.updatedAtMs)
      .map(clone);
  }

  async listDueTasks(nowMs: number, limit: number): Promise<DurableTask[]> {
    return [...this.tasks.values()]
      .filter((record) =>
        record.deliveryStatus !== 'failed' &&
        record.deliveryStatus !== 'terminal' &&
        record.nextActionAtMs <= nowMs &&
        record.leaseUntilMs <= nowMs)
      .sort((left, right) => left.nextActionAtMs - right.nextActionAtMs)
      .slice(0, limit)
      .map(clone);
  }

  async claimTask(
    candidate: DurableTask,
    nowMs: number,
    leaseUntilMs: number,
  ): Promise<DurableTask | undefined> {
    const current = this.tasks.get(candidate.key);
    if (
      !current ||
      current.revision !== candidate.revision ||
      (current.deliveryStatus !== 'pending' && current.deliveryStatus !== 'tracking') ||
      current.nextActionAtMs > nowMs ||
      current.leaseUntilMs > nowMs
    ) {
      return undefined;
    }
    current.revision += 1;
    current.attemptCount += 1;
    current.deliveryStatus = 'delivering';
    current.leaseUntilMs = leaseUntilMs;
    current.updatedAtMs = nowMs;
    this.checkpoint();
    return clone(current);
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
    const current = this.tasks.get(key);
    if (!current || current.revision !== claimedRevision) return false;
    Object.assign(current, update);
    current.revision += 1;
    this.checkpoint();
    return true;
  }

  private participationKey(botId: string, scopeId: string): string {
    return `${scopeId}\0${botId}`;
  }
}
