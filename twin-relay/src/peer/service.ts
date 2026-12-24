// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { createHash } from 'node:crypto';
import {
  Message as MessageCodec,
  Role,
  Task as TaskCodec,
  TaskState,
  type Message,
  type SendMessageRequest,
  type Task,
} from '@a2a-js/sdk';
import type { Socket } from 'socket.io';
import type { BotRecord, BotsRepo } from '../registry/bots-repo.js';
import type { BotPeerPolicy } from '../registry/backend.js';
import { matchesCreatorEntry } from '../registry/settings.js';
import { log } from '../shared/log.js';
import { messageStats } from '../shared/message-stats.js';
import {
  PEER_MESSAGE_METADATA,
  PEER_ROUTING_METADATA,
} from './client.js';
import { PeerInboxConflictError } from './inbox-store.js';
import type {
  FreshRosterReader,
  PeerCentralClient,
  PeerDirectoryEntry,
  PeerInboxRecord,
  PeerInboxStore,
  PeerMentionPoster,
  PeerRouting,
  PeerTaskRecord,
  PeerTaskStore,
  RosterBot,
} from './types.js';
import { PeerRouteNotConfiguredError, type PeerCentralRouter } from './routing.js';
import type { PeerServiceKey } from './routing-store.js';
import { PeerQualificationError } from './teams-scope.js';
import { PEER_CONVERSATION_ID, peerScopeId, peerDeliveryConversation, peerConversationAfterSend } from './addressing.js';
import type {
  PeerMessageEvent,
  PeerTaskCancelRequest,
  PeerTaskEvent,
  PeerTaskProbeRequest,
} from '../../../protocol/peer.js';
import type { ChannelMetadataResult } from '../relay/channel-metadata.js';
import { peerReadScope } from './read-scope.js';

const BOT_ID = /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i;
const MAX_TEXT_CHARS = 28_000;
const MAX_MESSAGE_JSON_CHARS = 64_000;
const MAX_RESULT_TEXT_CHARS = 64_000;
const MESSAGE_WINDOW_MS = 60 * 60_000;
const TASK_RESULT_DISPLAY_RETRY_WINDOW_MS = 15 * 60_000;
const PEER_MESSAGE_DELIVERY_WINDOW_MS = 15 * 60_000;

export class PeerRequestError extends Error {
  constructor(
    public readonly code: 'BAD_REQUEST' | 'FORBIDDEN' | 'NOT_FOUND' | 'CONFLICT' | 'RATE_LIMITED' | 'UNAVAILABLE',
    message: string,
  ) {
    super(message);
  }
}

export interface PeerOutboundTargetFailure {
  targetBotId: string;
  peerRequestId: string;
  code: string;
  message: string;
}

export interface PeerOutboundAcceptedTarget {
  targetBotId: string;
  peerRequestId: string;
  peerMessageId: string;
  contextId: string;
}

export interface PeerOutboundDeliveryOutcome {
  rateLimited: boolean;
  accepted: PeerOutboundAcceptedTarget[];
}

export class PeerOutboundDeliveryError extends Error {
  public readonly code: string;

  constructor(
    message: string,
    public readonly failures: PeerOutboundTargetFailure[],
    public readonly acceptedTargetIds: string[],
    public readonly acceptedTargets: PeerOutboundAcceptedTarget[] = [],
  ) {
    super(message);
    this.name = 'PeerOutboundDeliveryError';
    this.code = failures[0]?.code ?? 'SEND_FAILED';
  }
}

export interface PeerRelayServiceOptions {
  central: PeerCentralRouter;
  inbox: PeerInboxStore;
  tasks: PeerTaskStore;
  freshRoster: FreshRosterReader;
  assertReference: (botId: string, scopeId: string) => void;
  deliveryContext?: (botId: string, conversationId: string) => {
    serviceUrl: string; tenantId: string; kind: 'channel'; channelId: string;
  };
  readChannelMetadata?: (botId: string, scopeId: string) => Promise<ChannelMetadataResult>;
  postMention: PeerMentionPoster;
  postNotice: (botId: string, conversationId: string, text: string) => Promise<string>;
  homeRelayUrl: string;
  getBot: (botAppId: string) => BotRecord | undefined;
  isDeprovisionedBot?: (botAppId: string) => boolean;
  readBotPolicy: (botAppId: string) => Promise<BotPeerPolicy | null>;
  readNetworkUsers: () => Promise<readonly string[]>;
  getSocket: (botAppId: string) => Pick<Socket, 'id' | 'connected' | 'emit'> | undefined;
  readMessagesEnabled?: () => Promise<boolean>;
  readTeamsMessageIdEnabled?: () => Promise<boolean>;
  readMessageRateLimit: () => Promise<{ enabled: boolean; perHour: number }>;
  now?: () => number;
}

export interface PeerReceptionEligibilityResult {
  enabled: number;
  failed: number;
}

/**
 * Apply Network eligibility once per locally-owned bot. Peer is authoritative,
 * so its durable write completes before Relay records the one-time bookkeeping.
 */
export async function enableEligibleBotReception(
  repo: BotsRepo,
  networkUsers: readonly string[],
  enable: (botAppId: string) => Promise<boolean>,
): Promise<PeerReceptionEligibilityResult> {
  await repo.reload();
  let enabled = 0;
  let failed = 0;
  for (const bot of repo.listAll()) {
    if (
      bot.peerReceptionEligibilityApplied
      || !networkUsers.some((entry) => matchesCreatorEntry(entry, bot.ownerUpn, bot.ownerOid))
    ) continue;
    try {
      const centralEnabled = await enable(bot.botAppId);
      await repo.applyPeerReceptionEligibility(bot.botAppId, centralEnabled, bot.revision);
      if (centralEnabled) enabled += 1;
      log.info('[peer] Network eligibility enabled reception', {
        event: 'peer.reception.eligibility.succeeded',
        botAppId: bot.botAppId,
        ownerOid: bot.ownerOid,
      });
    } catch (err) {
      failed += 1;
      log.warn('[peer] Network eligibility reception sync failed', {
        event: 'peer.reception.eligibility.failed',
        botAppId: bot.botAppId,
        ownerOid: bot.ownerOid,
        ...errorLogFields(err),
      });
    }
  }
  return { enabled, failed };
}

export function createPeerReceptionEligibilitySync(
  repo: BotsRepo,
  networkUsers: () => readonly string[],
  enable: (botAppId: string) => Promise<boolean>,
): () => Promise<PeerReceptionEligibilityResult> {
  type Waiter = {
    promise: Promise<PeerReceptionEligibilityResult>;
    resolve: (result: PeerReceptionEligibilityResult) => void;
    reject: (error: unknown) => void;
  };
  let active: Promise<PeerReceptionEligibilityResult> | undefined;
  let queued: Waiter | undefined;
  const start = (): Promise<PeerReceptionEligibilityResult> => {
    const operation = enableEligibleBotReception(repo, networkUsers(), enable);
    active = operation;
    void operation.then(
      () => advance(operation),
      () => advance(operation),
    );
    return operation;
  };
  const advance = (completed: Promise<PeerReceptionEligibilityResult>): void => {
    if (active !== completed) return;
    active = undefined;
    const next = queued;
    queued = undefined;
    if (next) void start().then(next.resolve, next.reject);
  };
  return () => {
    if (!active) return start();
    if (!queued) {
      let resolve!: Waiter['resolve'];
      let reject!: Waiter['reject'];
      const promise = new Promise<PeerReceptionEligibilityResult>((res, rej) => {
        resolve = res;
        reject = rej;
      });
      queued = { promise, resolve, reject };
    }
    return queued.promise;
  };
}

function stableId(prefix: string, ...parts: string[]): string {
  return `${prefix}-${createHash('sha256').update(parts.join('\0')).digest('hex')}`;
}

function payloadHash(messageJson: string, routing: PeerRouting): string {
  return createHash('sha256')
    .update(messageJson)
    .update('\0')
    .update(JSON.stringify({
      senderBotId: routing.senderBotId,
      targetBotId: routing.targetBotId,
      scopeId: routing.scopeId,
    }))
    .digest('hex');
}

function validTeamsMessageId(value: unknown): string | undefined {
  if (typeof value !== 'string' || !value || value.length > 512 || /[\s\u0000-\u001f\u007f]/.test(value)) {
    return undefined;
  }
  return value;
}

function teamsMessageIdIdentifier(value: unknown): string {
  const valid = validTeamsMessageId(value);
  if (!valid) {
    throw new PeerRequestError('BAD_REQUEST', `${PEER_MESSAGE_METADATA.teamsMessageId} is invalid`);
  }
  return valid;
}

function messageJsonForHash(message: Message): string {
  if (!message.metadata || !(PEER_MESSAGE_METADATA.teamsMessageId in message.metadata)) {
    return JSON.stringify(MessageCodec.toJSON(message));
  }
  const { [PEER_MESSAGE_METADATA.teamsMessageId]: _ignored, ...rest } = message.metadata;
  return JSON.stringify(MessageCodec.toJSON({
    ...message,
    metadata: Object.keys(rest).length > 0 ? rest : undefined,
  }));
}

function identifier(value: unknown, name: string, max = 512): string {
  if (typeof value !== 'string') throw new PeerRequestError('BAD_REQUEST', `${name} is required`);
  const result = value.trim();
  if (!result || result.length > max || /[\u0000-\u001f\u007f]/.test(result)) {
    throw new PeerRequestError('BAD_REQUEST', `${name} is invalid`);
  }
  return result;
}

function botId(value: unknown, name: string): string {
  const result = identifier(value, name, 64);
  if (!BOT_ID.test(result)) throw new PeerRequestError('BAD_REQUEST', `${name} is invalid`);
  return result.toLowerCase();
}

function modelText(value: unknown): string {
  return contentText(value, MAX_TEXT_CHARS);
}

function taskResultText(value: unknown): string {
  return contentText(value, MAX_RESULT_TEXT_CHARS);
}

function contentText(value: unknown, max: number): string {
  if (typeof value !== 'string') {
    throw new PeerRequestError('BAD_REQUEST', 'text is required');
  }
  const result = value.trim();
  if (
    !result ||
    /[\u0000-\u0008\u000b\u000c\u000e-\u001f\u007f]/.test(result)
  ) {
    throw new PeerRequestError('BAD_REQUEST', 'text is invalid');
  }
  if (result.length > max) {
    throw new PeerRequestError(
      'BAD_REQUEST',
      `text exceeds the ${max}-character limit (got ${result.length} characters)`,
    );
  }
  return result;
}

function requestId(value: unknown): string {
  return identifier(value, 'requestId', 200);
}

function routingFromRequest(request: SendMessageRequest): PeerRouting {
  const metadata = request.metadata ?? {};
  const requestIdValue = metadata[PEER_ROUTING_METADATA.requestId];
  const centralTaskIdValue = metadata[PEER_ROUTING_METADATA.centralTaskId];
  const senderOwnerOid = metadata[PEER_ROUTING_METADATA.senderOwnerOid];
  return {
    ...(senderOwnerOid === undefined ? {} : {
      senderOwnerOid: botId(senderOwnerOid, 'senderOwnerOid'),
    }),
    senderBotId: botId(
      metadata[PEER_ROUTING_METADATA.senderBotId],
      PEER_ROUTING_METADATA.senderBotId,
    ),
    targetBotId: botId(
      metadata[PEER_ROUTING_METADATA.targetBotId],
      PEER_ROUTING_METADATA.targetBotId,
    ),
    scopeId: identifier(
      metadata[PEER_ROUTING_METADATA.scopeId],
      PEER_ROUTING_METADATA.scopeId,
    ),
    ...(requestIdValue === undefined
      ? {}
      : { requestId: identifier(requestIdValue, PEER_ROUTING_METADATA.requestId, 200) }),
    ...(centralTaskIdValue === undefined
      ? {}
      : {
          centralTaskId: identifier(
            centralTaskIdValue,
            PEER_ROUTING_METADATA.centralTaskId,
            256,
          ),
        }),
  };
}

function errorLogFields(error: unknown): Record<string, unknown> {
  return error instanceof Error
    ? {
        errorClass: error.name,
        errorMessage: error.message,
        ...(error.stack ? { errorStack: error.stack.slice(0, 8_192) } : {}),
      }
    : { errorClass: 'UnknownError', errorMessage: String(error) };
}

function textFromMessage(message: Message): string {
  if (message.parts.length === 0) {
    throw new PeerRequestError('BAD_REQUEST', 'message must contain a text part');
  }
  const texts = message.parts.map((part) => {
    if (part.content?.$case !== 'text') {
      throw new PeerRequestError('BAD_REQUEST', 'phase one accepts text parts only');
    }
    return part.content.value;
  });
  return modelText(texts.join('\n'));
}

function assertRosterBots(
  roster: Awaited<ReturnType<FreshRosterReader>>,
  expected: string[],
): RosterBot[] {
  return expected.map((id) => {
    const entry = roster.bots.get(id);
    if (!entry || entry.mri.toLowerCase() !== `28:${id}`) {
      throw new PeerRequestError(
        'FORBIDDEN',
        `fresh Teams roster does not qualify bot ${id}`,
      );
    }
    return entry;
  });
}

function createMessage(input: {
  messageId: string;
  contextId: string;
  text: string;
  replyTo?: string;
  teamsMessageId?: string;
}): Message {
  const metadata: Record<string, unknown> = {
    ...(input.replyTo ? { [PEER_MESSAGE_METADATA.replyTo]: input.replyTo } : {}),
    ...(input.teamsMessageId ? { [PEER_MESSAGE_METADATA.teamsMessageId]: input.teamsMessageId } : {}),
  };
  return {
    messageId: input.messageId,
    contextId: input.contextId,
    taskId: '',
    role: Role.ROLE_USER,
    parts: [{
      content: { $case: 'text', value: input.text },
      metadata: undefined,
      filename: '',
      mediaType: 'text/plain',
    }],
    metadata: Object.keys(metadata).length > 0 ? metadata : undefined,
    extensions: [],
    referenceTaskIds: [],
  };
}

function acknowledgement(message: Message): Message {
  return {
    messageId: stableId('peer-ack', message.messageId),
    contextId: message.contextId || stableId('peer-context', message.messageId),
    taskId: '',
    role: Role.ROLE_AGENT,
    parts: [{
      content: {
        $case: 'text',
        value: `Message ${message.messageId} accepted by the destination relay inbox.`,
      },
      metadata: undefined,
      filename: '',
      mediaType: 'text/plain',
    }],
    metadata: undefined,
    extensions: [],
    referenceTaskIds: [],
  };
}

export class PeerRelayService {
  private readonly now: () => number;
  private readonly deliveryInFlight = new Set<string>();
  private readonly deliveryRetryTimers = new Map<string, NodeJS.Timeout>();
  private readonly taskRetryTimers = new Map<string, NodeJS.Timeout>();
  private readonly taskResultDisplayInFlight = new Map<string, Promise<void>>();
  private readonly taskAdmissionInFlight = new Map<string, Promise<void>>();
  private readonly observationInFlight = new Map<string, Promise<void>>();
  private readonly sourceTaskServices = new Map<string, PeerServiceKey>();
  // ponytail: process-local quota resets on restart; share state only if cross-worker limits become necessary.
  private readonly messageWindows = new Map<string, {
    messages: Array<{ id: string; at: number }>;
    noticeAt?: number;
  }>();

  constructor(private readonly options: PeerRelayServiceOptions) {
    this.now = options.now ?? Date.now;
    log.info('[peer] service initialized', {
      event: 'peer.service.initialized',
      buildSha: process.env.BUILD_SHA ?? process.env.WEBSITE_COMMIT_SHA ?? 'unknown',
    });
  }

  private async assertTrafficAllowed(
    botAppId: string,
    direction: 'send' | 'receive' | 'both',
    context: Record<string, unknown>,
  ): Promise<void> {
    let bot: BotPeerPolicy | null;
    try {
      bot = await this.options.readBotPolicy(botAppId);
    } catch (error) {
      log.error('[peer] bot policy unavailable', {
        ...context, event: 'peer.admin-policy.unavailable', botAppId, direction,
        ...errorLogFields(error),
      });
      throw new PeerRequestError('UNAVAILABLE', 'Peer policy is temporarily unavailable');
    }
    if (!bot || bot.status === 'deprovisioned') {
      throw new PeerRequestError('FORBIDDEN', 'bot is not registered on this relay');
    }
    for (const checked of ['send', 'receive'] as const) {
      if (direction !== 'both' && direction !== checked) continue;
      const enabled = checked === 'send' ? bot.adminPeerSendEnabled : bot.adminPeerReceiveEnabled;
      if (enabled !== false) continue;
      log.info('[peer] traffic blocked', {
        ...context, event: 'peer.admin-policy.blocked', botAppId, direction: checked,
        decision: 'block',
      });
      // Do not expose admin-only settings to owners or remote callers.
      throw new PeerRequestError('FORBIDDEN', 'Peer traffic is not permitted');
    }
    if (direction !== 'send' && !await this.ownerCanReceive(bot, context)) {
      throw new PeerRequestError('FORBIDDEN', 'Peer reception is not permitted');
    }
    if (await (this.options.readMessagesEnabled?.() ?? Promise.resolve(false))) return;
    log.info('[peer] traffic blocked', {
      ...context, event: 'peer.global-policy.blocked', botAppId, direction, decision: 'block',
    });
    throw new PeerRequestError('UNAVAILABLE', 'Twin Peer message delivery is disabled');
  }

  private async ownerCanReceive(
    bot: Pick<BotPeerPolicy, 'botAppId' | 'ownerOid' | 'ownerUpn'>,
    context: Record<string, unknown>,
  ): Promise<boolean> {
    let users: readonly string[];
    try {
      users = await this.options.readNetworkUsers();
    } catch (error) {
      log.error('[peer] reception allowlist unavailable', {
        ...context, event: 'peer.reception.allowlist.unavailable', botAppId: bot.botAppId,
        ...errorLogFields(error),
      });
      throw new PeerRequestError('UNAVAILABLE', 'Peer reception policy is temporarily unavailable');
    }
    if (users.some(entry => matchesCreatorEntry(entry, bot.ownerUpn, bot.ownerOid))) return true;
    log.info('[peer] reception blocked by allowlist', {
      ...context, event: 'peer.reception.allowlist.blocked', botAppId: bot.botAppId,
      ownerOid: bot.ownerOid, direction: 'receive', decision: 'block',
    });
    return false;
  }

  // TODO(ponytail): Bot exit/uninstall handling is deferred; wire active:false reports later.
  // Participation can outlive installation. Removal events must not renew positive evidence.
  async observeAuthenticatedInbound(bot: BotRecord, conversationId: string): Promise<void> {
    const scopeId = peerScopeId(identifier(conversationId, 'conversationId'));
    const sourceBotId = botId(bot.botAppId, 'botAppId');
    const key = `${sourceBotId}\0${scopeId}`;
    const existing = this.observationInFlight.get(key);
    if (existing) return existing;
    const operation = (async () => {
      const resolved = await this.options.central.forScope(scopeId);
      const central = resolved.central;
      this.options.assertReference(sourceBotId, conversationId);
      await this.registerBotMetadata(bot, central);
      await central.reportParticipation(sourceBotId, scopeId);
      log.info('[peer] participation reported', {
        botAppId: sourceBotId,
        conversationId: scopeId,
      });
    })();
    this.observationInFlight.set(key, operation);
    try {
      await operation;
    } finally {
      if (this.observationInFlight.get(key) === operation) {
        this.observationInFlight.delete(key);
      }
    }
  }

  async syncBotMetadata(botAppIdValue: string, serviceKey?: PeerServiceKey): Promise<void> {
    const botAppId = botId(botAppIdValue, 'botAppId');
    const bot = this.options.getBot(botAppId);
    if (!bot) throw new PeerRequestError('FORBIDDEN', 'bot is not registered on this relay');
    const central = (await this.options.central.forManagement(serviceKey)).central;
    await this.registerBotMetadata(bot, central);
    log.info('[peer] bot metadata synchronized', {
      event: 'peer.bot-metadata.sync.succeeded',
      botAppId,
    });
  }

  async getReception(botAppIdValue: string, serviceKey?: PeerServiceKey): Promise<boolean> {
    const botAppId = botId(botAppIdValue, 'botAppId');
    const bot = this.options.getBot(botAppId);
    if (!bot) throw new PeerRequestError('FORBIDDEN', 'bot is not registered on this relay');
    if (!await this.ownerCanReceive(bot, { operation: 'get-reception' })) return false;
    const central = (await this.options.central.forManagement(serviceKey)).central;
    await this.registerBotMetadata(bot, central);
    return central.getReception(botAppId);
  }

  async setReception(
    botAppIdValue: string,
    enabled: boolean,
    serviceKey?: PeerServiceKey,
    automatic = false,
  ): Promise<boolean> {
    const botAppId = botId(botAppIdValue, 'botAppId');
    const bot = this.options.getBot(botAppId);
    if (!bot) throw new PeerRequestError('FORBIDDEN', 'bot is not registered on this relay');
    const central = (await this.options.central.forManagement(serviceKey)).central;
    await this.registerBotMetadata(bot, central);
    return central.setReception(botAppId, enabled, automatic);
  }

  async getCapabilityCard(botAppIdValue: string, serviceKey?: PeerServiceKey) {
    const botAppId = botId(botAppIdValue, 'botAppId');
    const bot = this.options.getBot(botAppId);
    if (!bot) throw new PeerRequestError('FORBIDDEN', 'bot is not registered on this relay');
    const central = (await this.options.central.forManagement(serviceKey)).central;
    await this.registerBotMetadata(bot, central);
    return central.getCapabilityCard(botAppId);
  }

  async setCapabilityCard(
    botAppIdValue: string,
    input: Parameters<PeerCentralClient['setCapabilityCard']>[1],
    serviceKey?: PeerServiceKey,
  ) {
    const botAppId = botId(botAppIdValue, 'botAppId');
    const bot = this.options.getBot(botAppId);
    if (!bot) throw new PeerRequestError('FORBIDDEN', 'bot is not registered on this relay');
    const central = (await this.options.central.forManagement(serviceKey)).central;
    await this.registerBotMetadata(bot, central);
    return central.setCapabilityCard(botAppId, input);
  }

  async migrateCapabilityCard(
    botAppIdValue: string,
    card: Parameters<PeerCentralClient['migrateCapabilityCard']>[1],
  ) {
    const botAppId = botId(botAppIdValue, 'botAppId');
    const bot = this.options.getBot(botAppId);
    if (!bot) throw new PeerRequestError('FORBIDDEN', 'bot is not registered on this relay');
    const central = (await this.options.central.forManagement()).central;
    await this.registerBotMetadata(bot, central);
    return central.migrateCapabilityCard(botAppId, card);
  }

  async listMemberships(botAppIdValue: string, serviceKey?: PeerServiceKey) {
    const botAppId = botId(botAppIdValue, 'botAppId');
    const bot = this.options.getBot(botAppId);
    if (!bot) {
      throw new PeerRequestError('FORBIDDEN', 'bot is not registered on this relay');
    }
    const central = (await this.options.central.forManagement(serviceKey)).central;
    await this.registerBotMetadata(bot, central);
    return central.listMemberships(botAppId);
  }

  async setScopeDisplayName(
    botAppIdValue: string,
    conversationIdValue: unknown,
    displayName: string,
    serviceKey?: PeerServiceKey,
  ) {
    const botAppId = botId(botAppIdValue, 'botAppId');
    const scopeId = peerScopeId(identifier(conversationIdValue, 'conversationId'));
    const bot = this.options.getBot(botAppId);
    if (!bot) {
      throw new PeerRequestError('FORBIDDEN', 'bot is not registered on this relay');
    }
    // Peer owns membership authorization, including any on-demand probe.
    const resolved = serviceKey
      ? await this.options.central.forManagement(serviceKey)
      : await this.options.central.forScope(scopeId);
    const central = resolved.central;
    await this.registerBotMetadata(bot, central);
    return central.setScopeDisplayName(botAppId, scopeId, displayName);
  }

  async listPeers(
    sourceBotIdValue: string,
    conversationIdValue: unknown,
    serviceKey?: PeerServiceKey,
    includePresence = false,
  ): Promise<PeerDirectoryEntry[]> {
    const sourceBotId = botId(sourceBotIdValue, 'sourceBotId');
    const scopeId = peerScopeId(identifier(conversationIdValue, 'conversationId'));
    const central = (serviceKey
      ? await this.options.central.forManagement(serviceKey)
      : await this.options.central.forScope(scopeId)).central;
    const bot = this.options.getBot(sourceBotId);
    if (!bot) throw new PeerRequestError('FORBIDDEN', 'bot is not registered on this relay');
    await this.registerBotMetadata(bot, central);
    await this.observationInFlight.get(`${sourceBotId}\0${scopeId}`);
    const peers = await central.listPeers(sourceBotId, scopeId, includePresence);
    return peers.filter((peer) => peer.botId !== sourceBotId && BOT_ID.test(peer.botId));
  }

  private async registerBotMetadata(bot: BotRecord, central: PeerCentralClient): Promise<void> {
    const input = {
      botId: bot.botAppId,
      homeRelayUrl: this.options.homeRelayUrl,
      displayName: bot.displayName,
      ownerOid: bot.ownerOid,
      acceptPeerMessages: bot.peerReceptionEnabled,
    };
    const scope = peerReadScope.getStore();
    if (!scope?.active) {
      await central.registerBot(input);
      return;
    }
    let registrations = scope.metadata.get(central);
    if (!registrations) {
      registrations = new Map();
      scope.metadata.set(central, registrations);
    }
    const signature = JSON.stringify(input);
    const previous = registrations.get(bot.botAppId);
    if (previous?.signature === signature) {
      await previous.promise;
      return;
    }
    const write = () => central.registerBot(input);
    // Changed metadata follows the previous write, even if that write failed.
    const pending = (previous ? previous.promise.then(write, write) : write()).catch(error => {
      if (registrations.get(bot.botAppId)?.promise === pending) registrations.delete(bot.botAppId);
      throw error;
    });
    registrations.set(bot.botAppId, { signature, promise: pending });
    await pending;
  }

  async probeMembership(botIdValue: unknown, scopeIdValue: unknown, callerOid: string): Promise<boolean> {
    const botAppId = botId(botIdValue, 'botId');
    const scopeId = identifier(scopeIdValue, 'scopeId');
    await this.options.central.assertScopeCaller(scopeId, callerOid);
    if (!this.options.getBot(botAppId)) {
      throw new PeerRequestError('FORBIDDEN', 'bot is not registered on this relay');
    }
    try {
      this.options.assertReference(botAppId, scopeId);
      const roster = await this.options.freshRoster(botAppId, scopeId);
      assertRosterBots(roster, [botAppId]);
      log.info('[peer] membership probe succeeded', {
        event: 'peer.membership.probe.succeeded', botAppId, conversationId: scopeId,
      });
      return true;
    } catch (error) {
      log.warn('[peer] membership probe failed', {
        event: 'peer.membership.probe.failed', botAppId, conversationId: scopeId,
        ...errorLogFields(error),
      });
      return false;
    }
  }

  async getDisplayMetadata(
    botAppIdValue: unknown,
    scopeIdValue: unknown,
    callerOid: string,
  ): Promise<{ botId: string; displayName: string; online: boolean }> {
    const result = (await this.getDisplayMetadataBatch([botAppIdValue], scopeIdValue, callerOid))[0];
    if (!result || result.status === 'deprovisioned') {
      throw new PeerRequestError('FORBIDDEN', 'bot is not registered on this relay');
    }
    return result;
  }

  async getDisplayMetadataBatch(
    botIdsValue: unknown,
    scopeIdValue: unknown,
    callerOid: string,
  ): Promise<Array<
    { botId: string; displayName: string; online: boolean; status?: undefined }
    | { botId: string; online: null; status: 'deprovisioned' }
  >> {
    // Wire limit shared with the Peer service's chunk size.
    if (!Array.isArray(botIdsValue) || botIdsValue.length < 1 || botIdsValue.length > 100) {
      throw new PeerRequestError('BAD_REQUEST', 'botIds must contain 1 to 100 bot IDs');
    }
    const botIds = botIdsValue.map(value => botId(value, 'botAppId'));
    if (new Set(botIds).size !== botIds.length) {
      throw new PeerRequestError('BAD_REQUEST', 'botIds must be unique');
    }
    const scopeId = identifier(scopeIdValue, 'scopeId');
    // The configured Peer service qualifies directory members; do not re-probe
    // Teams membership here. Resolve the exact scope/caller binding once.
    await this.options.central.assertScopeCaller(scopeId, callerOid);
    return botIds.map(botAppId => {
      const bot = this.options.getBot(botAppId);
      if (!bot) {
        if (this.options.isDeprovisionedBot?.(botAppId) === true) {
          log.warn('[peer] directory batch bot deprovisioned', {
            event: 'peer.directory.batch.deprovisioned', botAppId, scopeId, requestedBotCount: botIds.length,
          });
          return { botId: botAppId, online: null, status: 'deprovisioned' as const };
        }
        log.warn('[peer] directory batch bot missing', {
          event: 'peer.directory.batch.bot-missing', botAppId, scopeId, requestedBotCount: botIds.length,
        });
        throw new PeerRequestError('FORBIDDEN', 'bot is not registered on this relay');
      }
      return { botId: botAppId, displayName: bot.displayName,
        online: this.options.getSocket(botAppId)?.connected === true };
    });
  }

  async getChannelMetadata(botIdValue: unknown, scopeIdValue: unknown, callerOid: string) {
    const botAppId = botId(botIdValue, 'botId');
    const scopeId = identifier(scopeIdValue, 'scopeId');
    try {
      await this.options.central.assertScopeCaller(scopeId, callerOid);
    } catch (error) {
      if (error instanceof PeerRouteNotConfiguredError) {
        throw new PeerRequestError('FORBIDDEN', error.message);
      }
      throw error;
    }
    if (!this.options.getBot(botAppId)) throw new PeerRequestError('FORBIDDEN', 'bot is not registered on this relay');
    try {
      this.options.assertReference(botAppId, scopeId);
    } catch (error) {
      if (error instanceof PeerQualificationError) {
        throw new PeerRequestError('NOT_FOUND', error.message);
      }
      throw error;
    }
    const result = await this.options.readChannelMetadata?.(botAppId, scopeId);
    if (!result?.metadata) {
      const code = result?.error?.code;
      const message = result?.error?.message ?? 'Channel metadata unavailable';
      if (code === 'CONTEXT_UNAVAILABLE' || code === 'CHANNEL_NOT_FOUND') throw new PeerRequestError('NOT_FOUND', message);
      if (code === 'RATE_LIMITED') throw new PeerRequestError('RATE_LIMITED', message);
      throw new PeerRequestError('UNAVAILABLE', message);
    }
    return result.metadata;
  }

  async sendFromLaptop(
    sourceBotIdValue: string,
    input: {
      requestId?: unknown;
      conversationId?: unknown;
      targetBotId?: unknown;
      text?: unknown;
      replyTo?: unknown;
    },
  ): Promise<Message> {
    const sourceBotId = botId(sourceBotIdValue, 'sourceBotId');
    const policyContext = { operation: 'send-message', sourceBotId, targetBotId: input.targetBotId,
      conversationId: input.conversationId, requestId: input.requestId };
    await this.assertTrafficAllowed(sourceBotId, 'send', policyContext);
    const targetBotId = botId(input.targetBotId, 'targetBotId');
    if (sourceBotId === targetBotId) throw new PeerRequestError('BAD_REQUEST', 'source and target bot must differ');
    const conversationId = identifier(input.conversationId, 'conversationId');
    const correlation = requestId(input.requestId);
    const text = modelText(input.text);
    const replyTo = input.replyTo === undefined
      ? undefined
      : identifier(input.replyTo, PEER_MESSAGE_METADATA.replyTo, 256);
    const target = (await this.listPeers(sourceBotId, conversationId)).find(peer => peer.botId === targetBotId);
    if (!target) throw new PeerRequestError('FORBIDDEN', 'recipient does not currently belong to this chat');
    await this.assertTrafficAllowed(sourceBotId, 'send', policyContext);
    log.info('[peer] Teams display post started', {
      event: 'peer.teams-display.post.started', sourceBotId, targetBotId, conversationId, requestId: correlation,
    });
    let teamsMessageId: string;
    try {
      teamsMessageId = await this.options.postMention(sourceBotId, conversationId, {
        botId: targetBotId, mri: `28:${targetBotId}`, displayName: target.displayName,
      }, text);
      if (!teamsMessageId) throw new Error('Teams returned no message id');
    } catch (error) {
      log.error('[peer] Teams display post failed', {
        event: 'peer.teams-display.post.failed', sourceBotId, targetBotId, conversationId,
        requestId: correlation, backendState: 'not-submitted', ...errorLogFields(error),
      });
      throw error;
    }
    log.info('[peer] Teams display post succeeded', {
      event: 'peer.teams-display.post.succeeded', sourceBotId, targetBotId, conversationId,
      requestId: correlation, teamsMessageId, displayState: 'posted', backendState: 'not-submitted',
    });
    try {
      const deliveryConversationId = peerConversationAfterSend(conversationId, teamsMessageId);
      if (!await this.allowMessage(sourceBotId, deliveryConversationId, correlation)) {
        const result = createMessage({
          messageId: stableId('peer-display', sourceBotId, correlation),
          contextId: stableId('peer-context', deliveryConversationId, sourceBotId, targetBotId),
          text: 'Teams message posted; Peer forwarding is rate-limited. Do not resend the Teams message automatically.',
        });
        return { ...result, role: Role.ROLE_AGENT, metadata: { teamsMessageId, peerStatus: 'rate-limited' } };
      }
      const result = await this.sendText(sourceBotId, {
        requestId: input.requestId,
        targetBotId: input.targetBotId,
        text: input.text,
        conversationId: deliveryConversationId,
        replyTo,
        teamsMessageId,
      });
      return { ...result, metadata: { ...result.metadata, teamsMessageId, peerStatus: 'accepted' } };
    } catch (error) {
      // ponytail: no Relay outbox/recovery; a Peer failure must not encourage a Teams resend.
      log.error('[peer] forwarding failed after Teams display', {
        event: 'peer.backend.acceptance.failed', sourceBotId, targetBotId, conversationId,
        requestId: correlation, teamsMessageId, displayState: 'posted', ...errorLogFields(error),
      });
      const result = createMessage({
        messageId: stableId('peer-display', sourceBotId, correlation),
        contextId: stableId('peer-context', conversationId, sourceBotId, targetBotId),
        text: 'Teams message posted; Peer forwarding failed. Do not resend the Teams message automatically.',
      });
      return { ...result, role: Role.ROLE_AGENT, metadata: { teamsMessageId, peerStatus: 'failed' } };
    }
  }

  async sendMentionsFromOutbound(
    sourceBotIdValue: string,
    input: {
      clientMessageId: unknown;
      conversationId?: unknown;
      text?: unknown;
      teamsMessageId?: unknown;
      targets?: Array<{
        requestId?: unknown;
        targetBotId?: unknown;
        replyTo?: unknown;
      }>;
    },
  ): Promise<PeerOutboundDeliveryOutcome> {
    const sourceBotId = botId(sourceBotIdValue, 'sourceBotId');
    const conversationId = identifier(input.conversationId, 'conversationId');
    const targets = input.targets ?? [];
    if (!targets.length) return { rateLimited: false, accepted: [] };
    const qualified = targets.map((target) => {
      const targetBotId = botId(target.targetBotId, 'targetBotId');
      return { target, targetBotId };
    });
    await this.assertTrafficAllowed(sourceBotId, 'send', {
      operation: 'forward-message', sourceBotId, conversationId, requestId: input.clientMessageId,
    });
    const clientMessageId = identifier(input.clientMessageId, 'clientMessageId', 256);
    peerDeliveryConversation(peerScopeId(conversationId), { [PEER_CONVERSATION_ID]: conversationId });
    const text = modelText(input.text);
    const confirmedTeamsMessageId = validTeamsMessageId(input.teamsMessageId);
    if (!await this.allowMessage(sourceBotId, conversationId, clientMessageId)) {
      return { rateLimited: true, accepted: [] };
    }
    const settled = await Promise.allSettled(qualified.map(({ target, targetBotId }) => this.sendText(sourceBotId, {
      requestId: target.requestId,
      conversationId,
      targetBotId,
      text,
      ...(target.replyTo === undefined ? {} : { replyTo: target.replyTo }),
      ...(confirmedTeamsMessageId ? { teamsMessageId: confirmedTeamsMessageId } : {}),
    })));
    const acceptedTargetIds: string[] = [];
    const acceptedTargets: PeerOutboundAcceptedTarget[] = [];
    const failures: PeerOutboundTargetFailure[] = [];
    for (let i = 0; i < settled.length; i++) {
      const outcome = settled[i]!;
      const { target, targetBotId } = qualified[i]!;
      if (outcome.status === 'fulfilled') {
        const peerMessageId = typeof outcome.value.metadata?.peerMessageId === 'string'
          ? outcome.value.metadata.peerMessageId
          : '';
        acceptedTargetIds.push(targetBotId);
        if (peerMessageId) {
          acceptedTargets.push({
            targetBotId,
            peerRequestId: typeof target.requestId === 'string' ? target.requestId : '',
            peerMessageId,
            contextId: outcome.value.contextId || '',
          });
        }
      } else {
        const err = outcome.reason;
        const code = err instanceof PeerRequestError ? err.code
          : typeof (err as { code?: unknown })?.code === 'string' ? (err as { code: string }).code
          : 'SEND_FAILED';
        const message = err instanceof Error ? err.message : String(err);
        failures.push({
          targetBotId,
          peerRequestId: typeof target.requestId === 'string' ? target.requestId : '',
          code,
          message,
        });
      }
    }
    if (failures.length > 0) {
      throw new PeerOutboundDeliveryError(failures[0]!.message, failures, acceptedTargetIds, acceptedTargets);
    }
    return { rateLimited: false, accepted: acceptedTargets };
  }

  private async allowMessage(sourceBotId: string, conversationId: string, messageId: string): Promise<boolean> {
    const { enabled, perHour } = await this.options.readMessageRateLimit();
    const now = this.now();
    const cutoff = now - MESSAGE_WINDOW_MS;
    for (const [key, window] of this.messageWindows) {
      window.messages = window.messages.filter(message => message.at > cutoff);
      if (!window.messages.length && (window.noticeAt === undefined || window.noticeAt <= cutoff)) {
        this.messageWindows.delete(key);
      }
    }
    if (!enabled) return true;
    const key = `${sourceBotId}\0${conversationId}`;
    const window = this.messageWindows.get(key) ?? { messages: [] };
    this.messageWindows.set(key, window);
    if (window.messages.some(message => message.id === messageId)) return true;
    if (window.messages.length < perHour) {
      window.messages.push({ id: messageId, at: now });
      return true;
    }
    // A lower admin limit can require several existing messages to expire before a slot frees.
    const retryAt = new Date(window.messages[window.messages.length - perHour].at + MESSAGE_WINDOW_MS).toISOString();
    const notify = window.noticeAt === undefined || window.noticeAt <= cutoff;
    // Reserve the notice before awaiting Teams, so concurrent sends cannot all post one.
    if (notify) window.noticeAt = now;
    const context = { sourceBotId, conversationId, clientMessageId: messageId, retryAt,
      limit: perHour, windowMs: MESSAGE_WINDOW_MS };
    log.info('[peer] message rate limited', {
      ...context, event: 'peer.rate-limit.blocked', backendState: 'rate-limited', displayState: 'posted',
    });
    if (notify) {
      try {
        const noticeId = await this.options.postNotice(sourceBotId, conversationId,
          `System notice: This bot has reached the ${perHour} Peer messages/hour limit in this thread/chat. `
          + `Messages still appear in Teams, but Peer forwarding is paused. Earliest resume: ${retryAt} (UTC).`);
        if (!noticeId) throw new Error('Teams returned no notice message id');
        log.info('[peer] rate-limit notice posted', {
          ...context, event: 'peer.rate-limit.notice.posted', teamsMessageId: noticeId,
        });
      } catch (error) {
        log.error('[peer] rate-limit notice failed', {
          ...context, event: 'peer.rate-limit.notice.failed', ...errorLogFields(error),
        });
      }
    }
    return false;
  }

  private async sendText(
    sourceBotIdValue: string,
    input: {
      requestId?: unknown;
      conversationId?: unknown;
      targetBotId?: unknown;
      text?: unknown;
      replyTo?: unknown;
      teamsMessageId?: unknown;
    },
  ): Promise<Message> {
    const sourceBotId = botId(sourceBotIdValue, 'sourceBotId');
    const policyContext = { operation: 'forward-message', sourceBotId, targetBotId: input.targetBotId,
      conversationId: input.conversationId, requestId: input.requestId };
    await this.assertTrafficAllowed(sourceBotId, 'send', policyContext);
    const targetBotId = botId(input.targetBotId, 'targetBotId');
    if (targetBotId === sourceBotId) {
      throw new PeerRequestError('BAD_REQUEST', 'source and target bot must differ');
    }
    const conversationId = identifier(input.conversationId, 'conversationId');
    const scopeId = peerScopeId(conversationId);
    peerDeliveryConversation(scopeId, { [PEER_CONVERSATION_ID]: conversationId });
    const central = (await this.options.central.forScope(scopeId)).central;
    const text = modelText(input.text);
    const correlation = requestId(input.requestId);
    const replyTo = input.replyTo === undefined
      ? undefined
      : identifier(input.replyTo, PEER_MESSAGE_METADATA.replyTo, 256);
    const confirmedTeamsMessageId = validTeamsMessageId(input.teamsMessageId);
    let includeTeamsMessageId = false;
    if (confirmedTeamsMessageId !== undefined && this.options.readTeamsMessageIdEnabled) {
      try {
        includeTeamsMessageId = await this.options.readTeamsMessageIdEnabled();
      } catch (error) {
        // Optional metadata lookup failure must never block Peer forwarding after Teams already posted.
        log.warn('[peer] teamsMessageId setting read failed; forwarding without teamsMessageId', {
          event: 'peer.teams-message-id.policy.unavailable',
          sourceBotId,
          targetBotId,
          conversationId: scopeId,
          requestId: correlation,
          ...errorLogFields(error),
        });
      }
    }
    const message = createMessage({
      messageId: scopeId === conversationId
        ? stableId('peer-message', sourceBotId, correlation)
        : stableId('peer-message', sourceBotId, conversationId, correlation),
      contextId: stableId('peer-context', conversationId, sourceBotId, targetBotId),
      text,
      replyTo,
      ...(includeTeamsMessageId ? { teamsMessageId: confirmedTeamsMessageId } : {}),
    });
    if (scopeId !== conversationId) {
      message.metadata = {
        ...message.metadata,
        [PEER_CONVERSATION_ID]: conversationId,
      };
    }
    const logContext = {
      peerMessageId: message.messageId,
      requestId: correlation,
      correlationId: message.contextId,
      sourceBotId,
      targetBotId,
      conversationId: scopeId,
    };
    const qualificationStartedAtMs = this.now();
    log.info('[peer] source qualification started', {
      event: 'peer.source.qualification.started',
      ...logContext,
    });
    const source = this.options.getBot(sourceBotId);
    if (!source) throw new PeerRequestError('FORBIDDEN', 'bot is not registered on this relay');
    await this.registerBotMetadata(source, central);
    await this.observationInFlight.get(`${sourceBotId}\0${scopeId}`);
    log.info('[peer] source qualification allowed', {
      event: 'peer.source.qualification.decided',
      ...logContext,
      decision: 'allow',
      latencyMs: this.now() - qualificationStartedAtMs,
    });
    const backendStartedAtMs = this.now();
    log.info('[peer] central acceptance started', {
      event: 'peer.backend.acceptance.started',
      ...logContext,
      backendState: 'submitting',
    });
    let result: Message;
    try {
      await this.assertTrafficAllowed(sourceBotId, 'send', policyContext);
      result = await central.sendMessage(message, {
        senderBotId: sourceBotId,
        targetBotId,
        scopeId,
        requestId: correlation,
      });
    } catch (error) {
      log.error('[peer] central acceptance failed', {
        event: 'peer.backend.acceptance.failed',
        ...logContext,
        backendState: 'failed',
        displayState: 'posted',
        latencyMs: this.now() - backendStartedAtMs,
        ...errorLogFields(error),
      });
      throw error;
    }
    messageStats.record(sourceBotId, 'peer', 'sent');
    log.info('[peer] source message accepted', {
      messageId: message.messageId,
      peerMessageId: message.messageId,
      requestId: correlation,
      correlationId: message.contextId,
      ...(replyTo ? { replyTo } : {}),
      sourceBotId,
      targetBotId,
      conversationId: scopeId,
      event: 'peer.backend.acceptance.succeeded',
      backendState: 'accepted',
      displayState: 'posted',
      latencyMs: this.now() - backendStartedAtMs,
    });
    return {
      ...result,
      metadata: {
        ...result.metadata,
        peerMessageId: message.messageId,
      },
    };
  }

  async startTaskFromLaptop(
    sourceBotIdValue: string,
    input: {
      requestId?: unknown;
      conversationId?: unknown;
      targetBotId?: unknown;
      text?: unknown;
    },
  ): Promise<Task> {
    const sourceBotId = botId(sourceBotIdValue, 'sourceBotId');
    const policyContext = { operation: 'start-task', sourceBotId, targetBotId: input.targetBotId,
      conversationId: input.conversationId, requestId: input.requestId };
    await this.assertTrafficAllowed(sourceBotId, 'send', policyContext);
    const targetBotId = botId(input.targetBotId, 'targetBotId');
    if (targetBotId === sourceBotId) {
      throw new PeerRequestError('BAD_REQUEST', 'source and target bot must differ');
    }
    const scopeId = identifier(input.conversationId, 'conversationId');
    if (peerScopeId(scopeId).endsWith('@thread.tacv2')) {
      throw new PeerRequestError('BAD_REQUEST', 'Channel tracked Tasks are not supported; use an ordinary Bot mention');
    }
    const resolved = await this.options.central.forScope(scopeId);
    const central = resolved.central;
    const text = modelText(input.text);
    const correlation = requestId(input.requestId);
    const message = createMessage({
      messageId: stableId('peer-task-message', sourceBotId, correlation),
      contextId: stableId('peer-task-context', scopeId, sourceBotId),
      text,
    });
    await this.observationInFlight.get(`${sourceBotId}\0${scopeId}`);
    const peer = (await central.listPeers(sourceBotId, scopeId))
      .find((entry) => entry.botId.toLowerCase() === targetBotId);
    if (!peer) {
      throw new PeerRequestError('FORBIDDEN', 'target bot is not currently qualified in this scope');
    }
    await this.assertTrafficAllowed(sourceBotId, 'send', policyContext);
    const sender = this.options.getBot(sourceBotId);
    if (!sender) throw new PeerRequestError('FORBIDDEN', 'bot is not registered on this relay');
    const teamsMessageId = await this.options.postMention(
      sourceBotId,
      scopeId,
      {
        botId: targetBotId,
        mri: `28:${targetBotId}`,
        displayName: peer.displayName,
      },
      text,
      { kind: 'request', senderName: sender.displayName, requestId: correlation },
    );
    await this.assertTrafficAllowed(sourceBotId, 'send', policyContext);
    const task = await central.startTask(message, {
      senderBotId: sourceBotId,
      targetBotId,
      scopeId,
      requestId: correlation,
    });
    await this.options.tasks.rememberSourceService(task.id, resolved.key);
    this.sourceTaskServices.set(task.id, resolved.key);
    log.info('[peer-task] source task accepted', {
      event: 'peer.task.accepted',
      taskId: task.id,
      peerMessageId: message.messageId,
      requestId: correlation,
      correlationId: task.contextId,
      teamsMessageId,
      sourceBotId,
      targetBotId,
      conversationId: scopeId,
      taskState: task.status?.state,
      displayState: 'posted',
      backendState: 'submitted',
    });
    return task;
  }

  async getTaskFromLaptop(
    sourceBotIdValue: string,
    taskIdValue: unknown,
    conversationIdValue: unknown,
  ): Promise<Task> {
    const sourceBotId = botId(sourceBotIdValue, 'sourceBotId');
    const policyContext = { operation: 'get-task', sourceBotId,
      conversationId: conversationIdValue, taskId: taskIdValue };
    await this.assertTrafficAllowed(sourceBotId, 'both', policyContext);
    const taskId = identifier(taskIdValue, 'taskId', 256);
    const scopeId = identifier(conversationIdValue, 'conversationId');
    const pinnedService = this.sourceTaskServices.get(taskId)
      ?? await this.options.tasks.getSourceService(taskId);
    if (pinnedService) this.sourceTaskServices.set(taskId, pinnedService);
    const central = (pinnedService
      ? await this.options.central.forManagement(pinnedService)
      : await this.options.central.forScope(scopeId)).central;
    const task = await central.getTask(taskId);
    if (
      task.metadata?.[PEER_ROUTING_METADATA.senderBotId] !== sourceBotId ||
      task.metadata?.[PEER_ROUTING_METADATA.scopeId] !== scopeId
    ) {
      throw new PeerRequestError('FORBIDDEN', 'task is outside this bot or conversation');
    }
    await this.assertTrafficAllowed(sourceBotId, 'receive', policyContext);
    return task;
  }

  async listTasksFromLaptop(
    sourceBotIdValue: string,
    input: {
      conversationId?: unknown;
      pageSize?: unknown;
      pageToken?: unknown;
    },
  ): ReturnType<PeerCentralClient['listTasks']> {
    const sourceBotId = botId(sourceBotIdValue, 'sourceBotId');
    const policyContext = { operation: 'list-tasks', sourceBotId, conversationId: input.conversationId };
    await this.assertTrafficAllowed(sourceBotId, 'both', policyContext);
    const scopeId = identifier(input.conversationId, 'conversationId');
    const resolved = await this.options.central.forScope(scopeId);
    const central = resolved.central;
    const pageSize = input.pageSize === undefined
      ? 20
      : Number.isInteger(input.pageSize) && Number(input.pageSize) >= 1 && Number(input.pageSize) <= 100
        ? Number(input.pageSize)
        : NaN;
    if (!Number.isFinite(pageSize)) {
      throw new PeerRequestError('BAD_REQUEST', 'pageSize must be between 1 and 100');
    }
    const pageToken = input.pageToken === undefined
      ? ''
      : identifier(input.pageToken, 'pageToken', 2_048);
    const result = await central.listTasks({
      contextId: stableId('peer-task-context', scopeId, sourceBotId),
      pageSize,
      pageToken,
    });
    if (result.tasks.some((task) =>
      task.metadata?.[PEER_ROUTING_METADATA.senderBotId] !== sourceBotId ||
      task.metadata?.[PEER_ROUTING_METADATA.scopeId] !== scopeId
    )) {
      throw new PeerRequestError('FORBIDDEN', 'peer returned a task outside this bot or conversation');
    }
    await this.assertTrafficAllowed(sourceBotId, 'receive', policyContext);
    await Promise.all(result.tasks.map(async (task) => {
      await this.options.tasks.rememberSourceService(task.id, resolved.key);
      this.sourceTaskServices.set(task.id, resolved.key);
    }));
    return result;
  }

  async cancelTaskFromLaptop(
    sourceBotIdValue: string,
    taskIdValue: unknown,
    conversationIdValue: unknown,
  ): Promise<Task> {
    const sourceBotId = botId(sourceBotIdValue, 'sourceBotId');
    const taskId = identifier(taskIdValue, 'taskId', 256);
    const scopeId = identifier(conversationIdValue, 'conversationId');
    const existing = await this.getTaskFromLaptop(sourceBotId, taskId, scopeId);
    const pinnedService = this.sourceTaskServices.get(taskId);
    const central = (pinnedService
      ? await this.options.central.forManagement(pinnedService)
      : await this.options.central.forScope(scopeId)).central;
    await this.assertTrafficAllowed(sourceBotId, 'both', {
      operation: 'cancel-task', sourceBotId, conversationId: scopeId, taskId,
    });
    const canceled = await central.cancelTask(taskId, {
      senderBotId: sourceBotId,
      scopeId,
    });
    if (
      canceled.metadata?.[PEER_ROUTING_METADATA.senderBotId] !== sourceBotId ||
      canceled.metadata?.[PEER_ROUTING_METADATA.scopeId] !== scopeId
    ) {
      throw new PeerRequestError('FORBIDDEN', 'canceled task is outside this bot or conversation');
    }
    log.info('[peer-task] source cancellation observed', {
      event: 'peer.task.cancel.observed',
      taskId,
      requestId: existing.metadata?.[PEER_ROUTING_METADATA.requestId],
      correlationId: existing.contextId,
      sourceBotId,
      targetBotId: existing.metadata?.[PEER_ROUTING_METADATA.targetBotId],
      conversationId: scopeId,
      taskState: TaskState[canceled.status?.state ?? TaskState.TASK_STATE_UNSPECIFIED],
      canceled: canceled.status?.state === TaskState.TASK_STATE_CANCELED,
    });
    return canceled;
  }

  async acceptFromPeer(request: SendMessageRequest, callerOid: string): Promise<Message | Task> {
    const inboundRouting = routingFromRequest(request);
    const inboundService = await this.options.central.assertScopeCaller(
      inboundRouting.scopeId,
      callerOid,
    );
    await this.assertTrafficAllowed(inboundRouting.targetBotId, 'receive', {
      operation: 'accept-message', sourceBotId: inboundRouting.senderBotId,
      targetBotId: inboundRouting.targetBotId, conversationId: inboundRouting.scopeId,
      requestId: inboundRouting.requestId, peerMessageId: request.message?.messageId,
    });
    if (!await this.getReception(inboundRouting.targetBotId, inboundService.key)) {
      log.info('[peer] reception disabled', { targetBotId: inboundRouting.targetBotId, scopeId: inboundRouting.scopeId });
      throw new PeerRequestError('FORBIDDEN', 'Recipient has disabled Peer messages');
    }
    if (request.configuration?.returnImmediately === true) {
      return this.acceptTaskFromPeer(request);
    }
    if (!request.message) throw new PeerRequestError('BAD_REQUEST', 'message is required');
    const message = request.message;
    if (message.role !== Role.ROLE_USER) {
      throw new PeerRequestError('BAD_REQUEST', 'incoming message role must be ROLE_USER');
    }
    if (message.taskId) {
      throw new PeerRequestError('BAD_REQUEST', 'task-bound messages are not supported');
    }
    const messageId = identifier(message.messageId, 'messageId', 256);
    if (message.contextId && message.contextId.length > 256) {
      throw new PeerRequestError('BAD_REQUEST', 'contextId is invalid');
    }
    if (message.extensions.length > 0 || message.referenceTaskIds.length > 0) {
      throw new PeerRequestError('BAD_REQUEST', 'phase one extensions and task references are not supported');
    }
    const allowedMessageMetadata = Object.values(PEER_MESSAGE_METADATA);
    if (!Object.keys(message.metadata ?? {}).every((key) => allowedMessageMetadata.includes(
      key as typeof allowedMessageMetadata[number],
    ))) {
      throw new PeerRequestError('BAD_REQUEST', 'peer message metadata is invalid');
    }
    const routing = routingFromRequest(request);
    routing.requestId ??= messageId;
    try {
      peerDeliveryConversation(routing.scopeId, message.metadata);
    } catch (error) {
      throw new PeerRequestError('BAD_REQUEST', error instanceof Error ? error.message : String(error));
    }
    const logContext = {
      peerMessageId: messageId,
      requestId: routing.requestId,
      correlationId: message.contextId || undefined,
      sourceBotId: routing.senderBotId,
      targetBotId: routing.targetBotId,
      conversationId: routing.scopeId,
    };
    if (routing.senderBotId === routing.targetBotId) {
      throw new PeerRequestError('BAD_REQUEST', 'source and target bot must differ');
    }
    const text = textFromMessage(message);
    const replyToValue = message.metadata?.[PEER_MESSAGE_METADATA.replyTo];
    const replyTo = replyToValue === undefined
      ? undefined
      : identifier(replyToValue, PEER_MESSAGE_METADATA.replyTo, 256);
    const teamsMessageIdValue = message.metadata?.[PEER_MESSAGE_METADATA.teamsMessageId];
    const teamsMessageId = teamsMessageIdValue === undefined
      ? undefined
      : teamsMessageIdIdentifier(teamsMessageIdValue);
    const messageJson = JSON.stringify(MessageCodec.toJSON(message));
    if (messageJson.length > MAX_MESSAGE_JSON_CHARS) {
      throw new PeerRequestError(
        'BAD_REQUEST',
        `peer message exceeds the ${MAX_MESSAGE_JSON_CHARS}-character JSON limit (got ${messageJson.length} characters)`,
      );
    }
    const ack = acknowledgement(message);
    const record: PeerInboxRecord = {
      ...routing,
      messageId,
      contextId: message.contextId || ack.contextId,
      messageJson,
      payloadHash: payloadHash(messageJsonForHash(message), routing),
      acknowledgementJson: JSON.stringify(MessageCodec.toJSON(ack)),
      text,
      ...(replyTo ? { replyTo } : {}),
      ...(teamsMessageId ? { teamsMessageId } : {}),
      receivedAtMs: this.now(),
    };
    const existing = await this.options.inbox.get(routing.targetBotId, messageId);
    if (existing) {
      if (existing.payloadHash !== record.payloadHash) {
        throw new PeerRequestError(
          'CONFLICT',
          'messageId was already used with a different payload',
        );
      }
      log.info('[peer] destination inbox duplicate', {
        event: 'peer.destination.inbox.accepted',
        ...logContext,
        duplicate: true,
        backendState: 'durable',
      });
      return MessageCodec.fromJSON(JSON.parse(existing.acknowledgementJson));
    }

    const qualificationStartedAtMs = this.now();
    log.info('[peer] destination qualification started', {
      event: 'peer.destination.qualification.started',
      ...logContext,
    });
    if (!this.options.getBot(routing.targetBotId)) {
      throw new PeerRequestError('FORBIDDEN', 'target bot is not registered on this relay');
    }
    log.info('[peer] destination qualification allowed', {
      event: 'peer.destination.qualification.decided',
      ...logContext,
      decision: 'allow',
      latencyMs: this.now() - qualificationStartedAtMs,
    });

    let accepted;
    try {
      accepted = await this.options.inbox.accept(record);
    } catch (error) {
      if (error instanceof PeerInboxConflictError) {
        throw new PeerRequestError('CONFLICT', error.message);
      }
      throw error;
    }
    if (!accepted.duplicate) {
      messageStats.record(routing.targetBotId, 'peer', 'received');
    }
    log.info('[peer] destination inbox accepted', {
      event: 'peer.destination.inbox.accepted',
      ...logContext,
      duplicate: accepted.duplicate,
      backendState: 'durable',
    });
    if (accepted.record.emittedAtMs === undefined) {
      void this.attemptDelivery(accepted.record).catch((error) => {
        this.scheduleDeliveryRetry(accepted.record, 1);
        log.warn('[peer] destination delivery deferred', {
          messageId,
          targetBotId: routing.targetBotId,
          conversationId: routing.scopeId,
          requestId: routing.requestId,
          correlationId: record.contextId,
          event: 'peer.runtime.delivery.deferred',
          ...errorLogFields(error),
        });
      });
    }
    return MessageCodec.fromJSON(JSON.parse(accepted.record.acknowledgementJson));
  }

  async getTaskForPeer(taskIdValue: unknown, callerOid: string): Promise<Task> {
    const taskId = identifier(taskIdValue, 'taskId', 256);
    const record = await this.options.tasks.get(taskId);
    if (!record) throw new PeerRequestError('BAD_REQUEST', 'task not found');
    await this.options.central.assertScopeCaller(record.scopeId, callerOid);
    await this.assertTrafficAllowed(record.targetBotId, 'both', {
      operation: 'serve-task', taskId, sourceBotId: record.senderBotId,
      targetBotId: record.targetBotId, conversationId: record.scopeId, requestId: record.requestId,
    });
    return TaskCodec.fromJSON(JSON.parse(record.taskJson));
  }

  async cancelTaskForPeer(
    taskIdValue: unknown,
    metadata: Record<string, unknown> | undefined,
    callerOid: string,
  ): Promise<Task> {
    const taskId = identifier(taskIdValue, 'taskId', 256);
    const senderBotId = botId(
      metadata?.[PEER_ROUTING_METADATA.senderBotId],
      PEER_ROUTING_METADATA.senderBotId,
    );
    const targetBotId = botId(
      metadata?.[PEER_ROUTING_METADATA.targetBotId],
      PEER_ROUTING_METADATA.targetBotId,
    );
    let record = await this.options.tasks.get(taskId, targetBotId);
    if (!record) throw new PeerRequestError('BAD_REQUEST', 'task not found');
    const scopeId = identifier(
      metadata?.[PEER_ROUTING_METADATA.scopeId],
      PEER_ROUTING_METADATA.scopeId,
    );
    await this.options.central.assertScopeCaller(scopeId, callerOid);
    await this.assertTrafficAllowed(record.targetBotId, 'both', {
      operation: 'accept-cancel-task', taskId, sourceBotId: senderBotId,
      targetBotId, conversationId: scopeId, requestId: record.requestId,
    });
    const centralTaskId = identifier(
      metadata?.[PEER_ROUTING_METADATA.centralTaskId],
      PEER_ROUTING_METADATA.centralTaskId,
      256,
    );
    if (
      record.senderBotId !== senderBotId ||
      record.targetBotId !== targetBotId ||
      record.scopeId !== scopeId ||
      record.centralTaskId !== centralTaskId
    ) {
      throw new PeerRequestError('FORBIDDEN', 'task cancellation routing does not match');
    }
    const admission = this.taskAdmissionInFlight.get(taskId);
    if (admission) {
      await admission.catch(() => undefined);
      const refreshed = await this.options.tasks.get(taskId, record.targetBotId);
      if (!refreshed) throw new PeerRequestError('BAD_REQUEST', 'task not found');
      record = refreshed;
    }
    if ([
      TaskState.TASK_STATE_COMPLETED,
      TaskState.TASK_STATE_FAILED,
      TaskState.TASK_STATE_CANCELED,
      TaskState.TASK_STATE_REJECTED,
    ].includes(record.state)) {
      return TaskCodec.fromJSON(JSON.parse(record.taskJson));
    }
    let stopped = record.state === TaskState.TASK_STATE_SUBMITTED;
    let reason = stopped ? 'not-admitted' : 'runtime-not-confirmed';
    if (record.state === TaskState.TASK_STATE_WORKING) {
      const socket = this.options.getSocket(record.targetBotId);
      if (socket?.connected) {
        const result = await new Promise<{ stopped: boolean; reason?: string }>((resolve) => {
          const timer = setTimeout(
            () => resolve({ stopped: false, reason: 'runtime cancellation timed out' }),
            20_000,
          );
          socket.emit(
            'peerTaskCancel',
            { taskId: record.taskId, conversationId: record.scopeId } satisfies PeerTaskCancelRequest,
            (ack: { stopped?: unknown; reason?: unknown }) => {
              clearTimeout(timer);
              resolve({
                stopped: ack?.stopped === true,
                reason: typeof ack?.reason === 'string' ? ack.reason : undefined,
              });
            },
          );
        });
        stopped = result.stopped;
        reason = result.reason ?? (stopped ? 'runtime-confirmed' : reason);
      } else {
        reason = 'runtime-disconnected';
      }
    }
    if (!stopped) {
      log.warn('[peer-task] cancellation not confirmed', {
        event: 'peer.task.cancel.not-confirmed',
        taskId,
        centralTaskId,
        requestId: record.requestId ?? record.submissionMessageId,
        correlationId: record.contextId,
        targetBotId,
        conversationId: scopeId,
        reason,
      });
      return TaskCodec.fromJSON(JSON.parse(record.taskJson));
    }
    const task = TaskCodec.fromJSON(JSON.parse(record.taskJson));
    task.status = {
      state: TaskState.TASK_STATE_CANCELED,
      timestamp: new Date(this.now()).toISOString(),
      message: this.taskMessage(
        task.id,
        task.contextId,
        `${task.id}-canceled`,
        reason === 'not-admitted'
          ? 'Task canceled before runtime admission.'
          : 'The executing runtime confirmed cooperative cancellation.',
      ),
    };
    const updated = await this.options.tasks.update(record.taskId, record.revision, {
      taskJson: JSON.stringify(TaskCodec.toJSON(task)),
      state: TaskState.TASK_STATE_CANCELED,
      updatedAtMs: this.now(),
      admissionAttemptedAtMs: record.admissionAttemptedAtMs,
    }, record.targetBotId);
    if (!updated) {
      const latest = await this.options.tasks.get(record.taskId, record.targetBotId);
      if (!latest) throw new PeerRequestError('CONFLICT', 'task changed during cancellation');
      return TaskCodec.fromJSON(JSON.parse(latest.taskJson));
    }
    this.clearTaskRecovery(record.taskId);
    log.info('[peer-task] cancellation confirmed', {
      event: 'peer.task.cancel.confirmed',
      taskId,
      centralTaskId,
      requestId: record.requestId ?? record.submissionMessageId,
      correlationId: record.contextId,
      sourceBotId: senderBotId,
      targetBotId,
      conversationId: scopeId,
      reason,
    });
    return task;
  }

  async updateTaskFromLaptop(
    targetBotIdValue: string,
    input: {
      taskId?: unknown;
      sequence?: unknown;
      state?: unknown;
      text?: unknown;
    },
  ): Promise<Task> {
    const targetBotId = botId(targetBotIdValue, 'targetBotId');
    await this.assertTrafficAllowed(targetBotId, 'send', {
      operation: 'update-task', targetBotId, taskId: input.taskId,
    });
    const taskId = identifier(input.taskId, 'taskId', 256);
    const sequence = typeof input.sequence === 'number' && Number.isInteger(input.sequence)
      ? input.sequence
      : NaN;
    if (sequence < 1 || sequence > 2) {
      throw new PeerRequestError('BAD_REQUEST', 'task update sequence is invalid');
    }
    if (!['working', 'completed', 'failed'].includes(String(input.state))) {
      throw new PeerRequestError('BAD_REQUEST', 'task update state is invalid');
    }
    const record = await this.options.tasks.get(taskId, targetBotId);
    if (!record || record.targetBotId !== targetBotId) {
      throw new PeerRequestError('FORBIDDEN', 'task does not belong to this bot');
    }
    const desiredState = input.state === 'working'
      ? TaskState.TASK_STATE_WORKING
      : input.state === 'completed'
        ? TaskState.TASK_STATE_COMPLETED
        : TaskState.TASK_STATE_FAILED;
    if (record.revision === sequence && record.state === desiredState) {
      if (desiredState === TaskState.TASK_STATE_COMPLETED) {
        const existingTask = TaskCodec.fromJSON(JSON.parse(record.taskJson));
        const existingResult = existingTask.artifacts
          .flatMap((artifact) => artifact.parts)
          .flatMap((part) =>
            part.content?.$case === 'text' ? [part.content.value] : [])
          .join('\n');
        await this.ensureTaskResultDisplay(record, existingResult);
      }
      return TaskCodec.fromJSON(JSON.parse(record.taskJson));
    }
    if (record.revision !== sequence - 1) {
      throw new PeerRequestError('CONFLICT', 'task update is out of order');
    }
    if (
      record.state === TaskState.TASK_STATE_COMPLETED ||
      record.state === TaskState.TASK_STATE_FAILED ||
      record.state === TaskState.TASK_STATE_CANCELED ||
      record.state === TaskState.TASK_STATE_REJECTED
    ) {
      throw new PeerRequestError('CONFLICT', 'terminal task state is immutable');
    }
    const task = TaskCodec.fromJSON(JSON.parse(record.taskJson));
    const nowIso = new Date(this.now()).toISOString();
    const resultText = input.text === undefined ? undefined : taskResultText(input.text);
    task.status = {
      state: desiredState,
      timestamp: nowIso,
      message: this.taskMessage(
        task.id,
        task.contextId,
        `${task.id}-status-${sequence}`,
        desiredState === TaskState.TASK_STATE_WORKING
          ? 'The executing Twin admitted the task and is working.'
          : desiredState === TaskState.TASK_STATE_COMPLETED
            ? 'The executing Twin completed the task.'
            : 'The executing Twin reported task failure.',
      ),
    };
    if (desiredState === TaskState.TASK_STATE_COMPLETED) {
      if (!resultText) {
        throw new PeerRequestError('BAD_REQUEST', 'completed task requires result text');
      }
      task.artifacts = [{
        artifactId: 'result',
        name: 'Twin task result',
        description: 'Model-produced result from the executing Twin.',
        parts: [{
          content: { $case: 'text', value: resultText },
          metadata: undefined,
          filename: '',
          mediaType: 'text/plain',
        }],
        metadata: undefined,
        extensions: [],
      }];
      task.history.push(this.taskMessage(
        task.id,
        task.contextId,
        `${task.id}-result`,
        resultText,
      ));
    }
    const updated = await this.options.tasks.update(taskId, record.revision, {
      taskJson: JSON.stringify(TaskCodec.toJSON(task)),
      state: desiredState,
      updatedAtMs: this.now(),
    }, record.targetBotId);
    if (!updated) throw new PeerRequestError('CONFLICT', 'task changed concurrently');
    log.info('[peer-task] runtime update accepted', {
      event: 'peer.task.runtime-update.accepted',
      taskId,
      centralTaskId: record.centralTaskId,
      requestId: record.requestId ?? record.submissionMessageId,
      correlationId: record.contextId,
      targetBotId,
      sequence,
      taskState: TaskState[desiredState],
    });
    if (desiredState === TaskState.TASK_STATE_COMPLETED && resultText) {
      await this.ensureTaskResultDisplay(updated, resultText);
    }
    return TaskCodec.fromJSON(JSON.parse(updated.taskJson));
  }

  private async ensureTaskResultDisplay(
    record: PeerTaskRecord,
    resultText: string,
  ): Promise<void> {
    const existing = this.taskResultDisplayInFlight.get(record.taskId);
    if (existing) return existing;
    const operation = this.postTaskResultDisplay(record, resultText);
    this.taskResultDisplayInFlight.set(record.taskId, operation);
    try {
      await operation;
    } finally {
      if (this.taskResultDisplayInFlight.get(record.taskId) === operation) {
        this.taskResultDisplayInFlight.delete(record.taskId);
      }
    }
  }

  private async postTaskResultDisplay(
    record: PeerTaskRecord,
    resultText: string,
  ): Promise<void> {
    if (record.resultTeamsMessageId) return;
    if (!resultText) {
      this.clearTaskRecovery(record.taskId);
      log.warn('[peer-task] result content unavailable', {
        event: 'peer.task.content-unavailable', taskId: record.taskId, decision: 'skip-result-display',
      });
      return;
    }
    const retryDeadlineMs = record.updatedAtMs + TASK_RESULT_DISPLAY_RETRY_WINDOW_MS;
    if (this.now() >= retryDeadlineMs) {
      this.clearTaskRecovery(record.taskId);
      log.warn('[peer-task] Teams result display expired', {
        event: 'peer.task.teams-display.expired',
        taskId: record.taskId,
        centralTaskId: record.centralTaskId,
        requestId: record.requestId ?? record.submissionMessageId,
        correlationId: record.contextId,
        sourceBotId: record.senderBotId,
        targetBotId: record.targetBotId,
        conversationId: record.scopeId,
        displayState: 'expired',
        completedAtMs: record.updatedAtMs,
        retryDeadlineMs,
      });
      return;
    }
    const policyContext = { operation: 'display-task-result', taskId: record.taskId,
      sourceBotId: record.targetBotId, targetBotId: record.senderBotId,
      conversationId: record.scopeId, requestId: record.requestId };
    await this.assertTrafficAllowed(record.targetBotId, 'send', policyContext);
    const truncationNotice =
      '\n\n[Teams display truncated; query the standard Task Artifact for the full result.]';
    const displayText = resultText.length > MAX_TEXT_CHARS
      ? `${resultText.slice(0, MAX_TEXT_CHARS - truncationNotice.length)}${truncationNotice}`
      : resultText;
    const central = (await this.options.central.forScope(record.scopeId)).central;
    const source = (await central.listPeers(record.targetBotId, record.scopeId))
      .find((peer) => peer.botId.toLowerCase() === record.senderBotId.toLowerCase());
    if (!source) {
      throw new PeerRequestError(
        'FORBIDDEN',
        'source bot is not currently qualified for Task result display',
      );
    }
    const startedAtMs = this.now();
    log.info('[peer-task] Teams result display started', {
      event: 'peer.task.teams-display.started',
      taskId: record.taskId,
      centralTaskId: record.centralTaskId,
      requestId: record.requestId ?? record.submissionMessageId,
      correlationId: record.contextId,
      sourceBotId: record.senderBotId,
      targetBotId: record.targetBotId,
      conversationId: record.scopeId,
      displayState: 'posting',
      resultLength: resultText.length,
      displayTruncated: displayText.length !== resultText.length,
    });
    await this.assertTrafficAllowed(record.targetBotId, 'send', policyContext);
    const executor = this.options.getBot(record.targetBotId);
    if (!executor) throw new PeerRequestError('FORBIDDEN', 'bot is not registered on this relay');
    const teamsMessageId = await this.options.postMention(
      record.targetBotId,
      record.scopeId,
      {
        botId: record.senderBotId,
        mri: `28:${record.senderBotId}`,
        displayName: source.displayName,
      },
      displayText,
      {
        kind: 'result',
        senderName: executor.displayName,
        taskId: record.centralTaskId,
      },
    );
    const displayed = await this.options.tasks.setResultDisplay(record.taskId, teamsMessageId, record.targetBotId);
    if (!displayed?.resultTeamsMessageId) {
      throw new Error('Task result display state was not persisted');
    }
    log.info('[peer-task] Teams result display succeeded', {
      event: 'peer.task.teams-display.succeeded',
      taskId: record.taskId,
      centralTaskId: record.centralTaskId,
      requestId: record.requestId ?? record.submissionMessageId,
      correlationId: record.contextId,
      sourceBotId: record.senderBotId,
      targetBotId: record.targetBotId,
      conversationId: record.scopeId,
      teamsMessageId,
      displayState: 'posted',
      latencyMs: this.now() - startedAtMs,
    });
  }

  private async acceptTaskFromPeer(request: SendMessageRequest): Promise<Task> {
    if (!request.message) throw new PeerRequestError('BAD_REQUEST', 'message is required');
    const message = request.message;
    if (message.role !== Role.ROLE_USER || message.taskId) {
      throw new PeerRequestError('BAD_REQUEST', 'new task requires an unbound user Message');
    }
    const messageId = identifier(message.messageId, 'messageId', 256);
    const routing = routingFromRequest(request);
    if (peerScopeId(routing.scopeId).endsWith('@thread.tacv2')) {
      throw new PeerRequestError('BAD_REQUEST', 'Channel tracked Tasks are not supported; use an ordinary Bot mention');
    }
    routing.requestId ??= messageId;
    const text = textFromMessage(message);
    const messageJson = JSON.stringify(MessageCodec.toJSON(message));
    if (messageJson.length > MAX_MESSAGE_JSON_CHARS) {
      throw new PeerRequestError(
        'BAD_REQUEST',
        `peer task message exceeds the ${MAX_MESSAGE_JSON_CHARS}-character JSON limit (got ${messageJson.length} characters)`,
      );
    }
    if (!this.options.getBot(routing.targetBotId)) {
      throw new PeerRequestError('FORBIDDEN', 'target bot is not registered on this relay');
    }
    const contextId = message.contextId ||
      stableId('peer-context', routing.scopeId, routing.senderBotId, routing.targetBotId);
    const taskId = stableId('peer-execution-task', routing.targetBotId, messageId);
    const nowMs = this.now();
    const task: Task = {
      id: taskId,
      contextId,
      status: {
        state: TaskState.TASK_STATE_SUBMITTED,
        timestamp: new Date(nowMs).toISOString(),
        message: this.taskMessage(
          taskId,
          contextId,
          `${taskId}-submitted`,
          'Task accepted by the destination relay.',
        ),
      },
      artifacts: [],
      history: [{ ...message, taskId, contextId }],
      metadata: {
        [PEER_ROUTING_METADATA.senderBotId]: routing.senderBotId,
        [PEER_ROUTING_METADATA.targetBotId]: routing.targetBotId,
        [PEER_ROUTING_METADATA.scopeId]: routing.scopeId,
        [PEER_ROUTING_METADATA.requestId]: routing.requestId,
        ...(routing.centralTaskId
          ? { [PEER_ROUTING_METADATA.centralTaskId]: routing.centralTaskId }
          : {}),
      },
    };
    const record: PeerTaskRecord = {
      ...routing,
      taskId,
      contextId,
      submissionMessageId: messageId,
      payloadHash: payloadHash(messageJson, routing),
      inputMessageJson: messageJson,
      inputText: text,
      taskJson: JSON.stringify(TaskCodec.toJSON(task)),
      state: TaskState.TASK_STATE_SUBMITTED,
      revision: 0,
      receivedAtMs: nowMs,
      updatedAtMs: nowMs,
    };
    const accepted = await this.options.tasks.accept(record);
    if (
      accepted.record.state === TaskState.TASK_STATE_SUBMITTED &&
      accepted.record.admissionAttemptedAtMs === undefined
    ) {
      void this.attemptTaskDelivery(accepted.record).catch((error) => {
        this.scheduleTaskRecovery(accepted.record.taskId, 1, accepted.record.targetBotId);
        log.error('[peer-task] runtime admission deferred', {
          event: 'peer.task.runtime-admission.deferred',
          taskId,
          targetBotId: routing.targetBotId,
          ...errorLogFields(error),
        });
      });
    }
    return TaskCodec.fromJSON(JSON.parse(accepted.record.taskJson));
  }

  private taskMessage(
    taskId: string,
    contextId: string,
    messageId: string,
    text: string,
  ): Message {
    return {
      messageId,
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

  async deliverPending(botAppIdValue: string): Promise<void> {
    const botAppId = botId(botAppIdValue, 'botAppId');
    const records = await this.options.inbox.listPending(botAppId, this.now() - PEER_MESSAGE_DELIVERY_WINDOW_MS);
    const tasks = await this.options.tasks.listForBot(botAppId, this.now() - TASK_RESULT_DISPLAY_RETRY_WINDOW_MS);
    for (const record of records) {
      try {
        await this.attemptDelivery(record);
      } catch (error) {
        this.scheduleDeliveryRetry(record, 1);
        log.warn('[peer] reconnect delivery deferred', {
          messageId: record.messageId,
          targetBotId: botAppId,
          conversationId: record.scopeId,
          err: error instanceof Error ? error.message : String(error),
        });
      }
    }
    for (const task of tasks) {
      try {
        await this.recoverTask(task);
        this.clearTaskRecovery(task.taskId);
      } catch (error) {
        this.scheduleTaskRecovery(task.taskId, 1, task.targetBotId);
        log.warn('[peer-task] reconnect recovery deferred', {
          event: 'peer.task.recovery.deferred',
          taskId: task.taskId,
          centralTaskId: task.centralTaskId,
          requestId: task.requestId ?? task.submissionMessageId,
          correlationId: task.contextId,
          targetBotId: botAppId,
          conversationId: task.scopeId,
          ...errorLogFields(error),
        });
      }
    }
  }

  private async recoverTask(task: PeerTaskRecord): Promise<void> {
    if (
      task.state === TaskState.TASK_STATE_SUBMITTED &&
      task.admissionAttemptedAtMs === undefined
    ) {
      await this.attemptTaskDelivery(task);
      return;
    }
    if (task.state === TaskState.TASK_STATE_WORKING) {
      await this.probeWorkingTask(task);
      return;
    }
    if (
      task.state === TaskState.TASK_STATE_COMPLETED &&
      !task.resultTeamsMessageId
    ) {
      const completed = TaskCodec.fromJSON(JSON.parse(task.taskJson));
      const resultText = completed.artifacts
        .flatMap((artifact) => artifact.parts)
        .flatMap((part) =>
          part.content?.$case === 'text' ? [part.content.value] : [])
        .join('\n');
      await this.ensureTaskResultDisplay(task, resultText);
    }
  }

  private async attemptTaskDelivery(record: PeerTaskRecord): Promise<void> {
    const existing = this.taskAdmissionInFlight.get(record.taskId);
    if (existing) return existing;
    const operation = this.deliverTaskToRuntime(record);
    this.taskAdmissionInFlight.set(record.taskId, operation);
    try {
      await operation;
    } finally {
      if (this.taskAdmissionInFlight.get(record.taskId) === operation) {
        this.taskAdmissionInFlight.delete(record.taskId);
      }
    }
  }

  private async deliverTaskToRuntime(record: PeerTaskRecord): Promise<void> {
    await this.assertTrafficAllowed(record.targetBotId, 'receive', {
      operation: 'deliver-task', taskId: record.taskId, sourceBotId: record.senderBotId,
      targetBotId: record.targetBotId, conversationId: record.scopeId, requestId: record.requestId,
    });
    if (!record.inputText || !record.inputMessageJson) {
      const task = TaskCodec.fromJSON(JSON.parse(record.taskJson));
      task.status = { state: TaskState.TASK_STATE_FAILED, timestamp: new Date(this.now()).toISOString(),
        message: this.taskMessage(record.taskId, record.contextId, `${record.taskId}-content-unavailable`,
          'Task input content is unavailable; the task was not executed.') };
      const updated = await this.options.tasks.update(record.taskId, record.revision, {
        state: TaskState.TASK_STATE_FAILED, taskJson: JSON.stringify(TaskCodec.toJSON(task)), updatedAtMs: this.now(),
      }, record.targetBotId);
      if (updated) log.warn('[peer-task] input content unavailable', {
        event: 'peer.task.content-unavailable', taskId: record.taskId, decision: 'fail-without-execution',
      });
      return;
    }
    const socket = this.options.getSocket(record.targetBotId);
    if (!socket?.connected) return;
    const currentSocket = this.options.getSocket(record.targetBotId);
    if (!currentSocket?.connected || currentSocket.id !== socket.id) {
      throw new Error('runtime socket changed during task qualification');
    }
    const task = TaskCodec.fromJSON(JSON.parse(record.taskJson));
    task.status = {
      state: TaskState.TASK_STATE_WORKING,
      timestamp: new Date(this.now()).toISOString(),
      message: this.taskMessage(
        record.taskId,
        record.contextId,
        `${record.taskId}-working`,
        'The destination runtime is admitting the task.',
      ),
    };
    const working = await this.options.tasks.update(record.taskId, record.revision, {
      taskJson: JSON.stringify(TaskCodec.toJSON(task)),
      state: TaskState.TASK_STATE_WORKING,
      updatedAtMs: this.now(),
      admissionAttemptedAtMs: this.now(),
    }, record.targetBotId);
    if (!working) return;
    await new Promise<void>((resolve, reject) => {
      const timer = setTimeout(
        () => reject(new Error('runtime task admission acknowledgement timed out')),
        30_000,
      );
      socket.emit('peerTask', {
        type: 'peerTask',
        taskId: record.taskId,
        centralTaskId: record.centralTaskId,
        messageId: record.submissionMessageId,
        requestId: record.requestId ?? record.submissionMessageId,
        contextId: record.contextId,
        conversationId: record.scopeId,
        senderBotId: record.senderBotId,
        ...(record.senderOwnerOid ? { senderOwnerOid: record.senderOwnerOid } : {}),
        targetBotId: record.targetBotId,
        text: record.inputText,
      } satisfies PeerTaskEvent, (result: { ok?: unknown; error?: unknown }) => {
        clearTimeout(timer);
        if (result?.ok === true) resolve();
        else reject(new Error(
          typeof result?.error === 'string' ? result.error : 'runtime rejected peer task',
        ));
      });
    });
    log.info('[peer-task] delivered to runtime', {
      event: 'peer.task.runtime-admission.succeeded',
      taskId: record.taskId,
      centralTaskId: record.centralTaskId,
      requestId: record.requestId ?? record.submissionMessageId,
      correlationId: record.contextId,
      sourceBotId: record.senderBotId,
      targetBotId: record.targetBotId,
      conversationId: record.scopeId,
      taskState: 'TASK_STATE_WORKING',
    });
  }

  private async probeWorkingTask(record: PeerTaskRecord): Promise<void> {
    await this.assertTrafficAllowed(record.targetBotId, 'receive', {
      operation: 'probe-task', taskId: record.taskId, sourceBotId: record.senderBotId,
      targetBotId: record.targetBotId, conversationId: record.scopeId, requestId: record.requestId,
    });
    const socket = this.options.getSocket(record.targetBotId);
    if (!socket?.connected) return;
    const known = await new Promise<boolean>((resolve) => {
      const timer = setTimeout(() => resolve(false), 10_000);
      socket.emit(
        'peerTaskProbe',
        { taskId: record.taskId } satisfies PeerTaskProbeRequest,
        (result: { known?: unknown }) => {
          clearTimeout(timer);
          resolve(result?.known === true);
        },
      );
    });
    if (known) return;
    const task = TaskCodec.fromJSON(JSON.parse(record.taskJson));
    task.status = {
      state: TaskState.TASK_STATE_FAILED,
      timestamp: new Date(this.now()).toISOString(),
      message: this.taskMessage(
        record.taskId,
        record.contextId,
        `${record.taskId}-runtime-lost`,
        'The executing runtime restarted before completion; the task was not re-executed.',
      ),
    };
    await this.options.tasks.update(record.taskId, record.revision, {
      taskJson: JSON.stringify(TaskCodec.toJSON(task)),
      state: TaskState.TASK_STATE_FAILED,
      updatedAtMs: this.now(),
    }, record.targetBotId);
    log.warn('[peer-task] working task runtime lost', {
      event: 'peer.task.runtime-lost',
      taskId: record.taskId,
      targetBotId: record.targetBotId,
      decision: 'fail-without-reexecution',
    });
  }

  private async attemptDelivery(record: PeerInboxRecord): Promise<void> {
    const key = `${record.targetBotId}\0${record.messageId}`;
    if (this.deliveryInFlight.has(key)) return;
    this.deliveryInFlight.add(key);
    try {
      await this.deliverRecord(record);
    } finally {
      this.deliveryInFlight.delete(key);
    }
  }

  private clearDeliveryRetry(record: PeerInboxRecord): void {
    const key = `${record.targetBotId}\0${record.messageId}`;
    const timer = this.deliveryRetryTimers.get(key);
    if (timer) clearTimeout(timer);
    this.deliveryRetryTimers.delete(key);
  }

  private expireDelivery(record: PeerInboxRecord): boolean {
    if (!Number.isFinite(record.receivedAtMs) || record.receivedAtMs < 0) {
      throw new Error('Invalid peer inbox receivedAtMs');
    }
    const now = this.now();
    if (now - record.receivedAtMs < PEER_MESSAGE_DELIVERY_WINDOW_MS) return false;
    this.clearDeliveryRetry(record);
    log.warn('[peer] pending laptop delivery expired', {
      event: 'peer.runtime.delivery.expired',
      messageId: record.messageId,
      sourceBotId: record.senderBotId,
      targetBotId: record.targetBotId,
      conversationId: record.scopeId,
      requestId: record.requestId ?? record.messageId,
      correlationId: record.contextId,
      receivedAtMs: record.receivedAtMs,
      ageMs: now - record.receivedAtMs,
      windowMs: PEER_MESSAGE_DELIVERY_WINDOW_MS,
      backendState: 'expired',
      decision: 'expire-without-delivery',
    });
    return true;
  }

  private async deliverRecord(record: PeerInboxRecord): Promise<void> {
    if (this.expireDelivery(record)) return;
    if (!record.messageJson) {
      this.clearDeliveryRetry(record);
      log.warn('[peer] message content unavailable', {
        event: 'peer.runtime.content-unavailable', messageId: record.messageId, decision: 'do-not-replay',
      });
      return;
    }
    await this.assertTrafficAllowed(record.targetBotId, 'receive', {
      operation: 'deliver-message', peerMessageId: record.messageId, sourceBotId: record.senderBotId,
      targetBotId: record.targetBotId, conversationId: record.scopeId, requestId: record.requestId,
    });
    const message = MessageCodec.fromJSON(JSON.parse(record.messageJson));
    const conversationId = peerDeliveryConversation(record.scopeId, message.metadata);
    const isChannel = peerScopeId(conversationId).endsWith('@thread.tacv2');
    const channelContext = isChannel
      ? this.options.deliveryContext?.(record.targetBotId, conversationId) : undefined;
    if (isChannel && !channelContext) throw new Error('Trusted channel delivery context is unavailable');
    const deliveryStartedAtMs = this.now();
    const logContext = {
      peerMessageId: record.messageId,
      requestId: record.requestId ?? record.messageId,
      correlationId: record.contextId,
      sourceBotId: record.senderBotId,
      targetBotId: record.targetBotId,
      conversationId: record.scopeId,
    };
    const before = this.options.getSocket(record.targetBotId);
    if (!before?.connected) {
      log.info('[peer] runtime delivery skipped', {
        event: 'peer.runtime.delivery.skipped',
        ...logContext,
        decision: 'defer',
        reason: 'runtime-disconnected',
      });
      return;
    }
    log.info('[peer] runtime delivery started', {
      event: 'peer.runtime.delivery.started',
      ...logContext,
    });
    const current = this.options.getSocket(record.targetBotId);
    if (!current?.connected || current.id !== before.id) return;
    // Policy reads can span the deadline; never begin a late socket emission.
    if (this.expireDelivery(record)) return;
    await new Promise<void>((resolve, reject) => {
      const timer = setTimeout(
        () => reject(new Error('laptop durable-admission acknowledgement timed out')),
        30_000,
      );
      current.emit('peerMessage', {
        type: 'peerMessage',
        messageId: record.messageId,
        contextId: record.contextId,
        conversationId,
        ...(channelContext ? { channelContext } : {}),
        senderBotId: record.senderBotId,
        ...(record.senderOwnerOid ? { senderOwnerOid: record.senderOwnerOid } : {}),
        targetBotId: record.targetBotId,
        requestId: record.requestId ?? record.messageId,
        text: record.text,
        message: JSON.parse(record.messageJson),
        ...(record.replyTo ? { replyTo: record.replyTo } : {}),
        ...(record.teamsMessageId ? { teamsMessageId: record.teamsMessageId } : {}),
      } satisfies PeerMessageEvent, (result: { ok?: unknown; error?: unknown }) => {
        clearTimeout(timer);
        if (result?.ok === true) resolve();
        else reject(new Error(
          typeof result?.error === 'string' ? result.error : 'laptop rejected peer message',
        ));
      });
    });
    await this.options.inbox.markEmitted(
      record.targetBotId,
      record.messageId,
      this.now(),
    );
    this.clearDeliveryRetry(record);
    log.info('[peer] delivered to laptop', {
      messageId: record.messageId,
      sourceBotId: record.senderBotId,
      targetBotId: record.targetBotId,
      conversationId: record.scopeId,
      requestId: record.requestId ?? record.messageId,
      correlationId: record.contextId,
      event: 'peer.runtime.delivery.succeeded',
      backendState: 'runtime-admitted',
      latencyMs: this.now() - deliveryStartedAtMs,
    });
  }

  private scheduleDeliveryRetry(record: PeerInboxRecord, attempt: number): void {
    const key = `${record.targetBotId}\0${record.messageId}`;
    if (this.deliveryRetryTimers.has(key)) return;
    const delayMs = Math.min(60_000, 1_000 * 2 ** Math.min(attempt - 1, 6));
    const timer = setTimeout(() => {
      this.deliveryRetryTimers.delete(key);
      void (async () => {
        const latest = await this.options.inbox.get(record.targetBotId, record.messageId);
        if (!latest || latest.emittedAtMs !== undefined) return;
        await this.attemptDelivery(latest);
      })().catch((error) => {
        this.scheduleDeliveryRetry(record, attempt + 1);
        log.warn('[peer] pending laptop delivery retry failed', {
          messageId: record.messageId,
          targetBotId: record.targetBotId,
          attempt,
          nextDelayMs: Math.min(60_000, delayMs * 2),
          requestId: record.requestId ?? record.messageId,
          correlationId: record.contextId,
          event: 'peer.runtime.delivery.retry-failed',
          ...errorLogFields(error),
        });
      });
    }, delayMs);
    timer.unref();
    this.deliveryRetryTimers.set(key, timer);
  }

  private scheduleTaskRecovery(taskId: string, attempt: number, targetBotId?: string): void {
    if (this.taskRetryTimers.has(taskId)) return;
    const delayMs = Math.min(60_000, 1_000 * 2 ** Math.min(attempt - 1, 6));
    const timer = setTimeout(() => {
      this.taskRetryTimers.delete(taskId);
      void (async () => {
        const latest = await this.options.tasks.get(taskId, targetBotId);
        if (!latest) return;
        await this.recoverTask(latest);
      })().catch((error) => {
        this.scheduleTaskRecovery(taskId, attempt + 1, targetBotId);
        log.warn('[peer-task] durable recovery retry failed', {
          event: 'peer.task.recovery.retry-failed',
          taskId,
          attempt,
          nextDelayMs: Math.min(60_000, delayMs * 2),
          ...errorLogFields(error),
        });
      });
    }, delayMs);
    timer.unref();
    this.taskRetryTimers.set(taskId, timer);
  }

  private clearTaskRecovery(taskId: string): void {
    const timer = this.taskRetryTimers.get(taskId);
    if (timer) clearTimeout(timer);
    this.taskRetryTimers.delete(taskId);
  }
}
