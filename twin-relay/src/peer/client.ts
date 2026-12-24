// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import {
  TaskState,
  type AgentCard,
  type ListTasksResponse,
  type Message,
  type SendMessageRequest,
  type Task,
} from '@a2a-js/sdk';
import {
  ClientFactory,
  JsonRpcTransportFactory,
  createAuthenticatingFetchWithRetry,
} from '@a2a-js/sdk/client';
import {
  DefaultAzureCredential,
  ManagedIdentityCredential,
} from '@azure/identity';
import type {
  PeerCentralClient,
  PeerDirectoryEntry,
  PeerMembership,
  PeerCapabilityCard,
  PeerCapabilityCardRecord,
  PeerRouting,
} from './types.js';
import { log } from '../shared/log.js';
import { networkDiagnostics, traceNetworkOperation } from '../shared/network-diagnostics.js';
import { PEER_CONVERSATION_ID } from './addressing.js';

export const PEER_ROUTING_METADATA = {
  senderBotId: 'twin.peer.senderBotId',
  senderOwnerOid: 'twin.peer.senderOwnerOid',
  targetBotId: 'twin.peer.targetBotId',
  scopeId: 'twin.peer.scopeId',
  requestId: 'twin.peer.requestId',
  centralTaskId: 'twin.peer.centralTaskId',
} as const;

export const PEER_MESSAGE_METADATA = {
  conversationId: PEER_CONVERSATION_ID,
  legacyHop: 'twin.peer.hop',
  replyTo: 'twin.peer.replyTo',
  teamsMessageId: 'twin.peer.teamsMessageId',
} as const;
const REQUEST_TIMEOUT_MS = 20_000;

interface AccessTokenCredential {
  getToken(scopes: string | string[]): Promise<{ token: string } | null>;
}

function credentialScope(audience: string): string {
  return audience.endsWith('/.default')
    ? audience
    : `${audience.replace(/\/$/, '')}/.default`;
}

export function createPeerCredential(
  uamiClientId: string,
  systemAssigned = false,
): DefaultAzureCredential | ManagedIdentityCredential {
  if (systemAssigned) return new ManagedIdentityCredential();
  return uamiClientId
    ? new ManagedIdentityCredential(uamiClientId)
    : new DefaultAzureCredential();
}

export class A2APeerCentralClient implements PeerCentralClient {
  private readonly authenticatedFetch: typeof fetch;
  private readonly a2aClient: ReturnType<ClientFactory['createFromAgentCard']>;

  constructor(
    private readonly baseUrl: string,
    credential: AccessTokenCredential,
    audience: string,
  ) {
    const scope = credentialScope(audience);
    const bearerHeaders = async (): Promise<Record<string, string>> => {
      const token = await traceNetworkOperation('peer_token', 'getToken', async () => {
        const result = await credential.getToken(scope);
        if (!result) throw new Error('managed identity did not return a peer token');
        return result.token;
      });
      return { Authorization: `Bearer ${token}` };
    };
    const deadlineFetch: typeof fetch = (input, init = {}) => {
      const action = () => fetch(input, {
        ...init,
        signal: init.signal ?? AbortSignal.timeout(REQUEST_TIMEOUT_MS),
      });
      const context = networkDiagnostics.getStore();
      if (!context || context.finished) return action();
      const url = new URL(typeof input === 'string' ? input : input instanceof URL ? input.href : input.url);
      const operation = url.pathname.replace(/(\/bots\/)[^/]+/g, '$1{botId}')
        .replace(/(\/scopes\/)[^/]+/g, '$1{scopeId}');
      const fields: Record<string, unknown> = {
        method: init.method ?? (input instanceof Request ? input.method : 'GET'), targetOrigin: url.origin,
      };
      return traceNetworkOperation('peer_http', operation, async () => {
        const response = await action();
        fields.statusCode = response.status;
        return response;
      }, fields);
    };
    this.authenticatedFetch = createAuthenticatingFetchWithRetry(deadlineFetch, {
      headers: bearerHeaders,
      shouldRetryWithHeaders: async (_request, response) =>
        response.status === 401 || response.status === 403
          ? bearerHeaders()
          : undefined,
    });
    const card: AgentCard = {
      name: 'Twin Peer Service',
      description: 'Scope-bound Twin peer routing.',
      supportedInterfaces: [{
        url: `${baseUrl}/a2a`,
        protocolBinding: 'JSONRPC',
        protocolVersion: '1.0',
        tenant: '',
      }],
      provider: undefined,
      version: '1.0.0',
      capabilities: { extensions: [] },
      securitySchemes: {},
      securityRequirements: [],
      defaultInputModes: ['text/plain'],
      defaultOutputModes: ['text/plain'],
      skills: [],
      signatures: [],
    };
    this.a2aClient = new ClientFactory({
      transports: [new JsonRpcTransportFactory({ fetchImpl: this.authenticatedFetch })],
      preferredTransports: ['JSONRPC'],
    }).createFromAgentCard(card);
  }

  async registerBot(input: {
    botId: string;
    homeRelayUrl: string;
    displayName: string;
    ownerOid?: string;
    iconUrl?: string;
    acceptPeerMessages?: boolean;
  }): Promise<void> {
    await this.request(`/v1/bots/${encodeURIComponent(input.botId)}`, {
      method: 'PUT',
      body: JSON.stringify({
        homeRelayUrl: input.homeRelayUrl,
        displayName: input.displayName,
        ...(input.ownerOid ? { ownerOid: input.ownerOid } : {}),
        ...(input.iconUrl ? { iconUrl: input.iconUrl } : {}),
        ...(typeof input.acceptPeerMessages === 'boolean'
          ? { acceptPeerMessages: input.acceptPeerMessages } : {}),
      }),
    });
  }

  async getReception(botId: string): Promise<boolean> {
    const response = await this.request(`/v1/bots/${encodeURIComponent(botId)}/reception`);
    const body = await response.json() as { enabled?: unknown };
    if (typeof body.enabled !== 'boolean') throw new Error('Peer returned invalid reception preference');
    return body.enabled;
  }

  async setReception(botId: string, enabled: boolean, automatic = false): Promise<boolean> {
    const response = await this.request(`/v1/bots/${encodeURIComponent(botId)}/reception`, {
      method: 'PUT', body: JSON.stringify({ enabled, ...(automatic ? { automatic: true } : {}) }),
    });
    const body = await response.json() as { enabled?: unknown };
    if (typeof body.enabled !== 'boolean') throw new Error('Peer returned invalid reception preference');
    return body.enabled;
  }

  async reportParticipation(botId: string, scopeId: string): Promise<void> {
    await this.request('/v1/participation', {
      method: 'PUT',
      body: JSON.stringify({ botId, scopeId, active: true }),
    });
  }

  async listPeers(botId: string, scopeId: string, includePresence = false): Promise<PeerDirectoryEntry[]> {
    const query = new URLSearchParams({ botId, scopeId, includePresence: String(includePresence) });
    const response = await this.request(`/v1/peers?${query}`);
    const body = await response.json() as { peers?: unknown };
    if (!Array.isArray(body.peers)) throw new Error('peer directory returned an invalid response');
    return body.peers.map((value) => {
      if (!value || typeof value !== 'object' || Array.isArray(value)) {
        throw new Error('peer directory returned an invalid entry');
      }
      const peer = value as Record<string, unknown>;
      if (
        typeof peer.botId !== 'string'
        || typeof peer.displayName !== 'string'
        || peer.online !== undefined && peer.online !== null && typeof peer.online !== 'boolean'
        || peer.iconUrl !== undefined && typeof peer.iconUrl !== 'string'
        || peer.sameOwner !== undefined && typeof peer.sameOwner !== 'boolean'
        || peer.homePortalUrl !== undefined && (typeof peer.homePortalUrl !== 'string'
          || !URL.canParse(peer.homePortalUrl) || !/^https?:\/\//i.test(peer.homePortalUrl))
        || peer.acceptPeerMessages !== undefined && typeof peer.acceptPeerMessages !== 'boolean'
      ) {
        throw new Error('peer directory returned an invalid entry');
      }
      return {
        botId: peer.botId.toLowerCase(),
        displayName: peer.displayName,
        online: typeof peer.online === 'boolean' ? peer.online : null,
        ...(typeof peer.sameOwner === 'boolean' ? { sameOwner: peer.sameOwner } : {}),
        ...(typeof peer.homePortalUrl === 'string' ? { homePortalUrl: peer.homePortalUrl } : {}),
        ...(typeof peer.acceptPeerMessages === 'boolean' ? { acceptPeerMessages: peer.acceptPeerMessages } : {}),
        ...(peer.iconUrl ? { iconUrl: peer.iconUrl as string } : {}),
        ...(peer.capabilityCard
          ? { capabilityCard: this.parseCapabilityCard(peer.capabilityCard) }
          : {}),
      };
    });
  }

  async listMemberships(botId: string): Promise<PeerMembership[]> {
    const response = await this.request(
      `/v1/bots/${encodeURIComponent(botId)}/memberships`,
    );
    const body = await response.json() as { memberships?: unknown };
    if (!Array.isArray(body.memberships)) {
      throw new Error('peer directory returned invalid memberships');
    }

    return body.memberships.map((value) => {
      if (!value || typeof value !== 'object' || Array.isArray(value)) {
        throw new Error('peer directory returned an invalid membership');
      }
      const membership = value as Record<string, unknown>;
      if (
        typeof membership.botId !== 'string'
        || typeof membership.scopeId !== 'string'
        || typeof membership.reportedAt !== 'string'
        || typeof membership.current !== 'boolean'
        || membership.displayNameOverride !== undefined
          && typeof membership.displayNameOverride !== 'string'
      ) {
        throw new Error('peer directory returned an invalid membership');
      }
      let channelMetadata: PeerMembership['channelMetadata'];
      if (membership.channelMetadata !== undefined) {
        const names = membership.channelMetadata as Record<string, unknown>;
        if (!names || typeof names !== 'object' || names.channelId !== membership.scopeId
          || typeof names.teamId !== 'string'
          || !(names.teamName === null || typeof names.teamName === 'string')
          || !(names.channelName === null || typeof names.channelName === 'string')
          || !['available', 'default', 'missing'].includes(String(names.channelNameStatus))) {
          throw new Error('peer returned invalid channel metadata');
        }
        channelMetadata = {
          teamId: names.teamId, teamName: names.teamName, channelId: membership.scopeId,
          channelName: names.channelName,
          channelNameStatus: names.channelNameStatus as NonNullable<PeerMembership['channelMetadata']>['channelNameStatus'],
        };
      }
      return {
        botId: membership.botId.toLowerCase(),
        scopeId: membership.scopeId,
        reportedAt: membership.reportedAt,
        current: membership.current,
        ...(channelMetadata ? { channelMetadata } : {}),
        ...(membership.displayNameOverride
          ? { displayNameOverride: membership.displayNameOverride }
          : {}),
      };
    });
  }

  async setScopeDisplayName(
    botId: string,
    scopeId: string,
    displayName: string,
  ): Promise<{ scopeId: string; displayName: string; updatedAt: string }> {
    const response = await this.request(
      `/v1/bots/${encodeURIComponent(botId)}/scopes/${encodeURIComponent(scopeId)}/display-name`,
      { method: 'PUT', body: JSON.stringify({ displayName }) },
    );
    const body = await response.json() as Record<string, unknown>;
    if (
      body.scopeId !== scopeId
      || typeof body.displayName !== 'string'
      || typeof body.updatedAt !== 'string'
    ) {
      throw new Error('peer returned invalid scope display-name metadata');
    }
    return {
      scopeId,
      displayName: body.displayName,
      updatedAt: body.updatedAt,
    };
  }

  async getCapabilityCard(botId: string): Promise<PeerCapabilityCardRecord | undefined> {
    const response = await this.request(
      `/v1/bots/${encodeURIComponent(botId)}/capability-card`,
      {},
      [404],
    );
    if (response.status === 404) return undefined;
    const body = await response.json() as { capabilityCard?: unknown };
    return this.parseCapabilityCardRecord(body.capabilityCard);
  }

  async setCapabilityCard(
    botId: string,
    input: {
      expectedVersion: number;
      capabilities: string[];
      interests: string[];
      availability: PeerCapabilityCardRecord['availability'];
      published: boolean;
    },
  ): Promise<PeerCapabilityCardRecord> {
    const response = await this.request(
      `/v1/bots/${encodeURIComponent(botId)}/capability-card`,
      { method: 'PUT', body: JSON.stringify(input) },
    );
    const body = await response.json() as { capabilityCard?: unknown };
    return this.parseCapabilityCardRecord(body.capabilityCard);
  }

  async migrateCapabilityCard(
    botId: string,
    card: PeerCapabilityCardRecord,
  ): Promise<{ capabilityCard: PeerCapabilityCardRecord; imported: boolean }> {
    const response = await this.request(
      `/v1/bots/${encodeURIComponent(botId)}/capability-card/migration`,
      { method: 'PUT', body: JSON.stringify({ capabilityCard: card }) },
    );
    const body = await response.json() as { capabilityCard?: unknown; imported?: unknown };
    if (typeof body.imported !== 'boolean') {
      throw new Error('peer returned an invalid capability card migration result');
    }
    return {
      capabilityCard: this.parseCapabilityCardRecord(body.capabilityCard),
      imported: body.imported,
    };
  }

  async sendMessage(message: Message, routing: PeerRouting): Promise<Message> {
    const startedAtMs = Date.now();
    const logContext = {
      peerMessageId: message.messageId,
      requestId: routing.requestId ?? message.messageId,
      correlationId: message.contextId || undefined,
      sourceBotId: routing.senderBotId,
      targetBotId: routing.targetBotId,
      conversationId: routing.scopeId,
      targetOrigin: new URL(this.baseUrl).origin,
    };
    log.info('[peer] central HTTP attempt started', {
      event: 'peer.central-http.attempt.started',
      ...logContext,
    });
    const request: SendMessageRequest = {
      tenant: '',
      message,
      configuration: undefined,
      metadata: {
        [PEER_ROUTING_METADATA.senderBotId]: routing.senderBotId,
        [PEER_ROUTING_METADATA.targetBotId]: routing.targetBotId,
        [PEER_ROUTING_METADATA.scopeId]: routing.scopeId,
        ...(routing.requestId
          ? { [PEER_ROUTING_METADATA.requestId]: routing.requestId }
          : {}),
      },
    };
    try {
      const result = await (await this.a2aClient).sendMessage(request);
      if (!('messageId' in result)) {
        throw new Error('peer returned a Task; immediate Message acknowledgement required');
      }

      log.info('[peer] central HTTP attempt succeeded', {
        event: 'peer.central-http.attempt.succeeded',
        ...logContext,
        backendState: 'accepted',
        latencyMs: Date.now() - startedAtMs,
      });
      return result;
    } catch (error) {
      log.error('[peer] central HTTP attempt failed', {
        event: 'peer.central-http.attempt.failed',
        ...logContext,
        backendState: 'failed',
        latencyMs: Date.now() - startedAtMs,
        errorClass: error instanceof Error ? error.name : 'UnknownError',
        errorMessage: error instanceof Error ? error.message : String(error),
        ...(error instanceof Error && error.stack
          ? { errorStack: error.stack.slice(0, 8_192) }
          : {}),
      });
      throw error;
    }
  }

  async startTask(message: Message, routing: PeerRouting): Promise<Task> {
    const request: SendMessageRequest = {
      tenant: '',
      message,
      configuration: {
        acceptedOutputModes: ['text/plain'],
        taskPushNotificationConfig: undefined,
        historyLength: 20,
        returnImmediately: true,
      },
      metadata: {
        [PEER_ROUTING_METADATA.senderBotId]: routing.senderBotId,
        [PEER_ROUTING_METADATA.targetBotId]: routing.targetBotId,
        [PEER_ROUTING_METADATA.scopeId]: routing.scopeId,
        ...(routing.requestId
          ? { [PEER_ROUTING_METADATA.requestId]: routing.requestId }
          : {}),
      },
    };
    const result = await (await this.a2aClient).sendMessage(request);
    if (!('id' in result)) {
      throw new Error('peer returned a Message; tracked Task required');
    }
    return result;
  }

  async getTask(taskId: string): Promise<Task> {
    return (await this.a2aClient).getTask({
      tenant: '',
      id: taskId,
      historyLength: 20,
    });
  }

  async listTasks(input: {
    contextId: string;
    pageSize?: number;
    pageToken?: string;
  }): Promise<ListTasksResponse> {
    return (await this.a2aClient).listTasks({
      tenant: '',
      contextId: input.contextId,
      status: TaskState.TASK_STATE_UNSPECIFIED,
      pageSize: input.pageSize,
      pageToken: input.pageToken ?? '',
      historyLength: 0,
      statusTimestampAfter: undefined,
      includeArtifacts: false,
    });
  }

  async cancelTask(
    taskId: string,
    routing: Pick<PeerRouting, 'senderBotId' | 'scopeId'>,
  ): Promise<Task> {
    return (await this.a2aClient).cancelTask({
      tenant: '',
      id: taskId,
      metadata: {
        [PEER_ROUTING_METADATA.senderBotId]: routing.senderBotId,
        [PEER_ROUTING_METADATA.scopeId]: routing.scopeId,
      },
    });
  }

  private parseCapabilityCard(value: unknown): PeerCapabilityCard {
    if (!value || typeof value !== 'object' || Array.isArray(value)) {
      throw new Error('peer directory returned an invalid capability card');
    }
    const card = value as Record<string, unknown>;
    if (
      !Array.isArray(card.capabilities)
      || !card.capabilities.every((item) => typeof item === 'string')
      || !Array.isArray(card.interests)
      || !card.interests.every((item) => typeof item === 'string')
      || !['available', 'limited', 'unavailable'].includes(String(card.availability))
      || !Number.isInteger(card.version)
      || typeof card.updatedAt !== 'string'
      || typeof card.publishedAt !== 'string'
    ) {
      throw new Error('peer directory returned an invalid capability card');
    }
    return {
      capabilities: card.capabilities as string[],
      interests: card.interests as string[],
      availability: card.availability as PeerCapabilityCard['availability'],
      version: Number(card.version),
      updatedAt: card.updatedAt,
      publishedAt: card.publishedAt,
    };
  }

  private parseCapabilityCardRecord(value: unknown): PeerCapabilityCardRecord {
    if (!value || typeof value !== 'object' || Array.isArray(value)) {
      throw new Error('peer returned an invalid authoritative capability card');
    }
    const card = value as Record<string, unknown>;
    if (
      !Array.isArray(card.capabilities)
      || !card.capabilities.every((item) => typeof item === 'string')
      || !Array.isArray(card.interests)
      || !card.interests.every((item) => typeof item === 'string')
      || !['available', 'limited', 'unavailable'].includes(String(card.availability))
      || typeof card.published !== 'boolean'
      || !Number.isInteger(card.version)
      || typeof card.updatedAt !== 'string'
      || (card.publishedAt !== undefined && typeof card.publishedAt !== 'string')
    ) {
      throw new Error('peer returned an invalid authoritative capability card');
    }
    return {
      capabilities: card.capabilities as string[],
      interests: card.interests as string[],
      availability: card.availability as PeerCapabilityCardRecord['availability'],
      published: card.published,
      version: Number(card.version),
      updatedAt: card.updatedAt,
      ...(typeof card.publishedAt === 'string' ? { publishedAt: card.publishedAt } : {}),
    };
  }

  private async request(
    path: string,
    init: RequestInit = {},
    allowedStatuses: readonly number[] = [],
  ): Promise<Response> {
    const headers = new Headers(init.headers);
    if (init.body !== undefined) headers.set('content-type', 'application/json');
    const response = await this.authenticatedFetch(`${this.baseUrl}${path}`, {
      ...init,
      headers,
    });
    if (!response.ok && !allowedStatuses.includes(response.status)) {
      const body = await response.text();
      throw new Error(`peer request failed with HTTP ${response.status}: ${body.slice(0, 300)}`);
    }
    return response;
  }
}
