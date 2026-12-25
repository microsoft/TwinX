// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { TokenCredential } from '@azure/core-auth';
import {
  type AgentCard,
  type Message,
  type SendMessageRequest,
  type Task,
} from '@a2a-js/sdk';
import {
  ClientFactory,
  JsonRpcTransportFactory,
  createAuthenticatingFetchWithRetry,
} from '@a2a-js/sdk/client';
import { errorFields, peerLog } from './log.js';
import { ROUTING_METADATA } from './peer-service.js';
import { parseChannelMetadata } from './channel-metadata.js';
import type { RelayDeliveryClient, RelayDirectoryClient } from './types.js';

function credentialScope(audience: string): string {
  if (audience.endsWith('/.default')) return audience;
  return `${audience.replace(/\/$/, '')}/.default`;
}

const REQUEST_TIMEOUT_MS = 20_000;

export class A2ARelayDeliveryClient implements RelayDeliveryClient, RelayDirectoryClient {
  private readonly scope: string;

  constructor(
    private readonly credential: TokenCredential,
    relayAudience: string,
    private readonly sendOwnerOid = false,
  ) {
    this.scope = credentialScope(relayAudience);
  }

  private async bearerHeaders(): Promise<Record<string, string>> {
    const token = await this.credential.getToken(this.scope, {
      abortSignal: AbortSignal.timeout(REQUEST_TIMEOUT_MS),
    });
    if (!token) throw new Error('managed identity did not return a relay token');
    return { Authorization: `Bearer ${token.token}` };
  }

  private authenticatedFetch(): typeof fetch {
    const deadlineFetch: typeof fetch = (input, init = {}) => fetch(input, {
      ...init,
      signal: init.signal ?? AbortSignal.timeout(REQUEST_TIMEOUT_MS),
    });
    return createAuthenticatingFetchWithRetry(deadlineFetch, {
      headers: () => this.bearerHeaders(),
      shouldRetryWithHeaders: async (_request, response) =>
        response.status === 401 || response.status === 403
          ? this.bearerHeaders()
          : undefined,
    });
  }

  async send(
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
  ): Promise<void> {
    const startedAtMs = Date.now();
    const logContext = {
      messageId: message.messageId,
      requestId: routing.requestId ?? message.messageId,
      correlationId: message.contextId || undefined,
      senderBotId: routing.senderBotId,
      targetBotId: routing.targetBotId,
      scopeId: routing.scopeId,
      attemptNumber: routing.attemptNumber,
      targetOrigin: new URL(homeRelayUrl).origin,
    };
    peerLog.info('peer-delivery', 'relay-http.attempt.started', logContext);
    try {
    const authenticatedFetch = this.authenticatedFetch();
    const factory = new ClientFactory({
      transports: [
        new JsonRpcTransportFactory({ fetchImpl: authenticatedFetch }),
      ],
      preferredTransports: ['JSONRPC'],
    });
    const card: AgentCard = {
      name: 'Twin home relay',
      description: 'Registered Twin relay delivery endpoint.',
      supportedInterfaces: [
        {
          url: homeRelayUrl,
          protocolBinding: 'JSONRPC',
          protocolVersion: '1.0',
          tenant: '',
        },
      ],
      provider: undefined,
      version: '1.0.0',
      capabilities: { extensions: [] },
      securitySchemes: {},
      securityRequirements: [],
      defaultInputModes: ['text/plain', 'application/json'],
      defaultOutputModes: ['text/plain'],
      skills: [],
      signatures: [],
    };
    const client = await factory.createFromAgentCard(card);
    const request: SendMessageRequest = {
      tenant: '',
      message,
      configuration: undefined,
      metadata: {
        [ROUTING_METADATA.senderBotId]: routing.senderBotId,
        ...(this.sendOwnerOid && routing.senderOwnerOid ? { 'twin.peer.senderOwnerOid': routing.senderOwnerOid } : {}),
        [ROUTING_METADATA.targetBotId]: routing.targetBotId,
        [ROUTING_METADATA.scopeId]: routing.scopeId,
        ...(routing.requestId
          ? { [ROUTING_METADATA.requestId]: routing.requestId }
          : {}),
      },
    };
    const result = await client.sendMessage(request);
    if (!('messageId' in result)) {
      throw new Error('relay returned a Task; immediate Message acknowledgement required');
    }
      peerLog.info('peer-delivery', 'relay-http.attempt.succeeded', {
        ...logContext,
        backendState: 'accepted',
        latencyMs: Date.now() - startedAtMs,
      });
    } catch (error) {
      peerLog.error('peer-delivery', 'relay-http.attempt.failed', {
        ...logContext,
        backendState: 'failed',
        latencyMs: Date.now() - startedAtMs,
        ...errorFields(error),
      });
      throw error;
    }
  }

  async startTask(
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
    ): Promise<Task> {
      const client = await this.client(homeRelayUrl);
      const result = await client.sendMessage({
        tenant: '',
        message,
        configuration: {
          acceptedOutputModes: ['text/plain'],
          taskPushNotificationConfig: undefined,
          historyLength: undefined,
          returnImmediately: true,
        },
        metadata: {
          [ROUTING_METADATA.senderBotId]: routing.senderBotId,
          ...(this.sendOwnerOid && routing.senderOwnerOid ? { 'twin.peer.senderOwnerOid': routing.senderOwnerOid } : {}),
          [ROUTING_METADATA.targetBotId]: routing.targetBotId,
          [ROUTING_METADATA.scopeId]: routing.scopeId,
          [ROUTING_METADATA.requestId]: routing.requestId,
          [ROUTING_METADATA.centralTaskId]: routing.centralTaskId,
        },
      });
      if (!('id' in result)) {
        throw new Error('relay returned a Message; tracked Task required');
      }
      return result;
    }

  async getTask(homeRelayUrl: string, taskId: string): Promise<Task> {
      return (await this.client(homeRelayUrl)).getTask({
        tenant: '',
        id: taskId,
        historyLength: undefined,
      });
    }

  async cancelTask(
      homeRelayUrl: string,
      taskId: string,
      routing: {
        senderBotId: string;
        targetBotId: string;
        scopeId: string;
        centralTaskId: string;
      },
    ): Promise<Task> {
      return (await this.client(homeRelayUrl)).cancelTask({
        tenant: '',
        id: taskId,
        metadata: {
          [ROUTING_METADATA.senderBotId]: routing.senderBotId,
          [ROUTING_METADATA.targetBotId]: routing.targetBotId,
          [ROUTING_METADATA.scopeId]: routing.scopeId,
          [ROUTING_METADATA.centralTaskId]: routing.centralTaskId,
        },
      });
    }

  private async client(homeRelayUrl: string) {
      const authenticatedFetch = this.authenticatedFetch();
      const factory = new ClientFactory({
        transports: [
          new JsonRpcTransportFactory({ fetchImpl: authenticatedFetch }),
        ],
        preferredTransports: ['JSONRPC'],
      });
      const card: AgentCard = {
        name: 'Twin home relay',
        description: 'Registered Twin relay delivery endpoint.',
        supportedInterfaces: [
          {
            url: homeRelayUrl,
            protocolBinding: 'JSONRPC',
            protocolVersion: '1.0',
            tenant: '',
          },
        ],
        provider: undefined,
        version: '1.0.0',
        capabilities: { extensions: [] },
        securitySchemes: {},
        securityRequirements: [],
        defaultInputModes: ['text/plain', 'application/json'],
        defaultOutputModes: ['text/plain'],
        skills: [],
        signatures: [],
      };
      return factory.createFromAgentCard(card);
  }

  async getChannelMetadata(homeRelayUrl: string, botId: string, scopeId: string) {
    const endpoint = new URL('/peer/channel-metadata', homeRelayUrl);
    endpoint.search = new URLSearchParams({ botId, scopeId }).toString();
    const response = await this.authenticatedFetch()(endpoint);
    if (!response.ok) {
      throw Object.assign(new Error(`relay channel metadata failed with HTTP ${response.status}`), {
        status: response.status,
      });
    }
    return parseChannelMetadata(await response.json(), scopeId);
  }

  async probeMembership(homeRelayUrl: string, botId: string, scopeId: string): Promise<boolean> {
    const response = await this.authenticatedFetch()(new URL('/peer/membership/probe', homeRelayUrl), {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ botId, scopeId }),
    });
    if (!response.ok) throw new Error(`relay membership probe failed with HTTP ${response.status}`);
    const body = await response.json() as { belongs?: unknown };
    if (typeof body.belongs !== 'boolean') throw new Error('invalid relay membership response');
    return body.belongs;
  }

  async getDisplayMetadata(
    homeRelayUrl: string,
    botId: string,
    scopeId: string,
  ): Promise<{ botId: string; displayName: string; online?: boolean | null }> {
    const endpoint = new URL(
      `/peer/directory/bots/${encodeURIComponent(botId)}`,
      homeRelayUrl,
    );
    endpoint.searchParams.set('scopeId', scopeId);
    const response = await this.authenticatedFetch()(endpoint, {
      method: 'GET',
      headers: { Accept: 'application/json' },
      signal: AbortSignal.timeout(3_000),
    });
    if (!response.ok) {
      throw new Error(`relay directory query failed with HTTP ${response.status}`);
    }
    const body = await response.json() as Record<string, unknown>;
    if (body.botId !== botId || typeof body.displayName !== 'string'
      || (body.online !== undefined && body.online !== null && typeof body.online !== 'boolean')) {
      throw new Error('relay directory response is invalid');
    }
    return { botId, displayName: body.displayName,
      online: typeof body.online === 'boolean' ? body.online : null };
  }

  async getDisplayMetadataBatch(
    homeRelayUrl: string,
    botIds: string[],
    scopeId: string,
  ): Promise<Array<{ botId: string; online: boolean | null; status?: 'deprovisioned' }>> {
    const response = await this.authenticatedFetch()(new URL('/peer/directory/bots', homeRelayUrl), {
      method: 'POST',
      headers: { Accept: 'application/json', 'Content-Type': 'application/json' },
      body: JSON.stringify({ botIds, scopeId }),
      signal: AbortSignal.timeout(3_000),
    });
    if (!response.ok) {
      // Old relays deliberately stay unknown: never fall back to N single reads.
      throw new Error(`relay directory batch unavailable: HTTP ${response.status}`);
    }
    const body = await response.json() as { bots?: unknown } | null;
    if (!Array.isArray(body?.bots) || body.bots.length > botIds.length) {
      throw new Error('relay directory batch response is invalid');
    }
    const seen = new Set<string>();
    return body.bots.map(entry => {
      if (!entry || typeof entry !== 'object' || !botIds.includes(entry.botId)
        || seen.has(entry.botId)
        || (entry.online !== undefined && entry.online !== null && typeof entry.online !== 'boolean')
        || (entry.status !== undefined && entry.status !== 'deprovisioned')
        || (entry.status === 'deprovisioned' && entry.online !== null)) {
        throw new Error('relay directory batch entry is invalid');
      }
      seen.add(entry.botId);
      return {
        botId: entry.botId, online: typeof entry.online === 'boolean' ? entry.online : null,
        ...(entry.status === 'deprovisioned' ? { status: 'deprovisioned' as const } : {}),
      };
    });
  }
}
