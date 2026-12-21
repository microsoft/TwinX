// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import type { Express } from 'express';
import { rateLimit } from 'express-rate-limit';
import type {
  AgentCard,
  CancelTaskRequest,
  DeleteTaskPushNotificationConfigRequest,
  GetExtendedAgentCardRequest,
  GetTaskPushNotificationConfigRequest,
  GetTaskRequest,
  ListTaskPushNotificationConfigsRequest,
  ListTaskPushNotificationConfigsResponse,
  ListTasksRequest,
  ListTasksResponse,
  Message,
  SendMessageRequest,
  StreamResponse,
  SubscribeToTaskRequest,
  Task,
  TaskPushNotificationConfig,
} from '@a2a-js/sdk';
import type {
  A2ARequestHandler,
  ServerCallContext,
} from '@a2a-js/sdk/server';
import { jsonRpcHandler } from '@a2a-js/sdk/server/express';
import {
  ExtendedAgentCardNotConfiguredError,
  RequestMalformedError,
  UnsupportedOperationError,
} from '@a2a-js/sdk/errors';
import {
  PeerBearerAuthenticator,
  peerPrincipal,
} from './auth.js';
import { PeerRelayService, PeerRequestError } from './service.js';
import { log } from '../shared/log.js';

export function createRelayPeerAgentCard(publicBaseUrl: string): AgentCard {
  return {
    name: 'Twin Relay Peer Inbox',
    description: 'Authenticated A2A Message ingress for one Twin relay.',
    supportedInterfaces: [{
      url: `${publicBaseUrl}/peer/a2a`,
      protocolBinding: 'JSONRPC',
      protocolVersion: '1.0',
      tenant: '',
    }],
    provider: undefined,
    version: '1.0.0',
    capabilities: {
      streaming: false,
      pushNotifications: false,
      extendedAgentCard: false,
      extensions: [],
    },
    securitySchemes: {
      entraBearer: {
        scheme: {
          $case: 'httpAuthSecurityScheme',
          value: {
            description: 'Microsoft Entra application bearer token.',
            scheme: 'Bearer',
            bearerFormat: 'JWT',
          },
        },
      },
    },
    securityRequirements: [{ schemes: { entraBearer: { list: [] } } }],
    defaultInputModes: ['text/plain'],
    defaultOutputModes: ['text/plain'],
    skills: [{
      id: 'peer-inbox',
      name: 'Peer inbox',
      description: 'Accepts a scope-qualified Twin peer Message.',
      tags: ['peer', 'teams'],
      examples: [],
      inputModes: ['text/plain'],
      outputModes: ['text/plain'],
      securityRequirements: [{ schemes: { entraBearer: { list: [] } } }],
    }, {
      id: 'peer-task-execution',
      name: 'Peer task execution',
      description: 'Admits and tracks a text Task executed by the bound Twin runtime.',
      tags: ['peer', 'teams', 'task'],
      examples: [],
      inputModes: ['text/plain'],
      outputModes: ['text/plain'],
      securityRequirements: [{ schemes: { entraBearer: { list: [] } } }],
    }],
    signatures: [],
  };
}

export class RelayPeerA2ARequestHandler implements A2ARequestHandler {
  constructor(
    private readonly card: AgentCard,
    private readonly service: PeerRelayService,
  ) {}

  async getAgentCard(): Promise<AgentCard> {
    return this.card;
  }

  async getAuthenticatedExtendedAgentCard(
    _params: GetExtendedAgentCardRequest,
    _context: ServerCallContext,
  ): Promise<AgentCard> {
    throw new ExtendedAgentCardNotConfiguredError();
  }

  async sendMessage(
    params: SendMessageRequest,
    context: ServerCallContext,
  ): Promise<Message | Task> {
    if (!context.user?.isAuthenticated || !context.user.userName) {
      throw new RequestMalformedError('authenticated peer identity is required');
    }
    try {
      return await this.service.acceptFromPeer(params, context.user.userName);
    } catch (error) {
      if (error instanceof PeerRequestError) {
        throw new RequestMalformedError(error.message);
      }
      throw error;
    }
  }

  async *sendMessageStream(
    _params: SendMessageRequest,
    _context: ServerCallContext,
  ): AsyncGenerator<StreamResponse, void, undefined> {
    throw new UnsupportedOperationError('streaming is not supported');
  }

  async getTask(
    params: GetTaskRequest,
    context: ServerCallContext,
  ): Promise<Task> {
    if (!context.user?.isAuthenticated || !context.user.userName) {
      throw new RequestMalformedError('authenticated peer identity is required');
    }
    try {
      return await this.service.getTaskForPeer(params.id, context.user.userName);
    } catch (error) {
      if (error instanceof PeerRequestError) {
        throw new RequestMalformedError(error.message);
      }
      throw error;
    }
  }

  async listTasks(
    _params: ListTasksRequest,
    _context: ServerCallContext,
  ): Promise<ListTasksResponse> {
    throw new UnsupportedOperationError('tasks are not supported');
  }

  async cancelTask(
    params: CancelTaskRequest,
    context: ServerCallContext,
  ): Promise<Task> {
    if (!context.user?.isAuthenticated || !context.user.userName) {
      throw new RequestMalformedError('authenticated peer identity is required');
    }
    try {
      return await this.service.cancelTaskForPeer(
        params.id,
        params.metadata,
        context.user.userName,
      );
    } catch (error) {
      if (error instanceof PeerRequestError) {
        throw new RequestMalformedError(error.message);
      }
      throw error;
    }
  }

  async createTaskPushNotificationConfig(
    _params: TaskPushNotificationConfig,
    _context: ServerCallContext,
  ): Promise<TaskPushNotificationConfig> {
    throw new UnsupportedOperationError('push notifications are not supported');
  }

  async getTaskPushNotificationConfig(
    _params: GetTaskPushNotificationConfigRequest,
    _context: ServerCallContext,
  ): Promise<TaskPushNotificationConfig> {
    throw new UnsupportedOperationError('push notifications are not supported');
  }

  async listTaskPushNotificationConfigs(
    _params: ListTaskPushNotificationConfigsRequest,
    _context: ServerCallContext,
  ): Promise<ListTaskPushNotificationConfigsResponse> {
    throw new UnsupportedOperationError('push notifications are not supported');
  }

  async deleteTaskPushNotificationConfig(
    _params: DeleteTaskPushNotificationConfigRequest,
    _context: ServerCallContext,
  ): Promise<void> {
    throw new UnsupportedOperationError('push notifications are not supported');
  }

  async *resubscribe(
    _params: SubscribeToTaskRequest,
    _context: ServerCallContext,
  ): AsyncGenerator<StreamResponse, void, undefined> {
    throw new UnsupportedOperationError('tasks are not supported');
  }
}

export function mountPeerA2ARoute(
  app: Express,
  authenticator: PeerBearerAuthenticator,
  service: PeerRelayService,
  publicBaseUrl: string,
): void {
  const handler = new RelayPeerA2ARequestHandler(
    createRelayPeerAgentCard(publicBaseUrl),
    service,
  );
  const peerRateLimit = rateLimit({
    windowMs: 60_000,
    limit: 600,
    standardHeaders: true,
    legacyHeaders: false,
    validate: false,
  });
  app.get('/peer/channel-metadata', peerRateLimit, authenticator.middleware, async (request, response) => {
    try {
      response.json(await service.getChannelMetadata(
        request.query.botId, request.query.scopeId, peerPrincipal(request).oid,
      ));
    } catch (error) {
      const status = error instanceof PeerRequestError
        ? error.code === 'BAD_REQUEST' ? 400
          : error.code === 'FORBIDDEN' ? 403
          : error.code === 'NOT_FOUND' ? 404
          : error.code === 'RATE_LIMITED' ? 429
          : 503
        : 500;
      if (status === 404 || status === 429) {
        log.info('[peer] channel metadata unavailable', {
          botId: request.query.botId, scopeId: request.query.scopeId,
          callerOid: peerPrincipal(request).oid, status, err: error instanceof Error ? error.message : String(error),
        });
      } else {
        log.warn('[peer] channel metadata query failed', {
          botId: request.query.botId, scopeId: request.query.scopeId,
          callerOid: peerPrincipal(request).oid, status, err: error instanceof Error ? error.stack : String(error),
        });
      }
      response.status(status).json({ error: 'Channel metadata unavailable' });
    }
  });
  app.post('/peer/membership/probe', peerRateLimit, authenticator.middleware, async (request, response) => {
    try {
      const belongs = await service.probeMembership(
        request.body?.botId, request.body?.scopeId, peerPrincipal(request).oid,
      );
      response.json({ belongs });
    } catch (error) {
      log.warn('[peer] membership probe denied', {
        event: 'peer.membership.probe.denied',
        botId: request.body?.botId,
        scopeId: request.body?.scopeId,
        callerOid: peerPrincipal(request).oid,
        err: error instanceof Error ? error.stack : String(error),
      });
      const status = error instanceof PeerRequestError
        ? error.code === 'BAD_REQUEST' ? 400 : error.code === 'FORBIDDEN' ? 403 : 503
        : 500;
      response.status(status).json({ error: 'membership probe denied' });
    }
  });
  app.get(
    '/peer/directory/bots/:botId',
    peerRateLimit,
    authenticator.middleware,
    async (request, response) => {
      try {
        response.json(await service.getDisplayMetadata(
          request.params.botId,
          request.query.scopeId,
          peerPrincipal(request).oid,
        ));
      } catch (error) {
        const status = error instanceof PeerRequestError
          ? error.code === 'FORBIDDEN' ? 403 : error.code === 'BAD_REQUEST' ? 400 : 503
          : 500;
        response.status(status).json({
          error: status === 500
            ? 'directory query failed'
            : error instanceof Error ? error.message : 'directory query failed',
        });
      }
    },
  );
  app.post('/peer/directory/bots', peerRateLimit, authenticator.middleware, async (request, response) => {
    try {
      const bots = await service.getDisplayMetadataBatch(
        request.body?.botIds, request.body?.scopeId, peerPrincipal(request).oid,
      );
      response.setHeader('Cache-Control', 'private, no-store');
      response.json({ bots });
    } catch (error) {
      const status = error instanceof PeerRequestError
        ? error.code === 'FORBIDDEN' ? 403 : error.code === 'BAD_REQUEST' ? 400 : 503
        : 500;
      response.status(status).json({ error: 'directory batch query failed' });
    }
  });
  app.use(
    '/peer/a2a',
    peerRateLimit,
    authenticator.middleware,
    jsonRpcHandler({
      requestHandler: handler,
      userBuilder: async (request) => ({
        isAuthenticated: true,
        userName: peerPrincipal(request).oid,
      }),
    }),
  );
}
