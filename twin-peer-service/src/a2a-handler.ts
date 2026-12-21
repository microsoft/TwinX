// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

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
import {
  ExtendedAgentCardNotConfiguredError,
  RequestMalformedError,
  UnsupportedOperationError,
} from '@a2a-js/sdk/errors';
import { HttpError } from './errors.js';
import { PeerService } from './peer-service.js';

export function createAgentCard(
  publicUrl: string,
  tenantId: string,
): AgentCard {
  return {
    name: 'Twin Peer Service',
    description: 'Scope-bound routing between registered Twin bots.',
    supportedInterfaces: [
      {
        url: `${publicUrl}/a2a`,
        protocolBinding: 'JSONRPC',
        tenant: '',
        protocolVersion: '1.0',
      },
    ],
    provider: undefined,
    version: '0.1.0',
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
            description: `Microsoft Entra bearer token for tenant ${tenantId}`,
            scheme: 'Bearer',
            bearerFormat: 'JWT',
          },
        },
      },
    },
    securityRequirements: [{ schemes: { entraBearer: { list: [] } } }],
    defaultInputModes: ['text/plain'],
    defaultOutputModes: ['text/plain'],
    skills: [
      {
        id: 'peer-message-delivery',
        name: 'Peer message delivery',
        description: 'Accepts a Message for a peer in a shared scope.',
        tags: ['peer', 'teams', 'delivery'],
        examples: [],
        inputModes: ['text/plain'],
        outputModes: ['text/plain'],
        securityRequirements: [{ schemes: { entraBearer: { list: [] } } }],
      },
      {
        id: 'peer-long-task',
        name: 'Peer long-running task',
        description: 'Submits and tracks nonblocking text tasks executed by a qualified peer Twin.',
        tags: ['peer', 'teams', 'task'],
        examples: [],
        inputModes: ['text/plain'],
        outputModes: ['text/plain'],
        securityRequirements: [{ schemes: { entraBearer: { list: [] } } }],
      },
    ],
    signatures: [],
  };
}

export class PeerA2ARequestHandler implements A2ARequestHandler {
  constructor(
    private readonly card: AgentCard,
    private readonly service: PeerService,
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
    const relayOid = context.user?.userName;
    if (!context.user?.isAuthenticated || !relayOid) {
      throw new RequestMalformedError('authenticated relay identity is required');
    }
    try {
      return await this.service.acceptMessage(relayOid, params);
    } catch (error) {
      if (error instanceof HttpError) {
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
    const relayOid = context.user?.userName;
    if (!context.user?.isAuthenticated || !relayOid) {
      throw new RequestMalformedError('authenticated relay identity is required');
    }
    try {
      return await this.service.getTask(relayOid, params.id, params.historyLength);
    } catch (error) {
      if (error instanceof HttpError) throw new RequestMalformedError(error.message);
      throw error;
    }
  }

  async listTasks(
    params: ListTasksRequest,
    context: ServerCallContext,
  ): Promise<ListTasksResponse> {
    const relayOid = context.user?.userName;
    if (!context.user?.isAuthenticated || !relayOid) {
      throw new RequestMalformedError('authenticated relay identity is required');
    }
    try {
      return await this.service.listTasks(relayOid, params);
    } catch (error) {
      if (error instanceof HttpError) throw new RequestMalformedError(error.message);
      throw error;
    }
  }

  async cancelTask(
    params: CancelTaskRequest,
    context: ServerCallContext,
  ): Promise<Task> {
    const relayOid = context.user?.userName;
    if (!context.user?.isAuthenticated || !relayOid) {
      throw new RequestMalformedError('authenticated relay identity is required');
    }
    try {
      return await this.service.cancelTask(relayOid, params.id, params.metadata);
    } catch (error) {
      if (error instanceof HttpError) throw new RequestMalformedError(error.message);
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
    throw new UnsupportedOperationError('task streaming is not supported');
  }
}
