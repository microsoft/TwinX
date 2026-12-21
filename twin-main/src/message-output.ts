// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Main-owned business output interfaces and data-only request/result types.
// Business callers depend on these narrow contracts instead of concrete RelayClient.

import type {
  ChatThreadTarget,
  DeleteActivityPayload,
  ReactActivityPayload,
  SendActivityPayload,
  SendOperationResult,
  UpdateActivityPayload,
} from '../../protocol/relay.js';

export type SendActivityRequest = Omit<SendActivityPayload, 'type' | 'requestId'>;
export type UpdateActivityRequest = Omit<UpdateActivityPayload, 'type' | 'requestId'>;
export type DeleteActivityRequest = Omit<DeleteActivityPayload, 'type' | 'requestId'>;
export type ReactActivityRequest = Omit<ReactActivityPayload, 'type' | 'requestId'>;

export interface SendTypingRequest {
  conversationId: string;
  serviceUrl: string;
  tenantId?: string;
  conversationName?: string;
  chatThread?: ChatThreadTarget;
}

export type MessageOutputResult = SendOperationResult;

/** Business output only; local runs collect these operations without a relay. */
export interface MessageOutput {
  sendActivity(request: SendActivityRequest): Promise<MessageOutputResult>;
  updateActivity(request: UpdateActivityRequest): Promise<MessageOutputResult>;
  deleteActivity(request: DeleteActivityRequest): Promise<MessageOutputResult>;
  sendTyping(request: SendTypingRequest): Promise<void>;
}

/** Narrow reaction output used by inbound reaction-ack handling. */
export interface ReactionOutput {
  reactActivity(request: ReactActivityRequest): Promise<MessageOutputResult>;
}
