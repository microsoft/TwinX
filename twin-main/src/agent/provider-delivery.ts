// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { createHash } from 'node:crypto';
import { z } from 'zod';
import type { ProviderDeliveriesRepo, ProviderDeliveryOperation, ProviderDeliveryState } from '../repo/provider-deliveries.js';
import { ProviderDeliveryError } from '../repo/provider-deliveries.js';
import { canonicalDeliveryJson, providerDeliveryActivity, ProviderDeliveryContentSchema,
  PROVIDER_DELIVERY_MAX_BYTES } from './provider-delivery-content.js';
import type { ToolProviderTurn, ToolProviderLog, ToolProviderActor } from './tool-providers.js';
import { isOwnerAuthorizationMessage } from './authorization-records.js';
import { scheduledAuthorizationContext, type ScheduledAuthorizationStores } from '../schedule/authorization.js';

const key = z.string().min(1).max(200);
const send = z.object({ operationKey: key, conversationId: z.string().min(1),
  content: ProviderDeliveryContentSchema }).strict();
const update = z.object({ operationKey: key, messageRef: z.string().min(1),
  expectedRevision: z.number().int().nonnegative(), content: ProviderDeliveryContentSchema }).strict();
const grantFields = {
  moduleSha256: z.string().regex(/^[a-f0-9]{64}$/),
  conversationIds: z.array(z.string().min(1)).min(1).max(100),
  operations: z.array(z.enum(['send', 'update', 'getReceipt'])).min(1).max(3),
};
export const ProviderDeliveryGrantSchema = z.discriminatedUnion('enabled', [
  z.object({ enabled: z.literal(false), ...z.object(grantFields).partial().shape }).strict(),
  z.object({ enabled: z.literal(true), ...grantFields }).strict(),
]);
export type ProviderDeliveryGrant = z.infer<typeof ProviderDeliveryGrantSchema>;
export type EnabledProviderDeliveryGrant = Extract<ProviderDeliveryGrant, { enabled: true }>;
export interface ProviderDeliveryReceipt {
  operationKey: string;
  operationId?: string;
  status: ProviderDeliveryState | 'not_found';
  reasonCode?: string;
  message?: { ref: string; nativeMessageId: string; conversationId: string; localRevision: number };
  /** The native send result does not acknowledge Peer forwarding or business completion. */
  peerStatus: 'not_reported';
}
export interface ProviderDelivery {
  capabilities(): Promise<{ version: 1; maxBytes: number; adaptiveCardVersions: readonly ['1.4'];
    destinations: readonly string[]; operations: readonly string[]; mentions: false; interactiveActions: false }>;
  send(input: z.infer<typeof send>): Promise<ProviderDeliveryReceipt>;
  update(input: z.infer<typeof update>): Promise<ProviderDeliveryReceipt>;
  getReceipt(input: { operationKey: string }): Promise<ProviderDeliveryReceipt>;
}

export function assertProviderDeliverySource(input: {
  turn: Readonly<ToolProviderTurn>; actor: ToolProviderActor | undefined;
  current: boolean; scheduleId?: string; stores: ScheduledAuthorizationStores;
}): void {
  const { turn, actor, stores } = input;
  const origin = turn.originEventId ? stores.events.get(turn.originEventId) : undefined;
  if (!input.current || !turn.originEventId || !actor || actor.turnId !== turn.originEventId
    || actor.source !== turn.source || actor.botId || origin?.conversationId !== turn.conversationId) {
    throw new ProviderDeliveryError('DELIVERY_SOURCE_REQUIRED');
  }
  if (actor.source === 'teams' && actor.aadId?.toLowerCase() === stores.ownerAadId.toLowerCase()
    && isOwnerAuthorizationMessage(origin, stores.ownerAadId, turn.conversationId)) return;
  if (actor.source === 'schedule' && input.scheduleId && origin.source === 'schedule'
    && origin.actorKind === 'system'
    && scheduledAuthorizationContext(stores, turn.conversationId, undefined, turn.originEventId)?.scheduleId === input.scheduleId) return;
  throw new ProviderDeliveryError('DELIVERY_SOURCE_REQUIRED');
}

export function createProviderDelivery(deps: {
  botAppId: string; providerId: string; turn: Readonly<ToolProviderTurn>; repo: ProviderDeliveriesRepo;
  isOpen(): boolean; assertAuthority(): void;
  readGrant(): Promise<EnabledProviderDeliveryGrant>;
  validateDestination(conversationId: string): void;
  admit(operation: ProviderDeliveryOperation, activity: Record<string, unknown>): void;
  review(operation: ProviderDeliveryOperation, activity: Record<string, unknown>): Promise<boolean>;
  deliver(operation: ProviderDeliveryOperation, activity: Record<string, unknown>):
    Promise<{ messageId?: string; error?: { code: string; message: string } }>;
  log: ToolProviderLog;
}): ProviderDelivery {
  const assertOpen = () => {
    if (!deps.isOpen()) throw new ProviderDeliveryError('DELIVERY_INVOCATION_CLOSED');
    deps.assertAuthority();
  };
  const grant = async (operation?: 'send' | 'update' | 'getReceipt', destinationId?: string) => {
    assertOpen();
    const value = await deps.readGrant();
    assertOpen();
    if (operation && !value.operations.includes(operation)
      || destinationId && !value.conversationIds.includes(destinationId)) {
      throw new ProviderDeliveryError('DELIVERY_NOT_GRANTED');
    }
    return value;
  };
  const receipt = (operationKey: string): ProviderDeliveryReceipt => {
    const operation = deps.repo.get(deps.botAppId, deps.providerId, operationKey);
    if (!operation) return { operationKey, status: 'not_found', reasonCode: 'NO_LOCAL_RECORD', peerStatus: 'not_reported' };
    const owner = deps.repo.owned(deps.botAppId, deps.providerId, operation.messageRef);
    return { operationKey, operationId: operation.id, status: operation.state,
      ...(operation.reasonCode ? { reasonCode: operation.reasonCode } : {}),
      ...(owner?.messageId ? { message: { ref: owner.id, nativeMessageId: owner.messageId,
        conversationId: owner.destinationId, localRevision: owner.messageRevision } } : {}),
      peerStatus: 'not_reported' };
  };
  const perform = async (action: 'send' | 'update', raw: unknown): Promise<ProviderDeliveryReceipt> => {
    assertOpen();
    const input = action === 'send' ? send.parse(raw) : update.parse(raw);
    const activity = providerDeliveryActivity(input.content);
    const requestJson = canonicalDeliveryJson({ action, operationKey: input.operationKey, activity,
      ...('conversationId' in input ? { conversationId: input.conversationId }
        : { messageRef: input.messageRef, expectedRevision: input.expectedRevision }) });
    const requestHash = createHash('sha256').update(requestJson).digest('hex');
    await grant(action);
    const existing = deps.repo.get(deps.botAppId, deps.providerId, input.operationKey);
    if (existing) {
      if (existing.requestHash !== requestHash) throw new ProviderDeliveryError('DELIVERY_KEY_CONFLICT');
      await grant(action, existing.destinationId);
      return receipt(input.operationKey);
    }
    const owner = 'messageRef' in input ? deps.repo.owned(deps.botAppId, deps.providerId, input.messageRef) : undefined;
    const destinationId = 'conversationId' in input ? input.conversationId : owner?.destinationId;
    if (!destinationId) throw new ProviderDeliveryError('DELIVERY_MESSAGE_NOT_OWNED');
    await grant(action, destinationId);
    deps.validateDestination(destinationId);
    const sourceEventId = deps.turn.originEventId;
    if (!sourceEventId) throw new ProviderDeliveryError('DELIVERY_SOURCE_REQUIRED');
    const admitted = deps.repo.begin({
      botAppId: deps.botAppId, providerId: deps.providerId, operationKey: input.operationKey,
      action, destinationId, requestHash, requestJson, sourceEventId,
      ...('messageRef' in input ? { messageRef: input.messageRef, expectedRevision: input.expectedRevision } : {}),
    }, operation => deps.admit(operation, activity));
    if (!admitted.created) return receipt(input.operationKey);
    const operation = admitted.operation;
    try {
      if (!await deps.review(operation, activity)) {
        throw new ProviderDeliveryError('DELIVERY_CONTENT_NOT_APPROVED');
      }
      await grant(action, destinationId);
      deps.validateDestination(destinationId);
      deps.repo.startDispatch(operation.id);
      const result = await deps.deliver(operation, activity);
      if (!result.error && result.messageId
        && (action === 'send' || result.messageId === operation.messageId)) {
        deps.repo.confirm(operation, result.messageId, input.content.text);
      } else {
        deps.log.warn('provider delivery outcome unknown', { operationId: operation.id,
          code: result.error?.code ?? 'NATIVE_CONFIRMATION_MISSING' });
      }
    } catch (error) {
      const code = error instanceof ProviderDeliveryError ? error.code : 'DELIVERY_OUTCOME_UNCONFIRMED';
      deps.repo.rejectBeforeDispatch(operation.id, code);
      deps.log.error('provider delivery failed', { operationId: operation.id, code,
        error: error instanceof Error ? error.stack : String(error) });
    }
    return receipt(input.operationKey);
  };
  return Object.freeze({
    async capabilities() {
      const value = await grant();
      return { version: 1 as const, maxBytes: PROVIDER_DELIVERY_MAX_BYTES,
        adaptiveCardVersions: ['1.4'] as const, destinations: [...value.conversationIds],
        operations: [...value.operations], mentions: false as const, interactiveActions: false as const };
    },
    send: (input: z.infer<typeof send>) => perform('send', input),
    update: (input: z.infer<typeof update>) => perform('update', input),
    async getReceipt(input: { operationKey: string }) {
      const { operationKey } = z.object({ operationKey: key }).strict().parse(input);
      await grant('getReceipt');
      const operation = deps.repo.get(deps.botAppId, deps.providerId, operationKey);
      await grant('getReceipt', operation?.destinationId);
      return receipt(operationKey);
    },
  });
}
