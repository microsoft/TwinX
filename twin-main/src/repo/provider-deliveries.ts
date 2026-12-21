// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { randomUUID } from 'node:crypto';
import type { Database } from 'better-sqlite3';
import { BotMessagesRepo } from './bot-messages.js';

export type ProviderDeliveryState = 'pending' | 'unknown' | 'confirmed' | 'not_sent';
export interface ProviderDeliveryOperation {
  id: string;
  botAppId: string;
  providerId: string;
  operationKey: string;
  action: 'send' | 'update';
  destinationId: string;
  requestHash: string;
  sourceEventId: string;
  state: ProviderDeliveryState;
  messageRef: string;
  messageId: string | null;
  revision: number;
  messageRevision: number;
  reasonCode: string | null;
}
const fields = `id, bot_app_id AS botAppId, provider_id AS providerId, operation_key AS operationKey,
  action, destination_id AS destinationId, request_hash AS requestHash, source_event_id AS sourceEventId,
  state, message_ref AS messageRef, message_id AS messageId, revision, message_revision AS messageRevision,
  reason_code AS reasonCode`;

export class ProviderDeliveryError extends Error {
  constructor(readonly code: string) { super(code); this.name = 'ProviderDeliveryError'; }
}

export class ProviderDeliveriesRepo {
  private readonly messages: BotMessagesRepo;
  constructor(private readonly db: Database) { this.messages = new BotMessagesRepo(db); }

  get(botAppId: string, providerId: string, operationKey: string): ProviderDeliveryOperation | undefined {
    return this.db.prepare(`SELECT ${fields} FROM provider_deliveries
      WHERE bot_app_id=? AND provider_id=? AND operation_key=?`)
      .get(botAppId, providerId, operationKey) as ProviderDeliveryOperation | undefined;
  }

  owned(botAppId: string, providerId: string, ref: string): ProviderDeliveryOperation | undefined {
    return this.db.prepare(`SELECT ${fields} FROM provider_deliveries
      WHERE id=? AND bot_app_id=? AND provider_id=? AND action='send' AND state='confirmed'`)
      .get(ref, botAppId, providerId) as ProviderDeliveryOperation | undefined;
  }

  ownsNativeMessage(messageId: string, destinationId: string): boolean {
    return !!this.db.prepare(`SELECT 1 FROM provider_deliveries
      WHERE action='send' AND state='confirmed' AND message_id=? AND destination_id=? LIMIT 1`)
      .get(messageId, destinationId);
  }

  begin(input: {
    botAppId: string; providerId: string; operationKey: string; action: 'send' | 'update';
    destinationId: string; requestHash: string; requestJson: string; sourceEventId: string;
    messageRef?: string; expectedRevision?: number;
  }, onAdmit: (operation: ProviderDeliveryOperation) => void): { operation: ProviderDeliveryOperation; created: boolean } {
    return this.db.transaction(() => {
      const existing = this.get(input.botAppId, input.providerId, input.operationKey);
      if (existing) {
        if (existing.requestHash !== input.requestHash) throw new ProviderDeliveryError('DELIVERY_KEY_CONFLICT');
        return { operation: existing, created: false };
      }
      const owner = input.action === 'update'
        ? this.owned(input.botAppId, input.providerId, input.messageRef ?? '') : undefined;
      if (input.action === 'update') {
        if (!owner || owner.destinationId !== input.destinationId) throw new ProviderDeliveryError('DELIVERY_MESSAGE_NOT_OWNED');
        if (this.db.prepare(`SELECT 1 FROM provider_deliveries WHERE message_ref=?
          AND action='update' AND state IN ('pending','unknown') LIMIT 1`).get(owner.id)) {
          throw new ProviderDeliveryError('DELIVERY_MESSAGE_UNCERTAIN');
        }
        if (owner.messageRevision !== input.expectedRevision) throw new ProviderDeliveryError('DELIVERY_REVISION_CONFLICT');
      }
      const id = `delivery_${randomUUID()}`;
      const operation: ProviderDeliveryOperation = {
        id, botAppId: input.botAppId, providerId: input.providerId, operationKey: input.operationKey,
        action: input.action, destinationId: input.destinationId, requestHash: input.requestHash,
        sourceEventId: input.sourceEventId, state: 'pending', messageRef: owner?.id ?? id,
        messageId: owner?.messageId ?? null, revision: owner ? owner.messageRevision + 1 : 0,
        messageRevision: owner?.messageRevision ?? 0, reasonCode: 'LOCAL_ADMISSION_ONLY',
      };
      this.db.prepare(`INSERT INTO provider_deliveries
        (id,bot_app_id,provider_id,operation_key,action,destination_id,request_hash,request_json,
          source_event_id,state,message_ref,message_id,revision,message_revision,reason_code,created_at)
        VALUES (@id,@botAppId,@providerId,@operationKey,@action,@destinationId,@requestHash,@requestJson,
          @sourceEventId,@state,@messageRef,@messageId,@revision,@messageRevision,@reasonCode,@createdAt)`)
        .run({ ...operation, requestJson: input.requestJson, createdAt: Date.now() });
      onAdmit(operation);
      return { operation, created: true };
    }).immediate();
  }

  startDispatch(id: string): void {
    const changed = this.db.prepare(`UPDATE provider_deliveries
      SET state='unknown',reason_code='NATIVE_CONFIRMATION_PENDING' WHERE id=? AND state='pending'`).run(id);
    if (changed.changes !== 1) throw new ProviderDeliveryError('DELIVERY_ALREADY_DISPATCHED');
  }

  rejectBeforeDispatch(id: string, reasonCode: string): void {
    this.db.prepare(`UPDATE provider_deliveries SET state='not_sent',reason_code=?
      WHERE id=? AND state='pending'`).run(reasonCode, id);
  }

  confirm(operation: ProviderDeliveryOperation, messageId: string, text: string): void {
    this.db.transaction(() => {
      const existingMessage = this.messages.getByMessageId(messageId);
      if (operation.action === 'send') {
        if (existingMessage && existingMessage.ref !== operation.id) {
          throw new ProviderDeliveryError('DELIVERY_OWNERSHIP_CONFLICT');
        }
        this.messages.record({ messageId, conversationId: operation.destinationId,
          replyEventId: operation.id, text, ref: operation.id });
      } else {
        const owner = this.owned(operation.botAppId, operation.providerId, operation.messageRef);
        if (!owner || owner.messageId !== messageId || existingMessage?.ref !== owner.id
          || owner.messageRevision !== operation.revision - 1) {
          throw new ProviderDeliveryError('DELIVERY_OWNERSHIP_CHANGED');
        }
        this.messages.recordEdit(messageId, text);
        this.db.prepare('UPDATE provider_deliveries SET message_revision=? WHERE id=?')
          .run(operation.revision, owner.id);
      }
      const changed = this.db.prepare(`UPDATE provider_deliveries
        SET state='confirmed',message_id=?,reason_code=NULL WHERE id=? AND state='unknown'`)
        .run(messageId, operation.id);
      if (changed.changes !== 1) throw new ProviderDeliveryError('DELIVERY_CONFIRMATION_CONFLICT');
    }).immediate();
  }
}
