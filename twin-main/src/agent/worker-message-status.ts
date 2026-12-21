// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { getLogger } from '../log.js';
import type { EventsRepo } from '../repo/events.js';
import type { PendingEventsRepo } from '../repo/pending-events.js';

const log = getLogger('orchestrator');

export function workerMessageStatus(context: {
  conversationId: string;
  generation: number;
  isCurrent: () => boolean;
  events: Pick<EventsRepo, 'markDeliveredStatus' | 'markFailed'>;
  pendingEvents: Pick<PendingEventsRepo, 'deleteByIds'>
    & Partial<Pick<PendingEventsRepo, 'markAdmitted' | 'ensureAdmitted'>>;
  publishUpdatedEvent: (id: string) => void;
  markCanceledEventIds: (ids: string[]) => void;
  markSupersededEventId?: (supersededEventId: string, replacementEventId: string, scheduleId?: string) => void;
}) {
  const { conversationId, generation } = context;
  const cancel = (ids: string[]) => {
    if (context.isCurrent()) context.markCanceledEventIds(ids);
  };
  return {
    onDelivered(eventId: string) {
      if (!context.isCurrent()) return;
      context.pendingEvents.markAdmitted?.([eventId]);
      const changed = context.events.markDeliveredStatus([eventId]);
      log.info('[msg-flow] status transition', {
        conversationId, eventId, generation, from: 'received', to: 'delivered', changed,
      });
      context.publishUpdatedEvent(eventId);
    },
    beforeSdkSubmit(eventIds: string[], _sessionId?: string, requiredIds: string[] = []) {
      const unique = Array.from(new Set(eventIds));
      const required = Array.from(new Set(requiredIds));
      if (unique.length === 0 && required.length === 0) return;
      if (!context.isCurrent()) {
        throw new Error('Worker generation is no longer current before SDK submission.');
      }
      if (context.pendingEvents.ensureAdmitted) {
        const fenced = context.pendingEvents.ensureAdmitted(unique, required);
        if (!fenced) {
          throw new Error('Admission fence could not be persisted before SDK submission.');
        }
      } else {
        context.pendingEvents.markAdmitted?.(unique);
      }
      const changed = context.events.markDeliveredStatus(unique);
      if (changed > 0) {
        for (const id of unique) context.publishUpdatedEvent(id);
      }
    },
    onMessageSuperseded(supersededEventId: string, replacementEventId: string, meta?: { scheduleId?: string }) {
      if (!context.isCurrent()) return;
      context.markSupersededEventId?.(supersededEventId, replacementEventId, meta?.scheduleId);
    },
    onMessageFailed(eventId: string, error: Error) {
      if (!context.isCurrent()) return;
      context.events.markFailed([eventId]);
      context.pendingEvents.deleteByIds([eventId]);
      context.publishUpdatedEvent(eventId);
      log.error('[msg-flow] message failed', { conversationId, eventId, generation, err: error.stack ?? error.message });
    },
    onMessagesCanceled: cancel,
    onTurnCanceled: cancel,
  };
}
