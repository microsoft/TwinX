// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { randomUUID } from 'node:crypto';
import {
  channelScopeId,
  isChannelScopeId,
  isChannelThread,
  isPendingChannelThread,
  pendingChannelThreadId,
  pendingThreadOccurrenceId,
  type ConversationRow,
} from '../repo/conversations.js';
import type { ScheduleOccurrenceRow } from '../schedule/repo.js';
import { getLogger } from '../log.js';

const routeLog = getLogger('channel-thread-routing');

export type ThreadRouteState = 'direct' | 'provisional' | 'bound' | 'adopted';

// logicalThreadId owns the session; deliveryTargetId addresses Teams.
// A bound provisional post delivers to the real thread before ownership moves.
export interface ThreadRoute {
  state: ThreadRouteState;
  channelScopeId: string | null;
  logicalThreadId: string;
  deliveryTargetId: string;
  occurrenceId: string | null;
  teamsThreadId: string | null;
}

interface RouteConversations {
  get(id: string): ConversationRow | null;
  promotePendingThread?: (pendingId: string, threadId: string) => boolean;
}

interface RouteOccurrences {
  createOccurrence(id: string, scheduleId: string | null, channelScopeId: string): void;
  getOccurrence(id: string): ScheduleOccurrenceRow | null;
  findOccurrenceByThread(threadId: string): ScheduleOccurrenceRow | null;
  bindOccurrence(id: string, threadId: string): void;
}

export interface ThreadRouteStores {
  conversations?: RouteConversations;
  occurrences?: RouteOccurrences;
}

/** Resolve every channel identity from the existing occurrence + conversation rows. */
export function resolveThreadRoute(
  input: {
    conversationId: string;
    occurrenceId?: string;
    scheduleId?: string;
    beginNewPost?: boolean;
  },
  stores: ThreadRouteStores,
): ThreadRoute {
  const id = input.conversationId;
  const kind = stores.conversations?.get(id)?.kind;
  const pendingOccurrenceId = isChannelThread(id, kind) ? pendingThreadOccurrenceId(id) : null;
  const scopeFromId = channelScopeId(id, kind);
  const isRealThread = isChannelThread(id, kind) && !pendingOccurrenceId;
  const isRoot = isChannelScopeId(id, kind);
  const adoptionSupported =
    typeof stores.conversations?.promotePendingThread === 'function';

  // Narrow delivery-only harnesses intentionally keep the legacy root worker.
  // Production always supplies promotePendingThread and takes the lifecycle path.
  if (input.beginNewPost && !adoptionSupported) {
    return directRoute(id, input.occurrenceId, kind);
  }

  let occurrenceId = input.occurrenceId ?? pendingOccurrenceId ?? null;
  let occurrence = occurrenceId ? stores.occurrences?.getOccurrence(occurrenceId) ?? null : null;

  if (!occurrence && isRealThread) {
    occurrence = stores.occurrences?.findOccurrenceByThread(id) ?? null;
    occurrenceId = occurrence?.id ?? occurrenceId;
  }
  if (isRealThread && (!occurrence || !occurrence.threadId)) {
    return directRoute(id, occurrenceId, kind);
  }

  if (isRoot && input.beginNewPost) {
    occurrenceId ??= `post.${randomUUID()}`;
    const occurrences = requireOccurrences(stores);
    if (!occurrence) {
      occurrences.createOccurrence(occurrenceId, input.scheduleId ?? null, id);
      occurrence = occurrences.getOccurrence(occurrenceId);
    }
    if (!occurrence) {
      throw invariantError('occurrence_missing_after_creation', {
        occurrenceId,
        channelScopeId: id,
      });
    }
  }

  if (!occurrenceId) return directRoute(id, null, kind);
  if (!occurrence && pendingOccurrenceId) {
    throw invariantError('provisional_occurrence_missing', {
      occurrenceId,
      pendingConversationId: id,
    });
  }

  const expectedScopeId = scopeFromId ?? (isRoot ? id : null);
  if (
    expectedScopeId &&
    occurrence?.channelScopeId &&
    occurrence.channelScopeId !== expectedScopeId
  ) {
    throw invariantError('occurrence_channel_mismatch', {
      occurrenceId,
      occurrenceChannelScopeId: occurrence.channelScopeId,
      requestedChannelScopeId: expectedScopeId,
    });
  }
  const scopeId = occurrence?.channelScopeId ?? scopeFromId ?? (isRoot ? id : null);
  if (!scopeId || !isChannelScopeId(scopeId)) {
    if (!occurrence) return directRoute(id, occurrenceId, kind);
    throw invariantError('invalid_channel_scope', {
      occurrenceId,
      channelScopeId: scopeId,
    });
  }

  const teamsThreadId = occurrence?.threadId ?? null;
  assertSameChannel(scopeId, teamsThreadId);
  if (isRealThread && teamsThreadId && teamsThreadId !== id) {
    throw invariantError('occurrence_thread_mismatch', {
      occurrenceId,
      boundThreadId: teamsThreadId,
      requestedThreadId: id,
    });
  }

  const pendingId = pendingChannelThreadId(scopeId, occurrenceId);
  const hasPendingOwner =
    adoptionSupported &&
    (id === pendingId || !!stores.conversations?.get(pendingId));

  if (teamsThreadId) {
    const boundOwner = hasPendingOwner || (!adoptionSupported && isRoot);
    return {
      state: boundOwner ? 'bound' : 'adopted',
      channelScopeId: scopeId,
      logicalThreadId: hasPendingOwner ? pendingId : boundOwner ? id : teamsThreadId,
      deliveryTargetId: teamsThreadId,
      occurrenceId,
      teamsThreadId,
    };
  }

  return {
    state: 'provisional',
    channelScopeId: scopeId,
    logicalThreadId: input.beginNewPost || id === pendingId ? pendingId : id,
    deliveryTargetId: scopeId,
    occurrenceId,
    teamsThreadId: null,
  };
}

export function bindThreadRoute(
  route: ThreadRoute,
  teamsThreadId: string,
  stores: ThreadRouteStores,
): void {
  if (route.state !== 'provisional' || !route.occurrenceId || !route.channelScopeId) {
    throw invariantError('invalid_bind_state', {
      state: route.state,
      occurrenceId: route.occurrenceId,
      channelScopeId: route.channelScopeId,
    });
  }
  assertSameChannel(route.channelScopeId, teamsThreadId);
  requireOccurrences(stores).bindOccurrence(route.occurrenceId, teamsThreadId);
}

export function adoptThreadRoute(
  route: ThreadRoute,
  stores: ThreadRouteStores,
): boolean {
  if (route.state !== 'bound' || !route.teamsThreadId) return false;
  const promote = stores.conversations?.promotePendingThread;
  if (!promote) return false;
  return promote.call(
    stores.conversations,
    route.logicalThreadId,
    route.teamsThreadId,
  );
}

export function assertThreadSessionOwner(
  route: ThreadRoute,
  stores: ThreadRouteStores,
): void {
  if (
    stores.conversations?.promotePendingThread &&
    isChannelScopeId(route.logicalThreadId, stores.conversations.get(route.logicalThreadId)?.kind)
  ) {
    throw invariantError('channel_scope_session_owner', {
      logicalConversationId: route.logicalThreadId,
      state: route.state,
    });
  }
}

function directRoute(id: string, occurrenceId: string | null = null, kind?: string): ThreadRoute {
  const scopeId = channelScopeId(id, kind);
  return {
    state: 'direct',
    channelScopeId: scopeId ?? (isChannelScopeId(id, kind) ? id : null),
    logicalThreadId: id,
    deliveryTargetId: id,
    occurrenceId,
    teamsThreadId: scopeId ? id : null,
  };
}

function requireOccurrences(stores: ThreadRouteStores): RouteOccurrences {
  if (!stores.occurrences) {
    throw invariantError('occurrence_store_missing');
  }
  return stores.occurrences;
}

function assertSameChannel(scopeId: string, threadId: string | null): void {
  if (threadId && channelScopeId(threadId) !== scopeId) {
    throw invariantError('channel_thread_identity_mismatch', {
      channelScopeId: scopeId,
      threadId,
    });
  }
}

function invariantError(
  reason: string,
  fields: Record<string, unknown> = {},
): Error {
  routeLog.error('channel_thread.invariant_violation', { reason, ...fields });
  const message = (() => {
    switch (reason) {
      case 'occurrence_missing_after_creation':
        return `occurrence ${fields.occurrenceId} missing after creation`;
      case 'provisional_occurrence_missing':
        return `provisional thread ${fields.pendingConversationId} has no occurrence ${fields.occurrenceId}`;
      case 'occurrence_channel_mismatch':
        return `occurrence ${fields.occurrenceId} belongs to ${fields.occurrenceChannelScopeId}, not ${fields.requestedChannelScopeId}`;
      case 'invalid_channel_scope':
        return `occurrence ${fields.occurrenceId} has invalid channel scope ${fields.channelScopeId ?? '-'}`;
      case 'occurrence_thread_mismatch':
        return `occurrence ${fields.occurrenceId} is bound to ${fields.boundThreadId}, not ${fields.requestedThreadId}`;
      case 'invalid_bind_state':
        return `cannot bind thread route in state ${fields.state}`;
      case 'channel_scope_session_owner':
        return `channel scope ${fields.logicalConversationId} cannot own a worker or Copilot session`;
      case 'occurrence_store_missing':
        return 'channel-thread routing requires an occurrence store';
      case 'channel_thread_identity_mismatch':
        return `channel-thread identity mismatch: ${fields.channelScopeId} cannot map to ${fields.threadId}`;
      default:
        return `channel-thread invariant violation: ${reason}`;
    }
  })();
  return new Error(message);
}
