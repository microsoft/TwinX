// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Shared helpers for keeping conversation.name non-empty on outbound activities.
//
// @microsoft/agents-activity validates conversation.name and
// relatesTo.conversation.name as non-empty strings. Teams 1:1 chats arrive
// with empty name — without this sanitization a relay restart (which loses
// the in-memory conversationRefs cache and falls back to a minimal ref)
// triggers SEND_FAILED.

import type { ConversationReference } from '@microsoft/agents-activity';

type ConvShape = { name?: string; conversationType?: string };

export function fallbackName(conversationType: string | undefined): string {
  if (conversationType === 'groupChat') return 'Group chat';
  if (conversationType === 'channel') return 'Channel';
  return 'Personal chat';
}

/** Boundary-time guarantee: cached ConversationReferences always have a non-empty conversation.name. */
export function ensureRefName(ref: ConversationReference): ConversationReference {
  const conv = (ref as { conversation?: ConvShape }).conversation;
  if (conv?.name && conv.name.length > 0) return ref;
  return {
    ...ref,
    conversation: { ...(conv ?? {}), name: fallbackName(conv?.conversationType) },
  } as ConversationReference;
}

type UserShape = { id?: string; name?: string; role?: string };

export interface ClientOverrides {
  /** Top-level conversation.name override from the laptop (owner's label). */
  conversationName?: string;
  /** From msg.recipient — Teams user to receive the reply. Used when cached
   *  ref has no user (cold-start minimal-ref). */
  recipient?: { id: string; name?: string };
}

/**
 * Outbound merge: laptop-supplied values fill gaps in the cached ref.
 *
 * conversation.name — laptop's value wins if non-empty (owner's friendly
 *   label), otherwise cached, otherwise fallback by kind.
 * user — laptop's recipient fills the gap if cached user is missing/empty.
 *   Cached user wins when present (it's the real Teams ChannelAccount).
 */
export function applyClientOverrides(
  ref: ConversationReference,
  overrides: ClientOverrides,
): ConversationReference {
  const conv = (ref as { conversation?: ConvShape }).conversation;
  const user = (ref as { user?: UserShape }).user;
  const clientName = typeof overrides.conversationName === 'string' ? overrides.conversationName.trim() : '';

  const desiredName = clientName.length > 0 ? clientName
    : (conv?.name && conv.name.length > 0) ? conv.name
    : fallbackName(conv?.conversationType);

  // Promote laptop-supplied recipient only when cached user is missing or
  // lacks an id. Real Teams refs (from getConversationReference()) always
  // include a ChannelAccount with id.
  const cachedUserId = typeof user?.id === 'string' ? user.id : '';
  const desiredUser: UserShape | undefined = cachedUserId.length > 0
    ? user
    : (overrides.recipient
        ? { id: overrides.recipient.id, name: overrides.recipient.name, role: 'user' }
        : user);

  const nameUnchanged = conv?.name === desiredName;
  const userUnchanged = desiredUser === user;
  if (nameUnchanged && userUnchanged) return ref;

  return {
    ...ref,
    conversation: nameUnchanged ? conv : { ...(conv ?? {}), name: desiredName },
    user: desiredUser,
  } as ConversationReference;
}
