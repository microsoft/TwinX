// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { channelScopeId, isChannelScopeId, isChannelThread } from '../teams-channel-id.js';
import { isPersonalChatScopeId, isPersonalTaskConversationId, type ConversationsRepo } from '../repo/conversations.js';

export type ChannelScheduleScope = 'current_channel' | 'current_post';
export type VisibleScheduleScope = 'current_conversation' | 'current_chat' | ChannelScheduleScope;
export type ScheduleConversations = Pick<ConversationsRepo, 'get'>;

function isolatedScheduleContext(id: string): boolean {
  return isPersonalTaskConversationId(id) || isPersonalChatScopeId(id) || id.startsWith('test.');
}

export function chatScheduleMain(conversations: ScheduleConversations | undefined, conversationId: string) {
  const row = conversations?.get(conversationId);
  if (!row || isolatedScheduleContext(row.id)
    || (row.kind !== 'personal' && row.kind !== 'groupChat')) return undefined;
  const main = row.chatParentId ? conversations?.get(row.chatParentId) : row;
  return main && !main.chatParentId && !isolatedScheduleContext(main.id) && main.kind === row.kind ? main : undefined;
}

export function sameChatScheduleScope(
  conversations: ScheduleConversations | undefined, leftId: string, rightId: string,
): boolean {
  const left = chatScheduleMain(conversations, leftId);
  const right = chatScheduleMain(conversations, rightId);
  if (!left || !right || left.kind !== right.kind
    || left.tenantId && right.tenantId && left.tenantId.toLowerCase() !== right.tenantId.toLowerCase()) return false;
  if (left.teamsChatId && right.teamsChatId) return left.teamsChatId === right.teamsChatId;
  return left.id === right.id || left.kind === 'personal' && !!left.personalScopeId
    && left.personalScopeId === right.personalScopeId;
}

export interface ScheduleScopeContext {
  conversationId: string;
  isChannel: boolean;
  channelId: string | null;
  postId: string | null;
  isChat: boolean;
  chatParentId: string | null;
}

/** Resolve the schedule-management scopes visible from one conversation.
 * A channel post can manage schedules bound to the channel root and to that
 * exact post; it can never see another post's schedules. Chat contexts can
 * manage schedules throughout the same containing Teams chat. */
export function scheduleScopeContext(
  conversationId: string,
  conversationKind?: string,
  chatParentId?: string | null,
): ScheduleScopeContext {
  const postChannelId = channelScopeId(conversationId, conversationKind);
  const isChannel =
    conversationKind === 'channel'
    || postChannelId !== null
    || isChannelScopeId(conversationId, conversationKind);
  if (!isChannel) {
    return {
      conversationId, isChannel: false, channelId: null, postId: null,
      isChat: !isolatedScheduleContext(conversationId)
        && (chatParentId != null || conversationKind === 'personal' || conversationKind === 'groupChat'),
      chatParentId: chatParentId ?? null,
    };
  }
  return {
    conversationId,
    isChannel: true,
    channelId: postChannelId ?? conversationId,
    postId: isChannelThread(conversationId, conversationKind) ? conversationId : null,
    isChat: false,
    chatParentId: null,
  };
}

/** Classify a schedule owner relative to the current conversation. `null`
 * means it is outside the current conversation/channel scope. */
export function visibleScheduleScope(
  context: ScheduleScopeContext,
  scheduleConversationId: string,
  conversations?: ScheduleConversations,
): VisibleScheduleScope | null {
  if (!context.isChannel) {
    if (scheduleConversationId === context.conversationId) return 'current_conversation';
    return context.isChat && sameChatScheduleScope(conversations, context.conversationId, scheduleConversationId)
      ? 'current_chat' : null;
  }
  if (scheduleConversationId === context.channelId) return 'current_channel';
  if (context.postId && scheduleConversationId === context.postId) return 'current_post';
  return null;
}

/** Resolve where a create/update should be owned. Channel-post callers default
 * to the current post for backward compatibility; channel-root callers default
 * to the channel. `null` means the requested scope is invalid here. */
export function scheduleOwnerForScope(
  context: ScheduleScopeContext,
  requested?: ChannelScheduleScope,
): string | null {
  if (!context.isChannel) {
    return requested === undefined ? context.conversationId : null;
  }
  if (requested === 'current_channel') return context.channelId;
  if (requested === 'current_post') return context.postId;
  return context.postId ?? context.channelId;
}
