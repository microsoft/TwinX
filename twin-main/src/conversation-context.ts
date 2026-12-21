// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { getLogger } from './log.js';
import { AAD_OBJECT_ID_PATTERN } from './repo/global-users.js';
import { isTeamsChatId, parseTeamsThreadConversationId, teamsThreadLink } from './teams-links.js';
import {
  channelScopeId, isChannelScopeId, isPendingChannelThread, type ConversationRow,
} from './repo/conversations.js';

const log = getLogger('conversation-context');

export interface RuntimeUrls {
  localConsoleUrl: string;
  relayPortalUrl: string;
}

function object(value: unknown): Record<string, unknown> {
  return value !== null && typeof value === 'object' ? value as Record<string, unknown> : {};
}

/** Reads the Graph team GUID from Teams metadata, never from team.id or an API lookup. */
export function incomingTeamsTeamId(activity: unknown): string | undefined {
  const input = object(activity);
  const conversation = object(input.conversation);
  const data = object(input.channelData);
  const value = object(data.team).aadGroupId;
  if (value === undefined) return undefined;
  const id = conversation.id;
  const channelId = object(data.channel).id ?? data.teamsChannelId;
  const kind = typeof conversation.conversationType === 'string' ? conversation.conversationType : undefined;
  const scope = typeof id === 'string' ? channelScopeId(id, kind) ?? id : '';
  if (typeof value !== 'string' || !AAD_OBJECT_ID_PATTERN.test(value) || !isChannelScopeId(scope, kind)
    || (channelId !== undefined && channelId !== scope)
    || (data.teamsChannelId !== undefined && data.teamsChannelId !== scope)) {
    log.warn('ignored invalid or conflicting activity metadata', { conversationId: id, teamId: value, channelId });
    return undefined;
  }
  return value;
}

export function currentConversationContext(conv: Pick<ConversationRow, 'id' | 'kind' | 'tenantId' | 'teamsTeamId'>
  & Partial<Pick<ConversationRow, 'channelMetadata' | 'threadTitle' | 'threadTitleSource' | 'displayName'
    | 'chatParentId' | 'teamsChatId' | 'chatRootMessageId'>>, options: {
  botAppId?: string; teamsThreadId?: string | null; testChatId?: string;
  localHistory?: { folder: string; threadFile: string; channelsFolder?: string };
  runtimeUrls?: RuntimeUrls;
} = {}) {
  const channel = conv.kind === 'channel';
  const teamsConversationId = options.teamsThreadId ?? conv.id;
  const scope = channelScopeId(teamsConversationId, conv.kind) ?? teamsConversationId;
  const channelId = channel && isChannelScopeId(scope, conv.kind) ? scope : null;
  const pending = isPendingChannelThread(teamsConversationId);
  const chatThread = !channel ? parseTeamsThreadConversationId(teamsConversationId) : undefined;
  const chatId = (conv.kind === 'groupChat' || conv.kind === 'personal')
    ? conv.teamsChatId ?? chatThread?.chatId ?? (isTeamsChatId(teamsConversationId) ? teamsConversationId : null)
    : null;
  const rootMessageId = channelId && channelScopeId(teamsConversationId) && !pending
    ? teamsConversationId.slice(teamsConversationId.indexOf(';messageid=') + ';messageid='.length) || null
    : (conv.chatParentId ? conv.chatRootMessageId : null) ?? chatThread?.rootMessageId ?? null;
  const contextType = channel
    ? channelScopeId(teamsConversationId, conv.kind) ? 'channel_post' : 'channel'
    : conv.kind === 'personal' || conv.kind === 'groupChat'
      ? conv.chatParentId || chatThread ? 'chat_message_thread' : 'chat'
      : 'unknown';
  const missing = [
    ...(!conv.tenantId ? ['tenantId'] : []),
    ...(channel && !conv.teamsTeamId ? ['teams.teamId'] : []),
    ...(channel && !channelId ? ['teams.channelId'] : []),
    ...(channel && channelScopeId(conv.id) && !rootMessageId ? ['teams.rootMessageId'] : []),
    ...(!channel && !chatId ? ['teams.chatId'] : []),
    ...(contextType === 'chat_message_thread' && !rootMessageId ? ['teams.rootMessageId'] : []),
  ];
  const teams = {
    teamId: channel ? conv.teamsTeamId ?? null : null,
    channelId, rootMessageId, chatId, contextType,
  };
  return {
    botAppId: options.botAppId ?? null,
    localConsoleUrl: options.runtimeUrls?.localConsoleUrl ?? null,
    relayPortalUrl: options.runtimeUrls?.relayPortalUrl ?? null,
    conversationId: options.testChatId ? `test.${options.testChatId}` : conv.id,
    kind: conv.kind,
    tenantId: conv.tenantId,
    isTestChat: Boolean(options.testChatId),
    ...(options.localHistory ? { localHistory: options.localHistory } : {}),
    ...(conv.chatParentId ? { parentConversationId: conv.chatParentId } : {}),
    ...(options.testChatId ? { baseConversationId: conv.id } : {}),
    teams,
    ...(channel ? { names: {
      team: conv.channelMetadata?.teamName ?? null,
      channel: conv.channelMetadata?.channelName ?? null,
      channelNameStatus: conv.channelMetadata?.channelNameStatus ?? 'missing',
      thread: rootMessageId ? conv.threadTitle ?? null : null,
      threadTitleSource: rootMessageId ? conv.threadTitleSource ?? null : null,
      twinDisplayName: conv.displayName ?? null,
    } } : {}),
    ...teamsThreadLink({ kind: conv.kind, botAppId: options.botAppId,
      isTestChat: Boolean(options.testChatId) || conv.id.startsWith('test.'), teams }),
    readiness: options.testChatId ? 'sandbox' : missing.length ? 'partial' : 'ready',
    missing,
  };
}

export type CurrentConversationContext = ReturnType<typeof currentConversationContext>;

export function mockConversationContext(scenario: 'channel' | 'chat' | 'sandbox'): CurrentConversationContext {
  return currentConversationContext({
    id: scenario === 'chat' ? 'a:example-personal-chat' : '19:example-channel@thread.tacv2;messageid=1700000000000',
    kind: scenario === 'chat' ? 'personal' : 'channel',
    tenantId: '11111111-1111-4111-8111-111111111111',
    teamsTeamId: scenario === 'chat' ? null : '22222222-2222-4222-8222-222222222222',
  }, {
    botAppId: '33333333-3333-4333-8333-333333333333',
    ...(scenario === 'sandbox' ? { testChatId: 'example-sandbox' } : {}),
  });
}
