// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { z } from 'zod';
import { isChannelScopeId } from './teams-channel-id.js';

export const TeamsThreadLinkSchema = z.object({
  teamsThreadUrl: z.string().url().nullable(),
  teamsThreadUrlUnavailableReason: z.string().nullable(),
  teamsBotChatUrl: z.string().url().nullable().optional()
    .describe('Opens the clicking user’s personal chat with this bot, NOT the original conversation.'),
});
export type TeamsThreadLink = z.infer<typeof TeamsThreadLinkSchema>;

export function unavailableTeamsThreadLink(reason: string): TeamsThreadLink {
  return { teamsThreadUrl: null, teamsThreadUrlUnavailableReason: reason };
}

/** Shared with notification cards; channel and root are verified Teams addresses. */
export function teamsChannelMessageUrl(channelId: string, rootMessageId: string, messageId = rootMessageId): string {
  return `https://teams.microsoft.com/l/message/${encodeURIComponent(channelId)}/${encodeURIComponent(messageId)}?parentMessageId=${encodeURIComponent(rootMessageId)}`;
}

const NUMERIC_TEAMS_MESSAGE_ID = /^\d+$/;

export function teamsChatMessageUrl(chatId: string, rootMessageId: string, messageId = rootMessageId): string {
  const context = encodeURIComponent(JSON.stringify({ contextType: 'chat' }));
  return `https://teams.microsoft.com/l/message/${chatId}/${encodeURIComponent(messageId)}?parentMessageId=${encodeURIComponent(rootMessageId)}&context=${context}`;
}

export function teamsFlatChatMessageUrl(chatId: string, messageId: string): string {
  const context = encodeURIComponent(JSON.stringify({ contextType: 'chat' }));
  return `https://teams.microsoft.com/l/message/${chatId}/${encodeURIComponent(messageId)}?context=${context}`;
}

export function teamsMessageUrl(context: {
  kind: string;
  isTestChat?: boolean;
  teams: { channelId?: string | null; rootMessageId?: string | null; chatId?: string | null };
}, messageId: string | null | undefined): string | null {
  if (context.isTestChat || !messageId || !NUMERIC_TEAMS_MESSAGE_ID.test(messageId)) return null;
  const { channelId, rootMessageId, chatId } = context.teams;
  if (context.kind === 'channel') {
    if (!channelId || !isChannelScopeId(channelId)) return null;
    if (!rootMessageId || rootMessageId.startsWith('twin.pending.') || !NUMERIC_TEAMS_MESSAGE_ID.test(rootMessageId)) {
      return null;
    }
    return teamsChannelMessageUrl(channelId, rootMessageId, messageId);
  }
  if (context.kind !== 'groupChat' && context.kind !== 'personal') return null;
  if (!chatId || !isTeamsChatId(chatId)) return null;
  if (rootMessageId) {
    if (!NUMERIC_TEAMS_MESSAGE_ID.test(rootMessageId)) return null;
    return teamsChatMessageUrl(chatId, rootMessageId, messageId);
  }
  return teamsFlatChatMessageUrl(chatId, messageId);
}

export function personalTeamsChatId(userAadId: string, botAppId: string): string | undefined {
  const uuid = z.string().uuid();
  if (!uuid.safeParse(userAadId).success || !uuid.safeParse(botAppId).success) return undefined;
  return `19:${userAadId.toLowerCase()}_${botAppId.toLowerCase()}@unq.gbl.spaces`;
}

export function teamsThreadConversationId(chatId: string, rootMessageId: string): string | undefined {
  if (!isTeamsChatId(chatId) || !/^\d+$/.test(rootMessageId)) return undefined;
  return `${chatId};messageid=${rootMessageId}`;
}

export function parseTeamsThreadConversationId(value: string): {
  chatId: string;
  rootMessageId: string;
} | undefined {
  const match = /^(19:[^;\s]+@(?:thread\.v2|unq\.gbl\.spaces));messageid=(\d+)$/i.exec(value);
  if (!match || !isTeamsChatId(match[1])) return undefined;
  return { chatId: match[1], rootMessageId: match[2] };
}

export function teamsThreadLink(context: {
  kind: string; isTestChat?: boolean; botAppId?: string | null;
  teams: { channelId?: string | null; rootMessageId?: string | null; chatId?: string | null };
}): TeamsThreadLink {
  if (context.isTestChat) return unavailableTeamsThreadLink('test_chat');
  const { channelId, rootMessageId, chatId } = context.teams;
  if (context.kind === 'channel') {
    if (!channelId) return unavailableTeamsThreadLink('missing_channel_id');
    if (!isChannelScopeId(channelId)) return unavailableTeamsThreadLink('invalid_channel_id');
    if (!rootMessageId) return unavailableTeamsThreadLink('missing_root_message_id');
    if (rootMessageId.startsWith('twin.pending.')) return unavailableTeamsThreadLink('pending_thread');
    if (!/^\d+$/.test(rootMessageId)) return unavailableTeamsThreadLink('invalid_root_message_id');
    return { teamsThreadUrl: teamsChannelMessageUrl(channelId, rootMessageId), teamsThreadUrlUnavailableReason: null };
  }
  if (context.kind !== 'groupChat' && context.kind !== 'personal') return unavailableTeamsThreadLink('unsupported_conversation_kind');
  if (!chatId) return {
    ...unavailableTeamsThreadLink('missing_chat_id'),
    ...(context.kind === 'personal' && z.string().uuid().safeParse(context.botAppId).success
      ? { teamsBotChatUrl: `https://teams.microsoft.com/l/chat/0/0?users=28:${context.botAppId}` } : {}),
  };
  if (!isTeamsChatId(chatId)) return unavailableTeamsThreadLink('invalid_chat_id');
  if (rootMessageId) {
    if (!/^\d+$/.test(rootMessageId)) return unavailableTeamsThreadLink('invalid_root_message_id');
    return { teamsThreadUrl: teamsChatMessageUrl(chatId, rootMessageId), teamsThreadUrlUnavailableReason: null };
  }
  return { teamsThreadUrl: `https://teams.microsoft.com/l/chat/${encodeURIComponent(chatId)}/conversations`,
    teamsThreadUrlUnavailableReason: null };
}

export function isTeamsChatId(value: string): boolean {
  return /^19:[^;\s]+@(?:thread\.v2|unq\.gbl\.spaces)$/i.test(value);
}
