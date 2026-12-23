// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { Activity, type ConversationReference } from '@microsoft/agents-activity';
import type { ConnectorClient } from '@microsoft/agents-hosting';
import MarkdownIt from 'markdown-it';
import sanitizeHtml from 'sanitize-html';
import type { TeamsLayer } from '../relay/teams.js';
import type { MemberRef } from '../relay/members.js';
import { state } from '../relay/state.js';
import { refCacheKey } from '../relay/refs-store.js';
import { botMentionMarker, escapeMentionText } from '../relay/bot-mentions.js';
import { peerScopeId } from './addressing.js';
import { composePeerTaskActivity } from './task-card.js';
import type {
  FreshRosterReader,
  FreshScopeRoster,
  PeerMentionPoster,
  RosterBot,
} from './types.js';

const ROSTER_TIMEOUT_MS = 15_000;
const MAX_ROSTER_BYTES = 2 * 1024 * 1024;

const peerMarkdown = new MarkdownIt({
  html: false,
  linkify: true,
  breaks: true,
});
peerMarkdown.disable(['image']);
peerMarkdown.linkify.set({ fuzzyLink: false, fuzzyEmail: false, fuzzyIP: false });
peerMarkdown.validateLink = (url) => /^(?:https?:\/\/|mailto:)/i.test(url.trim());

const PEER_DISPLAY_SANITIZE_OPTS: sanitizeHtml.IOptions = {
  allowedTags: [
    'p', 'br', 'hr',
    'h1', 'h2', 'h3', 'h4', 'h5', 'h6',
    'ul', 'ol', 'li',
    'strong', 'em', 's', 'del', 'b', 'i',
    'blockquote',
    'code', 'pre',
    'a',
    'table', 'thead', 'tbody', 'tr', 'th', 'td',
  ],
  allowedAttributes: {
    a: ['href', 'title'],
  },
  allowedSchemes: ['http', 'https', 'mailto'],
  allowProtocolRelative: false,
  disallowedTagsMode: 'discard',
};

export function composePeerMentionActivity(mentioned: RosterBot, text: string) {
  const marker = botMentionMarker(escapeMentionText(mentioned.displayName), 'xml');
  const rendered = sanitizeHtml(peerMarkdown.render(text), PEER_DISPLAY_SANITIZE_OPTS).trim();
  const html = rendered.startsWith('<p>')
    ? `<p>${marker} ${rendered.slice(3)}`
    : rendered
      ? `<p>${marker}</p>\n${rendered}`
      : `<p>${marker}</p>`;
  return {
    type: 'message',
    text: html,
    textFormat: 'xml',
  };
}

export class PeerQualificationError extends Error {}

export function isPeerMembershipActivity(activity: Activity, botAppId: string): boolean {
  return activity.type === 'message'
    || activity.type === 'installationUpdate' && ['add', 'add-upgrade'].includes(activity.action ?? '')
    || activity.type === 'conversationUpdate'
      && !!activity.membersAdded?.some((member) => member.id?.toLowerCase() === `28:${botAppId}`.toLowerCase());
}

function serviceUrlAllowed(value: string | undefined): boolean {
  try {
    const url = new URL(value ?? '');
    return url.protocol === 'https:' && !url.username && !url.password && !url.search && !url.hash;
  } catch {
    return false;
  }
}

export function exactPeerRef(
  botAppId: string,
  conversationId: string,
  tenantId: string,
): MemberRef {
  let ref = state.conversationRefs.get(refCacheKey(botAppId, conversationId)) as MemberRef | undefined;
  const channelId = peerScopeId(conversationId);
  if (!ref && channelId.endsWith('@thread.tacv2')) {
    for (const [key, value] of state.conversationRefs) {
      const candidate = value as MemberRef;
      const id = candidate.conversation?.id;
      if (!id || key !== refCacheKey(botAppId, id)
        || candidate.memberContext?.botAppId !== botAppId
        || candidate.memberContext.channelId !== channelId
        || peerScopeId(id) !== channelId) continue;
      const trusted = exactPeerRef(botAppId, id, tenantId);
      // Addressing derived from this bot's same-channel evidence is not new membership evidence.
      ref = {
        ...trusted, activityId: undefined,
        conversation: { ...trusted.conversation, id: conversationId },
        memberContext: { ...trusted.memberContext!, conversationId },
      };
      break;
    }
  }
  const context = ref?.memberContext;
  if (
    !ref
    || !context
    || context.botAppId !== botAppId
    || context.tenantId !== tenantId
    || context.conversationId !== conversationId
    || ref.conversation?.id !== conversationId
    || ref.conversation.tenantId && ref.conversation.tenantId !== tenantId
    || ref.channelId !== 'msteams'
    || ref.agent?.id?.toLowerCase() !== `28:${botAppId}`.toLowerCase()
    || !serviceUrlAllowed(ref.serviceUrl)
    || context.scope === 'team' && !context.teamId
    || channelId.endsWith('@thread.tacv2') && context.channelId !== channelId
    || !['chat', 'team', 'channel'].includes(context.scope)
  ) {
    throw new PeerQualificationError('fresh authenticated Teams context is unavailable');
  }
  return ref;
}

export function createFreshRosterReader(
  getLayer: () => TeamsLayer,
  tenantId: string,
): FreshRosterReader {
  const fetchRoster: FreshRosterReader = async (botAppId, conversationId) => {
    const layer = getLayer();
    const adapter = layer.adapters.get(botAppId);
    const ref = exactPeerRef(botAppId, conversationId, tenantId);
    const context = ref.memberContext!;
    if (!adapter) throw new PeerQualificationError('Teams adapter is unavailable');

    let roster: FreshScopeRoster | undefined;
    let callbackError: unknown;
    const controller = new AbortController();
    let timer: NodeJS.Timeout | undefined;
    try {
      const timeout = new Promise<never>((_resolve, reject) => {
        timer = setTimeout(() => {
          controller.abort();
          reject(new PeerQualificationError('Connector roster read timed out'));
        }, ROSTER_TIMEOUT_MS);
      });
      await Promise.race([timeout, adapter.continueConversation(botAppId, ref, async (turn) => {
        try {
          const connector = turn.turnState.get(adapter.ConnectorClientKey) as ConnectorClient | undefined;
          if (!connector?.axiosInstance) {
            throw new PeerQualificationError('authenticated Connector client is unavailable');
          }
          const paged = context.scope !== 'chat';
          const target = context.scope === 'team' ? context.teamId! : context.conversationId;
          const endpoint = `v3/conversations/${encodeURIComponent(target)}/${paged ? 'pagedmembers' : 'members'}`;
          // This is an access probe, not a member enumeration. Never follow pages.
          const response = await connector.axiosInstance.get(endpoint, {
            ...(paged ? { params: { pageSize: 1 } } : {}),
            signal: controller.signal,
            timeout: ROSTER_TIMEOUT_MS,
            maxContentLength: MAX_ROSTER_BYTES,
            maxRedirects: 0,
            validateStatus: () => true,
          });
          if (response.status !== 200) {
            throw new PeerQualificationError(`Connector roster read failed with HTTP ${response.status}`);
          }
          const bots = new Map<string, RosterBot>();
          const selfName = ref.agent?.name?.trim();
          if (!selfName || selfName.length > 1024 || /[\u0000-\u001f\u007f]/.test(selfName)) {
            throw new PeerQualificationError('authenticated bot display name is unavailable');
          }
          bots.set(botAppId.toLowerCase(), {
            botId: botAppId.toLowerCase(),
            mri: `28:${botAppId.toLowerCase()}`,
            displayName: selfName,
          });
          roster = { botAppId, conversationId, bots };
        } catch (error) {
          callbackError = error;
        }
      })]);
    } finally {
      if (timer) clearTimeout(timer);
      controller.abort();
    }
    if (callbackError) {
      if (callbackError instanceof PeerQualificationError) throw callbackError;
      throw new PeerQualificationError('Connector roster read failed', { cause: callbackError });
    }
    if (!roster) {
      throw new PeerQualificationError('Connector completed without a fresh roster');
    }
    return roster;
  };
  return fetchRoster;
}

export function createPeerMentionPoster(
  getLayer: () => TeamsLayer,
  tenantId: string,
): PeerMentionPoster {
  const postActivity = createPeerActivityPoster(getLayer, tenantId);
  return async (botAppId, conversationId, mentioned, text, taskDisplay) => {
    // Teams drops bot mention entities and mis-binds their placeholders.
    return postActivity(botAppId, conversationId, Activity.fromObject(taskDisplay
      ? composePeerTaskActivity(mentioned, text, taskDisplay)
      : composePeerMentionActivity(mentioned, text)));
  };
}

export function createPeerNoticePoster(getLayer: () => TeamsLayer, tenantId: string) {
  const postActivity = createPeerActivityPoster(getLayer, tenantId);
  return (botAppId: string, conversationId: string, text: string) =>
    postActivity(botAppId, conversationId, Activity.fromObject({
      type: 'message', text, textFormat: 'plain',
    }));
}

function createPeerActivityPoster(getLayer: () => TeamsLayer, tenantId: string) {
  return async (botAppId: string, conversationId: string, activity: Activity): Promise<string> => {
    const layer = getLayer();
    const adapter = layer.adapters.get(botAppId);
    const ref = exactPeerRef(botAppId, conversationId, tenantId);
    if (!adapter) throw new PeerQualificationError('Teams adapter is unavailable');
    let messageId: string | undefined;
    await adapter.continueConversation(
      botAppId,
      ref as ConversationReference,
      async (turn) => {
        const result = await turn.sendActivity(activity);
        messageId = (result as { id?: string } | undefined)?.id;
      },
    );
    if (!messageId) {
      throw new PeerQualificationError('Teams send completed without a message id');
    }
    return messageId;
  };
}
