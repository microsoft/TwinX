// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { currentConversationContext } from '../conversation-context.js';
import type { ConversationRow } from '../repo/conversations.js';

const escape = (text: string) => text.replace(/&/g, '&amp;').replace(/</g, '&lt;')
  .replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const label = (text: string) => text.replace(/[\\`*_[\]<>]/g, '\\$&').replace(/[\r\n]/g, ' ');
export const COLLABORATION_CARD_REF = 'twin:collaboration-header';
export const threadTitle = (conv: ConversationRow) => conv.portalDisplayName ?? conv.threadTitle ?? conv.displayName ?? 'Discussion';

export type SessionMessageNoticeKind = 'collaboration_created' | 'session_message_sent' | 'session_message_recorded';
export interface SessionMessageHostOperation {
  kind: 'session_message_notice';
  trigger: 'native_session_notification' | 'host_recorded_session_message';
  eventId: string;
  ref: string;
  noticeKind: SessionMessageNoticeKind;
  senderConversationId: string;
  senderSessionId: string;
  receiverConversationId: string;
  receiverSessionId: string | null;
  receiverRole: 'collaboration_session' | 'parent_session';
  receiverTeamsUrl: string | null;
  stages: {
    targetSessionReceived: boolean;
    processingPending: boolean;
    receiverTeamsDisplayed: true;
    receiverTeamsDisplayMode: 'header_updated' | 'received_card_posted';
    receiverTeamsMessageId: string | null;
    remotePeerReceipt: 'not_established';
    taskCompleted: 'not_established';
  };
}

export function sessionMessageNoticeText(
  receiver: ConversationRow,
  sender: ConversationRow,
  noticeKind: SessionMessageNoticeKind,
): string {
  if (noticeKind === 'collaboration_created') return `Created collaboration: ${threadLink(receiver)}.`;
  const target = threadLink(receiver, receiver.collaborationParentId === sender.id ? 'collaboration session' : 'parent session');
  return noticeKind === 'session_message_sent'
    ? `Sent a message to ${target}.`
    : `Recorded a message for ${target}. Processing is pending.`;
}

export function threadLink(conv: ConversationRow, title = threadTitle(conv)): string {
  const url = currentConversationContext(conv).teamsThreadUrl;
  return url ? `<a href="${escape(url)}">${escape(title)}</a>` : escape(title);
}

export function collaborationCard(title: string, peerName: string, parent: ConversationRow) {
  const url = currentConversationContext(parent).teamsThreadUrl;
  const targets = ['collaborationDetails', 'collaborationShow', 'collaborationHide'];
  return {
    type: 'message',
    summary: title,
    attachments: [{ contentType: 'application/vnd.microsoft.card.adaptive', content: {
      type: 'AdaptiveCard', version: '1.4', msteams: { width: 'Full' },
      body: [
        { type: 'TextBlock', text: label(title), weight: 'Bolder', wrap: true },
        { type: 'TextBlock', text: `Peer: ${label(peerName)}`, wrap: true, spacing: 'Small' },
        { type: 'TextBlock', text: `Parent: ${url ? `[Open parent session](${url})` : 'Parent session'}`,
          wrap: true, spacing: 'Small' },
        ...[false, true].map(open => ({
          type: 'ColumnSet', id: open ? 'collaborationHide' : 'collaborationShow', isVisible: !open,
          selectAction: { type: 'Action.ToggleVisibility', title: open ? 'Hide details' : 'Show details', targetElements: targets },
          columns: [{ type: 'Column', width: 'auto', items: [
            { type: 'TextBlock', text: open ? 'Hide details' : 'Show details', color: 'Accent', size: 'Small' },
          ] }],
        })),
        { type: 'TextBlock', id: 'collaborationDetails', isVisible: false, wrap: true,
          text: 'Waiting for the initial task.' },
      ],
    } }],
  };
}

export function nativeSessionMessage(event: {
  agentId?: unknown; checkpoint?: unknown; type?: unknown; data?: unknown;
}): { senderSessionId: string; content: string } | undefined {
  if (event.agentId || event.checkpoint || event.type !== 'system.notification') return;
  const data = event.data;
  if (!data || typeof data !== 'object' || !('kind' in data)) return;
  const kind = data.kind;
  if (!kind || typeof kind !== 'object' || !('type' in kind) || kind.type !== 'unclassified'
    || !('metadata' in kind)) return;
  const metadata = kind.metadata;
  if (!metadata || typeof metadata !== 'object' || Array.isArray(metadata) || !('peerMessage' in metadata)) return;
  const peer = metadata.peerMessage;
  if (!peer || typeof peer !== 'object' || Array.isArray(peer)
    || !('senderSessionId' in peer) || !('content' in peer)) return;
  if (typeof peer.senderSessionId === 'string' && typeof peer.content === 'string')
    return { senderSessionId: peer.senderSessionId, content: peer.content };
}

export function collaborationCardBody(rawJson: string, content: string): Record<string, unknown> {
  const raw = JSON.parse(rawJson);
  const activity = raw?.activity;
  const details = activity?.attachments?.[0]?.content?.body?.find(
    (item: { id?: string }) => item.id === 'collaborationDetails');
  if (!details) throw new Error('Collaboration header has no details block');
  details.text = content;
  if (Buffer.byteLength(JSON.stringify(activity), 'utf8') > 24_000)
    throw new Error('Collaboration details exceed the Teams card size limit; full text is in the SDK transcript');
  return activity;
}

export function receivedSessionActivity(sender: ConversationRow, content: string, title = threadTitle(sender)) {
  const url = currentConversationContext(sender).teamsThreadUrl;
  const targets = ['receivedContent', 'receivedShow', 'receivedHide'];
  const activity = {
    type: 'message', summary: `Received a message from: ${title}`,
    attachments: [{ contentType: 'application/vnd.microsoft.card.adaptive', content: {
      type: 'AdaptiveCard', version: '1.4', msteams: { width: 'Full' },
      body: [
        { type: 'TextBlock', weight: 'Bolder', wrap: true,
          text: `Received a message from: ${url ? `[${label(title)}](${url})` : label(title)}` },
        ...[false, true].map(open => ({
          type: 'ColumnSet', id: open ? 'receivedHide' : 'receivedShow', isVisible: !open,
          selectAction: { type: 'Action.ToggleVisibility', title: open ? 'Hide message' : 'Show message', targetElements: targets },
          columns: [{ type: 'Column', width: 'auto', items: [
            { type: 'TextBlock', text: open ? 'Hide message' : 'Show message', color: 'Accent', size: 'Small' },
          ] }],
        })),
        { type: 'TextBlock', id: 'receivedContent', isVisible: false, wrap: true, text: content },
      ],
    } }],
  };
  if (Buffer.byteLength(JSON.stringify(activity), 'utf8') > 24_000)
    throw new Error('Received session message exceeds the Teams card size limit; full text is in the SDK transcript');
  return activity;
}
