// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import Database from 'better-sqlite3';

import { migrate } from '../dist/db.js';
import { ConversationsRepo, chatThreadConversationId } from '../dist/repo/conversations.js';
import { PeerInvitationsRepo } from '../dist/repo/peer-invitations.js';

const OWNER = '11111111-1111-4111-8111-111111111111';
const LOCAL_BOT = 'aaaaaaaa-1111-4111-8111-111111111111';
const PEER_BOT = 'bbbbbbbb-2222-4222-8222-222222222222';
const TENANT = 'cccccccc-3333-4333-8333-333333333333';

test('group-chat thread peer invitations confirm against parent chatId receipt and claim reply', () => {
  const db = new Database(':memory:');
  migrate(db);
  const peerInvitations = new PeerInvitationsRepo(db);
  const groupChatId = '19:group-thread-parent@thread.v2';
  const threadConvId = chatThreadConversationId(groupChatId, 'groupChat', '1798025781894');
  assert.ok(threadConvId);

  const pending = peerInvitations.registerPending({
    originEventId: 'orig-chat-thread-1',
    initiatingOwnerAadId: OWNER,
    localBotId: LOCAL_BOT,
    targetBotId: PEER_BOT,
    conversationId: threadConvId,
    clientMessageId: 'cmsg-chat-thread-1',
  });
  assert.ok(pending);
  assert.equal(peerInvitations.hasInFlightPending({
    localBotId: LOCAL_BOT,
    targetBotId: PEER_BOT,
    conversationId: groupChatId,
  }), true, 'in-flight pending lookup matches parent groupChat conversationId');

  // Unrelated chat ID must not match.
  assert.equal(peerInvitations.confirmAccepted({
    clientMessageId: 'cmsg-chat-thread-1',
    teamsMessageId: 'teams-msg-wrong',
    conversationId: '19:other-chat@thread.v2',
    targetBotId: PEER_BOT,
    outboundPeerMessageId: 'peer-msg-wrong',
  }), null);

  const confirmed = peerInvitations.confirmAccepted({
    clientMessageId: 'cmsg-chat-thread-1',
    teamsMessageId: 'teams-msg-42',
    conversationId: groupChatId,
    targetBotId: PEER_BOT,
    outboundPeerMessageId: 'peer-msg-42',
    peerRequestId: `cmsg-chat-thread-1:${PEER_BOT}`,
    contextId: 'ctx-group-thread',
  });
  assert.ok(confirmed, 'confirmAccepted accepts parent groupChat conversationId from Relay receipt');
  assert.equal(confirmed.status, 'accepted');
  assert.equal(confirmed.conversationId, groupChatId);
  assert.equal(confirmed.outboundPeerMessageId, 'peer-msg-42');

  const claimed = peerInvitations.claimForReply({
    replyTo: 'peer-msg-42',
    localBotId: LOCAL_BOT,
    senderBotId: PEER_BOT,
    conversationId: groupChatId,
    replyMessageId: 'reply-42',
    replyEventId: 'evt-reply-42',
  });
  assert.equal(claimed.claimed, true);
  assert.equal(claimed.invitation.id, confirmed.id);

  // UUID-suffixed group-chat threads created via /fork or /diagnose also match parent chatId.
  const conversations = new ConversationsRepo(db);
  conversations.upsertOnActivity({
    id: groupChatId,
    kind: 'groupChat',
    serviceUrl: 'https://smba.trafficmanager.net/amer/',
    tenantId: TENANT,
    displayNameHint: 'Group Chat',
  });
  conversations.recordChatAddress(groupChatId, groupChatId);
  const forkedThread = conversations.createChatThread(groupChatId, groupChatId, null, 'Forked thread');
  conversations.bindChatThreadRoot(forkedThread.id, '1798025781895');
  peerInvitations.registerPending({
    originEventId: 'orig-chat-thread-fork',
    initiatingOwnerAadId: OWNER,
    localBotId: LOCAL_BOT,
    targetBotId: PEER_BOT,
    conversationId: forkedThread.id,
    clientMessageId: 'cmsg-chat-thread-fork',
  });
  assert.equal(peerInvitations.hasInFlightPending({
    localBotId: LOCAL_BOT,
    targetBotId: PEER_BOT,
    conversationId: groupChatId,
  }), true, 'UUID-suffixed chat thread matches parent groupChat conversationId');
  const confirmedFork = peerInvitations.confirmAccepted({
    clientMessageId: 'cmsg-chat-thread-fork',
    teamsMessageId: 'teams-msg-43',
    conversationId: groupChatId,
    targetBotId: PEER_BOT,
    outboundPeerMessageId: 'peer-msg-43',
  });
  assert.ok(confirmedFork, 'confirmAccepted accepts parent groupChat conversationId for UUID-suffixed chat thread');
  assert.equal(confirmedFork.conversationId, groupChatId);
});
