// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { test } from 'node:test';
import { openDb, migrate } from '../dist/db.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { SessionsRepo } from '../dist/repo/sessions.js';
import { EventsRepo } from '../dist/repo/events.js';
import { PendingEventsRepo } from '../dist/repo/pending-events.js';
import { ConversationMembersRepo } from '../dist/repo/conversation-members.js';
import { GlobalUsersRepo } from '../dist/repo/global-users.js';
import { BotMessagesRepo } from '../dist/repo/bot-messages.js';
import { SchedulesRepo } from '../dist/schedule/repo.js';
import { UserTelemetryRepo } from '../dist/repo/user-telemetry.js';
import { MessageChecks } from '../dist/agent/message-checks.js';
import { Orchestrator } from '../dist/agent/orchestrator.js';
import { personalTeamsChatId } from '../dist/teams-links.js';

const OWNER = '11111111-1111-4111-8111-111111111111';
const BOT = '22222222-2222-4222-8222-222222222222';
const TENANT = '33333333-3333-4333-8333-333333333333';

function makeFixture(t, review) {
  const db = openDb(':memory:');
  migrate(db);
  const conversations = new ConversationsRepo(db);
  const sessions = new SessionsRepo(db);
  const events = new EventsRepo(db);
  const members = new ConversationMembersRepo(db);
  const users = new GlobalUsersRepo(db);
  const botMessages = new BotMessagesRepo(db);
  const telemetry = new UserTelemetryRepo(db);
  const sent = [];
  const updated = [];
  const checks = new MessageChecks(events, { mode: 'on', costConsent: 'fork-authorization-retry-v1' }, {
    async shutdown() {},
    async check(input) { return review(input); },
  }, async () => {}, usage => telemetry.record(usage));
  const orchestrator = new Orchestrator({
    botAppId: BOT,
    tenantId: TENANT,
    ownerUpn: 'owner@example.invalid',
    ownerAadId: OWNER,
    messageChecks: checks,
    model: 'DIFFERENT-GLOBAL-DEFAULT',
    conversations,
    sessions,
    events,
    pendingEvents: new PendingEventsRepo(db),
    members,
    users,
    botMessages,
    schedules: new SchedulesRepo(db),
    log() {},
    relay: {
      async sendActivity(request) { sent.push(structuredClone(request)); return { messageId: `sent-${sent.length}` }; },
      async updateActivity(request) { updated.push(structuredClone(request)); return { messageId: request.messageId }; },
      async deleteActivity() { return {}; },
      async sendTyping() {},
      async sendReaction() { return {}; },
    },
  });
  t.after(() => {
    orchestrator._nativeCardTracker?.dispose();
    db.close();
  });
  return { conversations, sessions, events, members, users, sent, updated, orchestrator };
}

test('twinMessageCheckView resolves group threads, 1:1 threads, personal rotation, pagination, and ownerMri while rejecting cross-thread or non-owner thread-root invokes', async (t) => {
  const longDraft = `PRIVATE_THREAD_DRAFT_${'x'.repeat(13_500)}_PAGE_TWO_MARKER`;
  const f = makeFixture(t, async () => ({
    verdict: 'needs_review',
    code: 'completed',
    reason: 'PRIVATE_THREAD_REASON',
    credits: { status: 'unknown' },
  }));

  const attachWorker = (convId) => {
    f.sessions.upsert(convId, `business-${convId}`);
    f.events.markAuthorizationSession(convId, `business-${convId}`);
    const worker = {
      currentSessionId: () => `business-${convId}`,
      currentModelId: async () => 'ACTUAL-BUSINESS-MODEL',
      capturedCreditIdentity: () => OWNER,
      reviewSource: () => ({
        sessionId: `business-${convId}`,
        auth: async () => ({}),
        fork: async () => 'synthetic-review',
        deleteFork: async () => {},
      }),
      publicationGuard: () => ({ current: () => true, dispose() {} }),
    };
    f.orchestrator.workers.set(convId, { worker });
  };

  // 1. Group chat message thread (owner MRI only cached on parent group chat)
  const groupParentId = '19:group-thread-parent@thread.v2';
  f.conversations.upsertOnActivity({
    id: groupParentId, kind: 'groupChat', serviceUrl: 'https://relay.example.invalid/', tenantId: TENANT,
  });
  f.conversations.recordChatAddress(groupParentId, groupParentId, '200');
  const groupThread = f.conversations.createChatThread(groupParentId, groupParentId, '200', 'Group thread A');
  f.conversations.setEnabled(groupParentId, true);
  f.members.upsert({ conversationId: groupParentId, mri: '29:group-parent-owner', aadOid: OWNER, displayName: 'Owner' });
  attachWorker(groupThread.id);

  await f.orchestrator.opSend(f.conversations.getEffective(groupThread.id), longDraft);
  assert.equal(f.sent.length, 1);
  assert.equal(f.sent[0].conversationId, groupParentId);
  const groupCard = f.sent[0].activity.attachments[0].content;
  assert.deepEqual(groupCard.refresh.userIds, ['29:group-parent-owner'], 'group thread card resolves ownerMri via chatParentId');
  const groupNoticeId = groupCard.refresh.action.data.noticeId;
  const groupCardMsgId = 'sent-1';

  const groupInvoke = (overrides = {}) => ({
    type: 'invoke', name: 'adaptiveCard/action',
    conversation: { id: groupParentId, conversationType: 'groupChat', tenantId: TENANT },
    channelData: { chat: { id: groupParentId }, replyChain: { id: '200' } },
    recipient: { id: `28:${BOT}` },
    replyToId: groupCardMsgId,
    from: { id: '29:group-parent-owner', aadObjectId: OWNER },
    value: { action: { type: 'Action.Execute', verb: 'twinMessageCheckView', data: { noticeId: groupNoticeId, page: 0 } } },
    ...overrides,
  });

  // Exact card replyToId works for owner & non-owner (public card)
  const groupOwnerExact = f.orchestrator.adaptiveCardView(groupInvoke());
  assert.match(JSON.stringify(groupOwnerExact), /PRIVATE_THREAD_DRAFT_/);
  assert.match(JSON.stringify(groupOwnerExact), /PRIVATE_THREAD_REASON/);

  const groupOtherExact = f.orchestrator.adaptiveCardView(groupInvoke({
    from: { id: '29:other-member', aadObjectId: '44444444-4444-4444-8444-444444444444' },
  }));
  assert.doesNotMatch(JSON.stringify(groupOtherExact), /PRIVATE_THREAD_DRAFT_|PRIVATE_THREAD_REASON/);
  assert.deepEqual(groupOtherExact.refresh.userIds, ['29:group-parent-owner']);

  // Thread-root replyToId works for owner including pagination (Next page -> page 1)
  const groupOwnerRootPage0 = f.orchestrator.adaptiveCardView(groupInvoke({ replyToId: '200' }));
  assert.match(JSON.stringify(groupOwnerRootPage0), /PRIVATE_THREAD_DRAFT_/);
  const nextAction = groupOwnerRootPage0.actions.find(a => a.title === 'Next page');
  assert.ok(nextAction, 'multi-page owner view offers Next page');
  const groupOwnerRootPage1 = f.orchestrator.adaptiveCardView(groupInvoke({
    replyToId: '200',
    value: { action: nextAction },
  }));
  assert.match(JSON.stringify(groupOwnerRootPage1), /_PAGE_TWO_MARKER/);

  // Non-owner, bot, and mismatched thread context must be rejected
  for (const bad of [
    { replyToId: '200', from: { id: '29:other-member', aadObjectId: '44444444-4444-4444-8444-444444444444' } },
    { replyToId: '200', from: { id: '28:other-bot', aadObjectId: OWNER } },
    { replyToId: '201' },
    { channelData: { chat: { id: groupParentId }, replyChain: { id: '201' } } },
    { channelData: { chat: { id: '19:other-group@thread.v2' }, replyChain: { id: '200' } } },
    { conversation: { id: groupParentId, conversationType: 'personal', tenantId: TENANT } },
    { conversation: { id: '19:other-group@thread.v2', conversationType: 'groupChat', tenantId: TENANT } },
  ]) {
    assert.throws(() => f.orchestrator.adaptiveCardView(groupInvoke(bad)), /MESSAGE_CHECK_CARD_BINDING_MISMATCH/);
  }

  // reconcileMessageCheckNotice still works for the group thread notice and preserves ownerMri
  const groupNotice = f.events.get(groupNoticeId);
  const groupCandidateId = JSON.parse(groupNotice.rawJson).candidateEventId;
  await f.orchestrator.reconcileMessageCheckNotice(groupCandidateId, 'superseded');
  assert.equal(f.updated.length, 1);
  assert.equal(f.updated[0].messageId, groupCardMsgId);
  assert.deepEqual(f.updated[0].activity.attachments[0].content.refresh.userIds, ['29:group-parent-owner']);

  // 2. 1:1 personal message thread + personal opaque conversation ID rotation + global users MRI fallback
  const personalParentId = 'a:personal-main-check';
  const personalChatId = personalTeamsChatId(OWNER, BOT);
  const personalIdentity = { tenantId: TENANT, botAppId: BOT, userId: OWNER };
  f.conversations.upsertOnActivity({
    id: personalParentId, kind: 'personal', serviceUrl: 'https://relay.example.invalid/',
    tenantId: TENANT, personalIdentity,
  });
  f.conversations.recordChatAddress(personalParentId, personalChatId, '100');
  const personalThread = f.conversations.createChatThread(personalParentId, personalChatId, '100', 'Personal thread A');
  f.conversations.setEnabled(f.conversations.configScopeId(personalParentId), true);
  f.users.recordSeen(OWNER, 'Owner', Date.now(), '29:global-owner-mri');
  attachWorker(personalThread.id);

  const personalAudit = f.events.append({
    conversationId: personalThread.id, source: 'system', actorKind: 'system', kind: 'messageCheck',
    raw: { messageCheck: { verdict: 'needs_review', code: 'completed', reason: 'PRIVATE_PERSONAL_REASON' } },
  });
  const personalCandidate = f.events.append({
    conversationId: personalThread.id, source: 'bot', actorKind: 'bot', kind: 'botPosted',
    text: 'PRIVATE_PERSONAL_DRAFT', raw: { rai: { state: 'needs_review', checkId: personalAudit.id } },
  });
  await f.orchestrator.messageCheckRejected(
    personalThread.id,
    { verdict: 'needs_review', code: 'completed' },
    personalCandidate.id,
  );
  assert.equal(f.sent.length, 2);
  const personalCard = f.sent[1].activity.attachments[0].content;
  assert.deepEqual(personalCard.refresh.userIds, ['29:global-owner-mri'], 'personal thread card falls back to global user MRI');
  const personalNoticeId = personalCard.refresh.action.data.noticeId;
  const personalCardMsgId = 'sent-2';

  const personalInvoke = (overrides = {}) => ({
    type: 'invoke', name: 'adaptiveCard/action',
    conversation: { id: personalParentId, conversationType: 'personal', tenantId: TENANT },
    channelData: { chat: { id: personalChatId }, replyChain: { id: '100' } },
    recipient: { id: `28:${BOT}` },
    replyToId: personalCardMsgId,
    from: { id: '29:global-owner-mri', aadObjectId: OWNER },
    value: { action: { type: 'Action.Execute', verb: 'twinMessageCheckView', data: { noticeId: personalNoticeId, page: 0 } } },
    ...overrides,
  });

  // Exact card & thread-root work on original and rotated personal conversation ID
  for (const convId of [personalParentId, 'a:personal-rotated-check']) {
    for (const replyToId of [personalCardMsgId, '100']) {
      const view = f.orchestrator.adaptiveCardView(personalInvoke({
        conversation: { id: convId, conversationType: 'personal', tenantId: TENANT },
        replyToId,
      }));
      assert.match(JSON.stringify(view), /PRIVATE_PERSONAL_DRAFT/);
      assert.match(JSON.stringify(view), /PRIVATE_PERSONAL_REASON/);
    }
  }

  // Wrong personal user, other personal thread root, wrong replyChain, wrong conversationType rejected
  for (const bad of [
    {
      conversation: { id: 'a:other-user-personal', conversationType: 'personal', tenantId: TENANT },
      from: { id: '29:other-user', aadObjectId: '55555555-5555-4555-8555-555555555555' },
    },
    { replyToId: '101' },
    { channelData: { chat: { id: personalChatId }, replyChain: { id: '101' } } },
    { channelData: { chat: { id: '19:other@unq.gbl.spaces' }, replyChain: { id: '100' } } },
    { conversation: { id: personalParentId, conversationType: 'groupChat', tenantId: TENANT } },
  ]) {
    assert.throws(() => f.orchestrator.adaptiveCardView(personalInvoke(bad)), /MESSAGE_CHECK_CARD_BINDING_MISMATCH/);
  }

  // 3. Channel post must still require exact card messageId (never thread root)
  const channelPostId = '19:chan-check@thread.tacv2;messageid=400';
  f.conversations.upsertOnActivity({
    id: channelPostId, kind: 'channel', serviceUrl: 'https://relay.example.invalid/', tenantId: TENANT,
  });
  f.conversations.setEnabled(f.conversations.configScopeId(channelPostId), true);
  attachWorker(channelPostId);

  await f.orchestrator.opSend(f.conversations.getEffective(channelPostId), 'PRIVATE_CHANNEL_DRAFT');
  assert.equal(f.sent.length, 3);
  const channelCard = f.sent[2].activity.attachments[0].content;
  const channelNoticeId = channelCard.refresh.action.data.noticeId;
  const channelCardMsgId = 'sent-3';

  const channelExact = f.orchestrator.adaptiveCardView({
    type: 'invoke', name: 'adaptiveCard/action',
    conversation: { id: channelPostId, conversationType: 'channel', tenantId: TENANT },
    recipient: { id: `28:${BOT}` },
    replyToId: channelCardMsgId,
    from: { id: '29:global-owner-mri', aadObjectId: OWNER },
    value: { action: { type: 'Action.Execute', verb: 'twinMessageCheckView', data: { noticeId: channelNoticeId, page: 0 } } },
  });
  assert.match(JSON.stringify(channelExact), /PRIVATE_CHANNEL_DRAFT/);
  assert.throws(() => f.orchestrator.adaptiveCardView({
    type: 'invoke', name: 'adaptiveCard/action',
    conversation: { id: channelPostId, conversationType: 'channel', tenantId: TENANT },
    recipient: { id: `28:${BOT}` },
    replyToId: '400',
    from: { id: '29:global-owner-mri', aadObjectId: OWNER },
    value: { action: { type: 'Action.Execute', verb: 'twinMessageCheckView', data: { noticeId: channelNoticeId, page: 0 } } },
  }), /MESSAGE_CHECK_CARD_BINDING_MISMATCH/);

  // 4. Unconfirmed notice (messageId: null) must be rejected even for owner thread-root invoke
  const unconfirmedNotice = f.events.append({
    conversationId: personalThread.id,
    source: 'system',
    actorKind: 'system',
    kind: 'message',
    text: 'Pending notice',
    raw: {
      op: 'message-check-notice',
      verdict: 'needs_review',
      code: 'completed',
      deliveryConversationId: personalThread.id,
      messageId: null,
      delivery: 'unknown',
    },
  });
  assert.throws(() => f.orchestrator.adaptiveCardView(personalInvoke({
    replyToId: '100',
    value: { action: { type: 'Action.Execute', verb: 'twinMessageCheckView', data: { noticeId: unconfirmedNotice.id, page: 0 } } },
  })), /MESSAGE_CHECK_CARD_BINDING_MISMATCH/);
});
