// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { ExternalToolPolicy } from '../dist/agent/external-tool-gate.js';
import { openDb, migrate } from '../dist/db.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { ConversationMembersRepo } from '../dist/repo/conversation-members.js';
import { SessionsRepo } from '../dist/repo/sessions.js';
import { EventsRepo } from '../dist/repo/events.js';
import { ReplyResultsRepo } from '../dist/repo/reply-results.js';
import { PendingEventsRepo } from '../dist/repo/pending-events.js';
import { BotMessagesRepo } from '../dist/repo/bot-messages.js';
import { MainAgentOverridesRepo } from '../dist/repo/main-agent-overrides.js';
import { Orchestrator } from '../dist/agent/orchestrator.js';

const ROOT = '19:channel-root@thread.tacv2';
const THREAD = `${ROOT};messageid=1700000000100`;
const TENANT = '11111111-1111-4111-8111-111111111111';
const OWNER = '22222222-2222-4222-8222-222222222222';
const SELF = '33333333-3333-4333-8333-333333333333';
const PEER = '44444444-4444-4444-8444-444444444444';
const HANDLE = `<at>Target Twin:28:${PEER}</at>`;

function fixture(t, { enabled = true, directory = { ok: true, peers: [] }, externalToolPolicy, guardrailSetupPromptEnabled = false } = {}) {
  const db = openDb(':memory:');
  migrate(db);
  t.after(() => db.close());
  const conversations = new ConversationsRepo(db);
  const members = new ConversationMembersRepo(db);
  const events = new EventsRepo(db);
  const sessions = new SessionsRepo(db);
  const botMessages = new BotMessagesRepo(db);
  const replyResults = new ReplyResultsRepo(db);
  const pendingEvents = new PendingEventsRepo(db);
  const mainOverrides = new MainAgentOverridesRepo(db);

  for (const id of [ROOT, THREAD]) {
    conversations.upsertOnActivity({
      id,
      kind: 'channel',
      serviceUrl: 'https://smba.trafficmanager.net/amer/',
      tenantId: TENANT,
      displayNameHint: id === ROOT ? 'Test Channel' : 'Test Thread',
    });
    conversations.setEnabled(id, true);
  }

  const discovery = [];
  const sent = [];
  const workers = [];
  let inputSequence = 0;

  const relay = {
    isConnected: () => true,
    async listPeers(id) {
      discovery.push(id);
      return typeof directory === 'function' ? directory(id) : directory;
    },
    async sendActivity(request) {
      sent.push(request);
      return { ok: true, messageId: `teams-msg-${sent.length}` };
    },
    async updateActivity() { return { ok: true }; },
    async deleteActivity() { return { ok: true }; },
    async sendTyping() {},
  };

  const orchestrator = new Orchestrator({
    botAppId: SELF,
    botDisplayName: 'Self Twin',
    ownerUpn: 'owner@example.test',
    ownerAadId: OWNER,
    tenantId: TENANT,
    twinPeerNetworkEnabled: enabled,
    guardrailSetupPromptEnabled,
    externalToolPolicy,
    mentionCompose: { botAppId: SELF, displayName: 'Self Twin' },
    conversations,
    members,
    events,
    sessions,
    botMessages,
    replyResults,
    pendingEvents,
    mainOverrides,
    relay,
    output: relay,
    listPeers: (id) => relay.listPeers(id),
    log: () => {},
    createWorker: (options) => {
      const worker = {
        options,
        turns: [],
        pushUserTurn(text, meta) { this.turns.push({ text, meta }); },
        isBusy: () => false,
        hasLiveSession: () => false,
        currentSessionId: () => undefined,
        setModel: () => {},
        shutdown: async () => {},
        shutdownAndWait: async () => {},
      };
      workers.push(worker);
      return worker;
    },
  });

  const start = async (conversationId = THREAD, source = 'teams') => {
    await orchestrator.handle({
      conversationId,
      serviceUrl: 'https://smba.trafficmanager.net/amer/',
      tenantId: TENANT,
      kind: 'channel',
      provenanceSource: source,
      eventSource: source === 'schedule' ? 'schedule' : 'user',
      actorAadId: OWNER,
      actorName: 'Owner',
      activityId: `input-${source}-${++inputSequence}`,
      botMentioned: true,
      text: `Invite ${HANDLE}`,
    });
    return workers.at(-1);
  };

  const reply = async (worker, body = `${HANDLE} please review`) => {
    const meta = worker.turns.at(-1).meta;
    await worker.options.onReply(`<reply>${body}</reply>`, meta);
  };

  const failures = () => db
    .prepare("SELECT raw_json FROM events WHERE kind = 'botPostFailed' ORDER BY ts ASC")
    .all()
    .map((row) => JSON.parse(row.raw_json));

  t.after(async () => { await orchestrator.shutdown(); });

  return { db, events, conversations, members, replyResults, relay, orchestrator, discovery, sent, start, reply, failures, workers };
}

function setupFixture(t, { firstError = 'NO_THREAD_REF', retryError, reminderError } = {}) {
  const f = fixture(t, { guardrailSetupPromptEnabled: true });
  const targeted = [], edits = [], cardEdits = [];
  f.relay.hasRelayCapability = cap => ['owner-targeted-cards-v1', 'guardrail-setup-cards-v1'].includes(cap);
  f.relay.sendOwnerTargetedCard = async request => {
    targeted.push(request);
    const code = f.sent.some(sent => sent.conversationId === request.conversationId) ? retryError : firstError;
    if (code === 'throw') throw new Error('Delivery failed');
    return code ? { error: { code, message: 'Not delivered' } } : { messageId: 'private-card' };
  };
  if (reminderError) f.relay.sendActivity = async request => {
    f.sent.push(request);
    return { error: { code: reminderError, message: 'Reminder failed' } };
  };
  f.relay.updateActivity = async request => { edits.push(request); return { messageId: request.messageId }; };
  f.relay.updateOwnerTargetedCard = async request => { cardEdits.push(request); return { messageId: request.messageId }; };
  const peer = messageId => f.orchestrator.handlePeerMessage({
    messageId, contextId: 'context', conversationId: THREAD,
    senderBotId: PEER, targetBotId: SELF, text: 'Please collaborate.',
    channelContext: { serviceUrl: 'https://example.test/', tenantId: TENANT, kind: 'channel', channelId: ROOT },
  });
  return { ...f, targeted, edits, cardEdits, peer };
}

test('a Peer-started thread retries the private setup card quietly and stays blocked until owner action', async t => {
  const f = setupFixture(t);
  await f.peer('peer-first');
  assert.equal(f.events.get('peer-first')?.kind, 'botFiltered');
  assert.equal(f.workers.length, 0);
  assert.deepEqual(f.targeted.map(r => [r.conversationId, r.notifyOwner, r.reminderKind]),
    [[THREAD, true, 'guardrail-setup'], [THREAD, false, undefined]]);
  assert.equal(f.sent.length, 1);
  assert.equal(f.sent[0].conversationId, THREAD);
  assert.match(f.sent[0].activity.text, /Console/);
  assert.equal(f.sent[0].activity.attachments, undefined);
  assert.equal(f.edits.length, 1);
  assert.equal(f.edits[0].messageId, 'teams-msg-1');
  assert.equal(f.edits[0].conversationId, THREAD);
  assert.equal(f.edits[0].activity.attachments, undefined);
  assert.match(f.edits[0].activity.text, /private safety & guardrails setup card/i);
  await f.peer('peer-second');
  assert.equal(f.workers.length, 0);
  assert.equal(f.targeted.length, 2);
  assert.equal(f.sent.length, 1);

  const submit = actorAadId => f.orchestrator.handleGuardrailSetupCardAction({
    conversationId: THREAD, conversationType: 'channel', tenantId: TENANT,
    actorAadId, actorMri: `8:orgid:${actorAadId}`, botAppId: SELF, replyToId: 'private-card',
    value: { action: 'guardrailSetup', operation: 'ignore_chat', scopeId: ROOT, conversationId: THREAD, botAppId: SELF },
  });
  assert.equal((await submit(PEER)).code, 'UNAUTHORIZED');
  assert.equal((await submit(OWNER)).decision, 'ignored');
  assert.equal(f.cardEdits[0].messageId, 'private-card');
  await f.peer('peer-after-owner');
  assert.equal(f.workers.at(-1).turns.length, 1);
});

for (const [name, options, attempts] of [
  ['private retry rejected', { retryError: 'FORBIDDEN' }, 2],
  ['private retry throws', { retryError: 'throw' }, 2],
  ['unrelated failure', { firstError: 'FORBIDDEN' }, 1],
  ['reminder failed', { reminderError: 'SEND_FAILED' }, 1],
  ['group chat', { group: true }, 1],
]) {
  test(`setup stays private and pending without duplicate reminders: ${name}`, async t => {
    const f = setupFixture(t, options);
    const conversationId = options.group ? '19:fixture@thread.v2' : THREAD;
    await f.orchestrator.handle({
      conversationId, kind: options.group ? 'groupChat' : 'channel', serviceUrl: 'https://example.test/',
      tenantId: TENANT, provenanceSource: 'bot', actorBotId: PEER, actorName: 'Peer',
      eventSource: 'system', activityId: 'peer-message', text: 'Please collaborate.',
    });
    assert.equal(f.targeted.length, attempts);
    assert.equal(f.sent.length, 1);
    assert.equal(f.sent[0].activity.attachments, undefined);
    assert.equal(f.edits.length, 0);
    assert.equal(f.workers.length, 0);
    const conv = f.conversations.getEffective(conversationId);
    assert.equal(conv.guardrailReviewState, 'pending');
    if (options.reminderError) assert.equal(conv.guardrailReviewCardJson, null);
    else assert.deepEqual(JSON.parse(conv.guardrailReviewCardJson).cards, []);
  });
}

test('restricted replies notify only current verified peers, never from interim or provisional output', async t => {
  const dir = mkdtempSync(join(tmpdir(), 'peer-destination-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const policy = new ExternalToolPolicy(join(dir, 'policy.json'));
  let directory = { ok: true, peers: [{ botId: PEER, displayName: 'Target Twin' }, { botId: SELF, displayName: 'Self Bot' }] };
  const f = fixture(t, { externalToolPolicy: policy, directory: () => directory });
  const foreign = 'dddddddd-dddd-4ddd-8ddd-dddddddddddd';
  f.members.upsert({ conversationId: ROOT, mri: `28:${foreign}`, displayName: 'Foreign Bot' });
  f.members.upsert({ conversationId: ROOT, mri: '29:other', aadOid: 'eeeeeeee-eeee-4eee-8eee-eeeeeeeeeeee', displayName: 'Other Person' });
  const conv = f.conversations.get(THREAD);
  const meta = { source: 'bot', actorBotId: PEER };
  const content = `${HANDLE} @[Foreign Bot](28:${foreign}) @[Self Bot](28:${SELF}) @Other Person`;
  for (const tools of [undefined, [], ['builtin:view']]) {
    policy.set(tools ? 'custom' : 'none', tools, true);
    const count = f.sent.length;
    const receipt = await f.orchestrator.postFusionReply(conv, `<reply>${content}</reply>`, meta);
    assert.equal(receipt.posted, false);
    assert.equal(f.sent.length, count);
    await f.orchestrator.sendRestrictedReply(conv, content, meta);
    const activity = f.sent.at(-1).activity;
    assert.deepEqual(activity.entities.map(e => e.mentioned.id), [`28:${PEER}`]);
    assert.equal(activity.attachments, undefined);
    assert.equal(f.orchestrator.buildRestrictedActivity(THREAD, content, undefined, meta).entities, undefined);
  }
  directory = { ok: false, error: { code: 'TIMEOUT', message: 'offline' } };
  await f.orchestrator.sendRestrictedReply(conv, HANDLE, meta);
  assert.equal(f.sent.at(-1).activity.entities, undefined, 'a cached peer cannot qualify after discovery fails');
  directory = { ok: true, peers: [{ botId: PEER, displayName: 'Target Twin' }] };
  await f.orchestrator.sendRestrictedReply(conv, HANDLE, { source: 'teams' });
  assert.equal(f.sent.at(-1).activity.entities, undefined, 'no identified caller');
});

test('unknown structured name-only mentions fail closed when Peer discovery is unavailable', async (t) => {
  const f = fixture(t, { directory: { ok: false, error: { code: 'TIMEOUT', message: 'offline' } } });
  const worker = await f.start();
  worker.options.onTurnStart(worker.turns.at(-1).meta);
  await f.reply(worker, '<at>Target Twin</at> please review');
  assert.deepEqual(f.sent, []);
  assert.equal(f.failures()[0].code, 'MENTION_UNRESOLVED');
  assert.deepEqual(f.failures()[0].unresolvedMentionNames, ['Target Twin']);
  assert.equal(f.failures()[0].peerDiscoveryAvailable, false);
  assert.equal(f.failures()[0].unresolvedPeerBotIds, undefined, 'an unknown name is not assumed to be a bot');
});

test('unresolved non-bot structured names degrade to plain text when Peer discovery succeeds', async (t) => {
  const f = fixture(t, { directory: { ok: true, peers: [{ botId: PEER, displayName: 'Target Twin' }] } });
  const person = 'dddddddd-dddd-4ddd-8ddd-dddddddddddd';
  f.members.upsert({ conversationId: ROOT, mri: '29:person', aadOid: person, displayName: 'Person Example (Vendor)' });
  const worker = await f.start(THREAD, 'teams');
  const meta = worker.turns.at(-1).meta;
  worker.options.onTurnStart(meta);
  await f.reply(worker, '<at>Person Example</at> here are my capabilities');
  await worker.options.onTurnEnd(meta, false);
  worker.options.onTurnComplete([meta.originEventId]);
  assert.deepEqual(f.failures(), []);
  assert.equal(f.sent.length, 1);
  assert.equal(f.sent[0].conversationId, THREAD);
  assert.equal(f.sent[0].activity.text, '@Person Example here are my capabilities');
  assert.equal(f.sent[0].activity.entities, undefined);
  assert.equal(f.events.get(meta.originEventId).deliveryStatus, 'answered');
  assert.equal(f.db.prepare('SELECT count(*) AS n FROM reply_results').get().n, 1);

  // Exact token still delivers a native Teams mention alongside a qualified Peer bot.
  const followup = await f.start(THREAD, 'teams');
  const correctedMeta = followup.turns.at(-1).meta;
  followup.options.onTurnStart(correctedMeta);
  await f.reply(followup, `<at>Person Example (Vendor):${person}</at> and ${HANDLE} please review`);
  await followup.options.onTurnEnd(correctedMeta, false);
  followup.options.onTurnComplete([correctedMeta.originEventId]);
  assert.equal(f.sent.length, 2);
  assert.deepEqual(f.sent[1].activity.entities.map((entity) => entity.mentioned.id), ['29:person', `28:${PEER}`]);
  assert.equal(f.events.get(correctedMeta.originEventId).deliveryStatus, 'answered');
});

test('a mention blocked during Peer discovery failure fails consumed inputs, posts one routed notice, and permits recovery', async (t) => {
  const f = fixture(t, { directory: { ok: false, error: { code: 'TIMEOUT', message: 'offline' } } });
  const person = 'dddddddd-dddd-4ddd-8ddd-dddddddddddd';
  f.members.upsert({ conversationId: ROOT, mri: '29:person', aadOid: person, displayName: 'Person Example (Vendor)' });
  const worker = await f.start(THREAD, 'teams');
  const meta = worker.turns.at(-1).meta;
  const coalesced = f.events.append({
    conversationId: THREAD, source: 'user', actorKind: 'user', kind: 'message', text: 'Also explain sessions',
    deliveryStatus: 'delivered', raw: {},
  });
  worker.options.onTurnStart(meta);
  await f.reply(worker, '<at>Person Example</at> here are my capabilities');
  await f.reply(worker, '<at>Person Example</at> here is how sessions work');
  assert.equal(f.sent.length, 0, 'do not guess an identity or downgrade an invitation while Peer discovery is unavailable');
  await worker.options.onTurnEnd(meta, false);
  worker.options.onTurnComplete([meta.originEventId, coalesced.id]);
  assert.equal(f.events.get(meta.originEventId).deliveryStatus, 'failed');
  assert.equal(f.events.get(coalesced.id).deliveryStatus, 'failed');
  assert.equal(f.sent.length, 1, 'one failure notice for the whole turn');
  assert.equal(f.sent[0].conversationId, THREAD);
  assert.match(f.sent[0].activity.text, /MENTION_UNRESOLVED/);
  assert.equal(f.sent[0].activity.entities, undefined, 'the notice itself cannot fail mention resolution');
  assert.equal(f.db.prepare('SELECT count(*) AS n FROM reply_results').get().n, 0);

  const followup = await f.start(THREAD, 'teams');
  const correctedMeta = followup.turns.at(-1).meta;
  followup.options.onTurnStart(correctedMeta);
  await f.reply(followup, `<at>Person Example (Vendor):${person}</at> here are my capabilities`);
  await followup.options.onTurnEnd(correctedMeta, false);
  followup.options.onTurnComplete([correctedMeta.originEventId]);
  assert.equal(f.sent.length, 2);
  assert.equal(f.sent[1].conversationId, THREAD);
  assert.equal(f.sent[1].activity.entities[0].mentioned.id, '29:person');
  assert.match(f.sent[1].activity.text, /<at>Person Example \(Vendor\)<\/at>/);
  assert.equal(f.events.get(correctedMeta.originEventId).deliveryStatus, 'answered');
  assert.equal(f.db.prepare('SELECT count(*) AS n FROM reply_results').get().n, 1);
});

test('a Peer qualification failure notice does not send the invitation or turn a failed request into answered', async (t) => {
  const f = fixture(t, { directory: { ok: true, peers: [] } });
  const worker = await f.start(THREAD, 'teams');
  const meta = worker.turns.at(-1).meta;
  worker.options.onTurnStart(meta);
  await f.reply(worker);
  await worker.options.onTurnEnd(meta, false);
  worker.options.onTurnComplete([meta.originEventId]);
  assert.equal(f.events.get(meta.originEventId).deliveryStatus, 'failed');
  assert.equal(f.sent.length, 1);
  assert.match(f.sent[0].activity.text, /PEER_INVITATION_UNRESOLVED/);
  assert.equal(f.sent[0].activity.entities, undefined);
  assert.equal(f.sent[0].activity.channelData?.twinCommittedMessage, undefined);
});

test('a failed failure-notice delivery stays failed and records its transport outcome', async (t) => {
  const f = fixture(t, { directory: { ok: true, peers: [] } });
  f.relay.sendActivity = async (request) => {
    f.sent.push(request);
    return { error: { code: 'SEND_FAILED', message: 'Teams unavailable' } };
  };
  const worker = await f.start(THREAD, 'teams');
  const meta = worker.turns.at(-1).meta;
  worker.options.onTurnStart(meta);
  await f.reply(worker);
  await worker.options.onTurnEnd(meta, false);
  worker.options.onTurnComplete([meta.originEventId]);
  assert.equal(f.events.get(meta.originEventId).deliveryStatus, 'failed');
  assert.equal(f.sent.length, 1, 'no recursive failure notices or retry loop');
  const notice = f.db.prepare("SELECT raw_json FROM events WHERE json_extract(raw_json, '$.op') = 'mention-failure-notice'").get();
  assert.equal(JSON.parse(notice.raw_json).delivery, 'failed');
});

test('aborted mention failure skips notice and mention failure state does not leak to a subsequent turn completion', async (t) => {
  const f = fixture(t, { directory: { ok: true, peers: [] } });
  const worker = await f.start(THREAD, 'teams');
  const abortedMeta = worker.turns.at(-1).meta;
  worker.options.onTurnStart(abortedMeta);
  await f.reply(worker);
  await worker.options.onTurnEnd(abortedMeta, true);
  assert.equal(f.sent.length, 0, 'aborted turn must not post a failure notice');

  // Completion without an intervening onTurnStart must not inherit aborted failure state.
  const nativeInput = f.events.append({
    conversationId: THREAD, source: 'user', actorKind: 'user', kind: 'message', text: 'Follow-up after abort',
    deliveryStatus: 'delivered', raw: {},
  });
  worker.options.onTurnComplete([nativeInput.id]);
  assert.equal(f.events.get(nativeInput.id).deliveryStatus, 'answered');

  // Non-aborted failure consumes its flag once and cannot leak into a subsequent completion without onTurnStart.
  const failedWorker = await f.start(THREAD, 'teams');
  const failedMeta = failedWorker.turns.at(-1).meta;
  failedWorker.options.onTurnStart(failedMeta);
  await f.reply(failedWorker);
  await failedWorker.options.onTurnEnd(failedMeta, false);
  failedWorker.options.onTurnComplete([failedMeta.originEventId]);
  assert.equal(f.events.get(failedMeta.originEventId).deliveryStatus, 'failed');

  const subsequent = f.events.append({
    conversationId: THREAD, source: 'user', actorKind: 'user', kind: 'message', text: 'Subsequent native input',
    deliveryStatus: 'delivered', raw: {},
  });
  failedWorker.options.onTurnComplete([subsequent.id]);
  assert.equal(f.events.get(subsequent.id).deliveryStatus, 'answered');
});
