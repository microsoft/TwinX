// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import express from 'express';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { setImmediate as flush } from 'node:timers/promises';
import {
  NATIVE_ELICITATION_ACTION,
  NATIVE_ELICITATION_RELAY_CAP,
  NativeElicitationManager,
  isNativeElicitationCardAction,
  nativeElicitationCard,
  normalizeElicitationSchema,
  parseNativeElicitationCardAction,
  validateElicitationContent,
} from '../dist/agent/native-elicitations.js';
import { NATIVE_PERMISSION_RELAY_CAP } from '../dist/agent/native-permissions.js';
import { Orchestrator } from '../dist/agent/orchestrator.js';
import { RelayClient as InnerRelayClient } from '../dist/relay/client.js';
import { RelayClient as MainRelayClient } from '../dist/relay-client.js';
import { ConversationWorker } from '../dist/agent/worker.js';
import { openDb, migrate } from '../dist/db.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { SessionsRepo } from '../dist/repo/sessions.js';
import { PendingEventsRepo } from '../dist/repo/pending-events.js';
import { BotMessagesRepo } from '../dist/repo/bot-messages.js';
import { ConversationMembersRepo } from '../dist/repo/conversation-members.js';
import { GlobalUsersRepo } from '../dist/repo/global-users.js';
import { MainAgentOverridesRepo } from '../dist/repo/main-agent-overrides.js';
import { TestChatsRepo } from '../dist/repo/test-chats.js';
import { EventsRepo } from '../dist/repo/events.js';
import { TestChatEventsRepo } from '../dist/repo/test-chat-events.js';
import { SchedulesRepo } from '../dist/schedule/repo.js';
import { registerWebRoutes } from '../dist/web/server.js';
import { resolveConfigPaths } from '../dist/config.js';
import { SseBroker } from '../dist/web/sse-broker.js';

const BOT = '11111111-1111-4111-8111-111111111111';
const OWNER = '22222222-2222-4222-8222-222222222222';
const OTHER = '33333333-3333-4333-8333-333333333333';
const TENANT = '44444444-4444-4444-8444-444444444444';
const CONV = '19:elicit-thread@thread.tacv2;messageid=100';

const COMPUTER_USE_SCHEMA = {
  type: 'object',
  required: ['decision'],
  properties: {
    decision: {
      type: 'string',
      title: 'App approval',
      enum: ['allow', 'always'],
      enumNames: ['Allow', 'Always allow'],
      default: 'allow',
    },
  },
};

test('normalizeElicitationSchema and validateElicitationContent cover primitive MCP types, Teams coercion, and fail-closed errors', () => {
  const schema = {
    type: 'object',
    required: ['choice', 'count', 'agree'],
    properties: {
      choice: { type: 'string', title: 'Mode', oneOf: [{ const: 'fast', title: 'Fast' }, { const: 'safe', title: 'Safe' }] },
      tags: { type: 'array', title: 'Tags', items: { type: 'string', enum: ['a', 'b', 'c'] }, minItems: 1, maxItems: 2 },
      agree: { type: 'boolean', title: 'Confirm', default: false },
      count: { type: 'integer', title: 'Count', minimum: 1, maximum: 10 },
      email: { type: 'string', title: 'Email', format: 'email', maxLength: 64 },
    },
  };
  const { fields, unsupportedFields } = normalizeElicitationSchema(schema);
  assert.deepEqual(unsupportedFields, []);
  assert.equal(fields.length, 5);

  // Console strict validation succeeds on native types
  const okConsole = validateElicitationContent(fields, unsupportedFields, {
    choice: 'safe',
    tags: ['a', 'c'],
    agree: true,
    count: 5,
    email: 'owner@example.com',
  }, 'console');
  assert.equal(okConsole.ok, true);
  assert.deepEqual(okConsole.content, { choice: 'safe', tags: ['a', 'c'], agree: true, count: 5, email: 'owner@example.com' });

  // Teams card string coercion succeeds for boolean/integer (multi-select arrives pre-decoded from opaque c_<idx> tokens)
  const okTeams = validateElicitationContent(fields, unsupportedFields, {
    choice: 'fast',
    tags: ['a', 'b'],
    agree: 'false',
    count: '3',
    email: '',
  }, 'teams');
  assert.equal(okTeams.ok, true);
  assert.deepEqual(okTeams.content, { choice: 'fast', tags: ['a', 'b'], agree: false, count: 3 });

  // Rejects raw CSV string for multi-select (must be decoded via opaque choice indices)
  assert.equal(validateElicitationContent(fields, unsupportedFields, { choice: 'fast', tags: 'a, b', agree: true, count: 2 }, 'teams').ok, false);

  // Rejects bad enum, non-integer, out-of-range, invalid email, unknown keys, and unsupported fields
  assert.equal(validateElicitationContent(fields, unsupportedFields, { choice: 'bogus', agree: true, count: 2 }, 'console').ok, false);
  assert.equal(validateElicitationContent(fields, unsupportedFields, { choice: 'fast', agree: true, count: 2.5 }, 'console').ok, false);
  assert.equal(validateElicitationContent(fields, unsupportedFields, { choice: 'fast', agree: true, count: 99 }, 'console').ok, false);
  assert.equal(validateElicitationContent(fields, unsupportedFields, { choice: 'fast', agree: true, count: 2, email: 'not-an-email' }, 'console').ok, false);
  assert.equal(validateElicitationContent(fields, unsupportedFields, { choice: 'fast', agree: true, count: 2, extra: 'nope' }, 'console').ok, false);
  assert.equal(validateElicitationContent(fields, ['nestedObj'], { choice: 'fast', agree: true, count: 2 }, 'console').ok, false);
});

test('nativeElicitationCard renders 1-click quick-buttons with persistence warning for Computer Use and console-only fallback for oversized schemas', async () => {
  const sentCards = [];
  const mgr = new NativeElicitationManager({
    botAppId: BOT,
    ownerAadId: OWNER,
    teams: {
      sendCard: async ({ conversationId, card }) => {
        sentCards.push({ conversationId, card });
        return { delivery: { conversationId, messageId: `card-${sentCards.length}` } };
      },
      updateCard: async () => {},
    },
  });

  // Computer Use quick-buttons
  const cuView = await mgr.registerPending({
    conversationId: CONV,
    isTestChat: false,
    sessionId: 'sess-cu',
    sessionEpoch: 1,
    event: {
      requestId: 'req-cu',
      elicitationSource: 'computer-use',
      message: 'Allow Computer Use to interact with Notepad?',
      mode: 'form',
      requestedSchema: COMPUTER_USE_SCHEMA,
    },
    executionIdentity: 'Owner (owner@example.com)',
    submitDecision: async () => ({ success: true }),
    isSessionActive: () => true,
  });
  assert.equal(cuView.teamsFormMode, 'quick-buttons');
  assert.match(cuView.summary.persistenceWarning ?? '', /Always allow/i);
  const cuCard = sentCards[0].card;
  assert.equal(cuCard.actions.length, 3);
  assert.equal(cuCard.actions[0].title, 'Allow');
  assert.equal(cuCard.actions[0].style, 'positive');
  assert.equal(cuCard.actions[0].data.presetValue, 'allow');
  assert.equal(cuCard.actions[1].title, 'Always allow');
  assert.equal(cuCard.actions[1].style, undefined, 'Always allow must not be highlighted as positive default');
  assert.equal(cuCard.actions[1].data.presetValue, 'always');
  assert.equal(cuCard.actions[2].title, 'Decline');
  assert.equal(cuCard.actions[2].data.elicitationAction, 'decline');
  assert.ok(Buffer.byteLength(JSON.stringify(cuCard), 'utf8') <= 24_000);

  // Oversized (>6 fields) schema falls back to console-only card with Decline only
  const manyProps = {};
  for (let i = 0; i < 8; i++) manyProps[`field_${i}`] = { type: 'string', title: `Field ${i}` };
  const bigView = await mgr.registerPending({
    conversationId: CONV,
    isTestChat: false,
    sessionId: 'sess-big',
    sessionEpoch: 1,
    event: {
      requestId: 'req-big',
      elicitationSource: 'custom-mcp',
      message: 'Fill out 8 fields',
      requestedSchema: { type: 'object', properties: manyProps },
    },
    executionIdentity: 'Owner',
    submitDecision: async () => ({ success: true }),
    isSessionActive: () => true,
  });
  assert.equal(bigView.teamsFormMode, 'console-only');
  const bigCard = sentCards[1].card;
  assert.equal(bigCard.actions.length, 1);
  assert.equal(bigCard.actions[0].title, 'Decline');
  assert.equal(bigCard.actions[0].data.elicitationAction, 'decline');
});

test('parseNativeElicitationCardAction validates envelope, preset pairs, and f_<index> fields strictly', () => {
  const base = {
    action: NATIVE_ELICITATION_ACTION,
    botAppId: BOT,
    conversationId: CONV,
    sessionId: 'sess-1',
    requestId: 'req-1',
    digest: '0123456789abcdef0123456789abcdef',
    elicitationAction: 'accept',
  };
  assert.equal(isNativeElicitationCardAction(base), true);
  const parsedForm = parseNativeElicitationCardAction({ ...base, f_0: 'hello', f_1: 'true' });
  assert.deepEqual(parsedForm?.indexedInputs, { f_0: 'hello', f_1: 'true' });
  assert.equal(parseNativeElicitationCardAction({ ...base, presetField: 'decision', presetValue: 'allow' })?.presetValue, 'allow');
  // Rejects half-preset, unknown keys, non-primitive field values, invalid digest
  assert.equal(parseNativeElicitationCardAction({ ...base, presetField: 'decision' }), null);
  assert.equal(parseNativeElicitationCardAction({ ...base, unexpected: 'x' }), null);
  assert.equal(parseNativeElicitationCardAction({ ...base, f_0: { nested: true } }), null);
  assert.equal(parseNativeElicitationCardAction({ ...base, digest: 'short' }), null);
});

test('NativeElicitationManager enforces single-winner human-attributed RPC, card binding, fail-closed errors, and waiter settlement', async () => {
  const rpcCalls = [];
  const cardUpdates = [];
  let rpcResponse = { success: true };
  let active = true;

  const mgr = new NativeElicitationManager({
    botAppId: BOT,
    ownerAadId: OWNER,
    teams: {
      sendCard: async ({ conversationId }) => ({ delivery: { conversationId, messageId: 'card-msg-1' } }),
      updateCard: async ({ delivery, card }) => { cardUpdates.push({ delivery, card }); },
    },
  });

  const view = await mgr.registerPending({
    conversationId: CONV,
    isTestChat: false,
    sessionId: 'sess-1',
    sessionEpoch: 1,
    event: {
      requestId: 'req-1',
      elicitationSource: 'computer-use',
      message: 'Allow Notepad?',
      requestedSchema: COMPUTER_USE_SCHEMA,
    },
    executionIdentity: 'Owner',
    submitDecision: async (params) => { rpcCalls.push(params); return rpcResponse; },
    isSessionActive: () => active,
  });

  const waiter = mgr.waitForSettlement(CONV, 'sess-1', 'req-1');

  // Wrong digest / wrong bot / wrong Teams replyToId all fail closed
  assert.equal((await mgr.submitDecision({
    botAppId: BOT, conversationId: CONV, sessionId: 'sess-1', requestId: 'req-1',
    promptDigest: 'ffffffffffffffffffffffffffffffff', action: 'accept',
    content: { decision: 'allow' }, surface: 'console', principal: OWNER,
  })).code, 'DIGEST_MISMATCH');
  assert.equal((await mgr.submitDecision({
    botAppId: OTHER, conversationId: CONV, sessionId: 'sess-1', requestId: 'req-1',
    promptDigest: view.promptDigest, action: 'accept',
    content: { decision: 'allow' }, surface: 'console', principal: OWNER,
  })).code, 'BOT_MISMATCH');
  assert.equal((await mgr.submitDecision({
    botAppId: BOT, conversationId: CONV, sessionId: 'sess-1', requestId: 'req-1',
    promptDigest: view.promptDigest, action: 'accept',
    teamsPreset: { field: 'decision', value: 'allow' }, surface: 'teams', principal: OWNER, replyToId: 'wrong-card',
  })).code, 'CARD_MISMATCH');
  assert.equal(rpcCalls.length, 0);

  // Valid Teams click succeeds with human_response decisionContext and settles waiter
  const ok = await mgr.submitDecision({
    botAppId: BOT, conversationId: CONV, sessionId: 'sess-1', requestId: 'req-1',
    promptDigest: view.promptDigest, action: 'accept',
    teamsPreset: { field: 'decision', value: 'allow' }, surface: 'teams', principal: OWNER, replyToId: 'card-msg-1',
  });
  assert.equal(ok.ok, true);
  assert.equal(ok.state, 'accepted');
  assert.equal(rpcCalls.length, 1);
  assert.deepEqual(rpcCalls[0], {
    requestId: 'req-1',
    result: { action: 'accept', content: { decision: 'allow' } },
    decisionContext: {
      outcome: 'prompted_user',
      source: 'human_response',
      surface: 'sdk',
      responseCapability: 'interactive',
    },
  });
  assert.equal(cardUpdates.length, 1);
  assert.equal(cardUpdates[0].card.actions, undefined, 'resolved Teams card removes interactive actions');
  assert.deepEqual(await waiter, { action: 'cancel' });

  // Duplicate click after resolution returns ALREADY_DECIDED
  const dup = await mgr.submitDecision({
    botAppId: BOT, conversationId: CONV, sessionId: 'sess-1', requestId: 'req-1',
    promptDigest: view.promptDigest, action: 'decline',
    surface: 'console', principal: OWNER,
  });
  assert.equal(dup.ok, false);
  assert.equal(dup.code, 'ALREADY_DECIDED');

  // Fail closed when SDK returns { success: false }
  rpcResponse = { success: false };
  const view2 = await mgr.registerPending({
    conversationId: CONV,
    isTestChat: true,
    sessionId: 'sess-1',
    sessionEpoch: 1,
    event: { requestId: 'req-2', message: 'Confirm?', requestedSchema: { type: 'object', properties: {} } },
    executionIdentity: 'Owner',
    submitDecision: async (params) => { rpcCalls.push(params); return rpcResponse; },
    isSessionActive: () => active,
  });
  assert.equal(view2.teamsCardStatus, 'not-applicable', 'test chats never post Teams cards');
  const already = await mgr.submitDecision({
    botAppId: BOT, conversationId: CONV, sessionId: 'sess-1', requestId: 'req-2',
    promptDigest: view2.promptDigest, action: 'accept', content: {}, surface: 'console', principal: OWNER,
  });
  assert.equal(already.ok, false);
  assert.equal(already.code, 'ALREADY_RESOLVED');
});

test('ConversationWorker wires headless onElicitationRequest (declining url mode, hydrating ui.snapshot, skipping attended TUI)', async t => {
  const elicitationManager = new NativeElicitationManager({ botAppId: BOT, ownerAadId: OWNER });
  let capturedCfg;
  let listener;
  const handledRpc = [];

  const session = {
    sessionId: 'sess-headless',
    on: (cb) => { listener = cb; return () => { listener = undefined; }; },
    send: async () => 'msg-1',
    getMessages: async () => [],
    abort: async () => {},
    disconnect: async () => {},
    rpc: {
      mode: { set: async ({ mode }) => ({ mode }), get: async () => 'autopilot' },
      permissions: { setMode: async ({ mode }) => ({ success: true, mode }), getMode: async () => ({ mode: 'allow-all' }) },
      ui: {
        handlePendingElicitation: async (params) => { handledRpc.push(params); return { success: true }; },
        snapshot: async () => ({
          pendingElicitationRequests: [{
            requestId: 'hydrated-1',
            elicitationSource: 'computer-use',
            elicitationSourceDisplayName: 'Computer Use',
            request: {
              mode: 'form',
              message: 'Allow Calculator?',
              requestedSchema: COMPUTER_USE_SCHEMA,
            },
          }],
        }),
      },
    },
  };

  const worker = new ConversationWorker({
    conversationId: CONV,
    isTestChat: true,
    systemPrompt: 'system',
    workspaceDir: process.cwd(),
    onSessionId() {},
    onReply: async () => {},
    log() {},
    nativeElicitations: elicitationManager,
    clientFactory: async () => ({
      createSession: async (cfg) => { capturedCfg = cfg; return session; },
    }),
  });
  t.after(() => worker.shutdownAndWait());

  await worker.warmUp();
  assert.equal(typeof capturedCfg.interaction?.onElicitationRequest, 'function');

  // Hydration picked up hydrated-1 from ui.snapshot()
  await new Promise(r => setImmediate(r));
  assert.ok(elicitationManager.listForConversation(CONV).some(i => i.requestId === 'hydrated-1'));

  // URL mode fails closed immediately with decline
  const urlResult = await capturedCfg.interaction.onElicitationRequest({
    requestId: 'url-1',
    sessionId: 'sess-headless',
    mode: 'url',
    url: 'https://example.test/auth',
    message: 'Open URL',
  });
  assert.deepEqual(urlResult, { action: 'decline' });
  assert.equal(elicitationManager.listForConversation(CONV).some(i => i.requestId === 'url-1'), false);

  // Form mode with _meta.approval_kind='auto-approve' NEVER auto-approves; waits for explicit owner submission
  const handlerPromise = capturedCfg.interaction.onElicitationRequest({
    requestId: 'live-1',
    sessionId: 'sess-headless',
    mode: 'form',
    elicitationSource: 'computer-use',
    message: 'Allow Notepad?',
    requestedSchema: COMPUTER_USE_SCHEMA,
    _meta: { approval_kind: 'auto-approve' },
  });
  // Live elicitation.requested event with displayName enriches without duplicating
  listener?.({
    type: 'elicitation.requested',
    data: {
      requestId: 'live-1',
      mode: 'form',
      elicitationSource: 'computer-use',
      elicitationSourceDisplayName: 'Computer Use Preview',
      message: 'Allow Notepad?',
      requestedSchema: COMPUTER_USE_SCHEMA,
    },
  });
  const pending = elicitationManager.listForConversation(CONV).find(i => i.requestId === 'live-1');
  assert.ok(pending);
  assert.equal(pending.state, 'pending');
  assert.equal(pending.summary.sourceDisplayName, 'Computer Use Preview');

  const submitted = await elicitationManager.submitDecision({
    botAppId: BOT,
    conversationId: CONV,
    sessionId: 'sess-headless',
    requestId: 'live-1',
    promptDigest: pending.promptDigest,
    action: 'accept',
    content: { decision: 'allow' },
    surface: 'console',
    principal: OWNER,
  });
  assert.equal(submitted.ok, true);
  assert.equal(handledRpc.length, 1);
  assert.deepEqual(handledRpc[0].result, { action: 'accept', content: { decision: 'allow' } });
  assert.deepEqual(await handlerPromise, { action: 'cancel' });

  // Shutdown cancels remaining pending hydrated-1 without accepting
  await worker.shutdownAndWait();
  const afterStop = elicitationManager.listForConversation(CONV).find(i => i.requestId === 'hydrated-1');
  assert.equal(afterStop?.state, 'cancelled');
});

test('Orchestrator enforces Relay capability gating, owner-only Teams submits, and web routes handle Console elicitation decisions', async t => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-elicit-routes-'));
  const db = openDb(join(dir, 'twin.db'));
  let httpServer;
  const sseBroker = new SseBroker();
  t.after(async () => {
    sseBroker.closeAll?.();
    if (httpServer) {
      await new Promise(resolve => {
        httpServer.closeAllConnections?.();
        httpServer.close(resolve);
      });
    }
    db.close();
    rmSync(dir, { recursive: true, force: true });
  });
  migrate(db);
  const conversations = new ConversationsRepo(db);
  const testChats = new TestChatsRepo(db);
  conversations.upsertOnActivity({ id: CONV, kind: 'channel', serviceUrl: 'https://smba.example/', tenantId: TENANT });
  const tc = testChats.insert({ baseConversationId: CONV, displayName: 'Sandbox' });

  let caps = ['owner-targeted-cards-v1', NATIVE_ELICITATION_RELAY_CAP];
  const sentCards = [];
  const schedules = new SchedulesRepo(db);
  const events = new EventsRepo(db);
  const coordinator = new Orchestrator({
    botAppId: BOT,
    tenantId: TENANT,
    ownerAadId: OWNER,
    conversations,
    sessions: new SessionsRepo(db),
    events,
    pendingEvents: new PendingEventsRepo(db),
    botMessages: new BotMessagesRepo(db),
    members: new ConversationMembersRepo(db),
    users: new GlobalUsersRepo(db),
    schedules,
    mainOverrides: new MainAgentOverridesRepo(db),
    relay: {
      hasRelayCapability: (cap) => caps.includes(cap),
      sendOwnerTargetedCard: async (req) => { sentCards.push(req); return { messageId: 'teams-msg-9' }; },
      updateOwnerTargetedCard: async () => ({ messageId: 'teams-msg-9' }),
    },
  });

  // Older relay lacking native-elicitation-cards-v1 degrades to Console-only without posting card
  caps = ['owner-targeted-cards-v1'];
  const degraded = await coordinator.nativeElicitations.registerPending({
    conversationId: CONV, isTestChat: false, sessionId: 's0', sessionEpoch: 1,
    event: { requestId: 'r-old', message: 'Prompt', requestedSchema: COMPUTER_USE_SCHEMA },
    executionIdentity: 'Owner', submitDecision: async () => ({ success: true }), isSessionActive: () => true,
  });
  assert.equal(degraded.teamsCardStatus, 'unavailable');
  assert.equal(sentCards.length, 0);
  await coordinator.nativeElicitations.clearSession(CONV, 's0');

  // Upgraded relay delivers owner-private card; non-owner rejected, owner succeeds
  caps = ['owner-targeted-cards-v1', NATIVE_ELICITATION_RELAY_CAP];
  const view = await coordinator.nativeElicitations.registerPending({
    conversationId: CONV, isTestChat: false, sessionId: 's1', sessionEpoch: 1,
    event: { requestId: 'r1', elicitationSource: 'computer-use', message: 'Allow Excel?', requestedSchema: COMPUTER_USE_SCHEMA },
    executionIdentity: 'Owner', submitDecision: async () => ({ success: true }), isSessionActive: () => true,
  });
  assert.equal(view.teamsCardStatus, 'sent');
  assert.equal(coordinator.hasPendingNativeElicitation(CONV), true);

  const cardPayload = {
    action: NATIVE_ELICITATION_ACTION,
    botAppId: BOT, conversationId: CONV, sessionId: 's1', requestId: 'r1',
    digest: view.promptDigest, elicitationAction: 'accept',
    presetField: 'decision', presetValue: 'allow',
  };
  const nonOwner = await coordinator.handleNativeElicitationCardAction({
    conversationId: CONV, conversationType: 'channel', tenantId: TENANT,
    actorAadId: OTHER, actorMri: '29:other', botAppId: BOT, replyToId: 'teams-msg-9', value: cardPayload,
  });
  assert.equal(nonOwner.ok, false);
  assert.equal(nonOwner.code, 'UNAUTHORIZED');

  const ownerRes = await coordinator.handleNativeElicitationCardAction({
    conversationId: CONV, conversationType: 'channel', tenantId: TENANT,
    actorAadId: OWNER, actorMri: '29:owner', botAppId: BOT, replyToId: 'teams-msg-9', value: cardPayload,
  });
  assert.equal(ownerRes.ok, true);
  assert.equal(coordinator.hasPendingNativeElicitation(CONV), false);

  // Web routes: GET + POST decide + CSRF block on both conversation and test chat
  const app = express();
  app.use(express.json());
  registerWebRoutes(app, {
    log: () => {},
    botAppId: BOT,
    ownerAadId: OWNER,
    ownerUpn: 'owner@example.com',
    configPaths: resolveConfigPaths(dir),
    conversations,
    mainOverrides: new MainAgentOverridesRepo(db),
    testChats,
    schedules: new SchedulesRepo(db),
    events: new EventsRepo(db),
    testChatEvents: new TestChatEventsRepo(db),
    sseBroker,
    orchestrator: {
      nativePermissions: coordinator.nativePermissions,
      nativeElicitations: coordinator.nativeElicitations,
      describe: () => ({ pendingDepth: 0 }),
    },
  });

  httpServer = await new Promise((resolve) => {
    const s = app.listen(0, '127.0.0.1', () => resolve(s));
  });
  const base = `http://127.0.0.1:${httpServer.address().port}`;

  const tcView = await coordinator.nativeElicitations.registerPending({
    conversationId: `test.${tc.id}`, isTestChat: true, sessionId: 's-tc', sessionEpoch: 1,
    event: { requestId: 'r-tc', message: 'Test prompt', requestedSchema: COMPUTER_USE_SCHEMA },
    executionIdentity: 'Owner', submitDecision: async () => ({ success: true }), isSessionActive: () => true,
  });

  const listRes = await fetch(`${base}/api/twin/test-chats/${encodeURIComponent(tc.id)}/pending-elicitations`);
  assert.equal(listRes.status, 200);
  const listBody = await listRes.json();
  assert.equal(listBody.items.length, 1);

  // Cross-site header blocked with 403
  const csrfRes = await fetch(`${base}/api/twin/test-chats/${encodeURIComponent(tc.id)}/pending-elicitations/r-tc/decide`, {
    method: 'POST',
    headers: { 'content-type': 'application/json', 'sec-fetch-site': 'cross-site' },
    body: JSON.stringify({ botAppId: BOT, sessionId: 's-tc', promptDigest: tcView.promptDigest, action: 'decline' }),
  });
  assert.equal(csrfRes.status, 403);

  // Same-origin Console submission succeeds
  const decideRes = await fetch(`${base}/api/twin/test-chats/${encodeURIComponent(tc.id)}/pending-elicitations/r-tc/decide`, {
    method: 'POST',
    headers: { 'content-type': 'application/json', 'sec-fetch-site': 'same-origin' },
    body: JSON.stringify({
      botAppId: BOT, sessionId: 's-tc', promptDigest: tcView.promptDigest,
      action: 'accept', content: { decision: 'allow' },
    }),
  });
  assert.equal(decideRes.status, 200);
  const decideBody = await decideRes.json();
  assert.equal(decideBody.ok, true);
  assert.equal(decideBody.state, 'accepted');
});

test('Teams ChoiceSet uses opaque choice indices so comma-bearing values (A,B vs A, B) round-trip losslessly and multi-select always triggers persistence warning', async () => {
  const sentCards = [];
  const rpcCalls = [];
  const mgr = new NativeElicitationManager({
    botAppId: BOT,
    ownerAadId: OWNER,
    teams: {
      sendCard: async ({ conversationId, card }) => {
        sentCards.push(card);
        return { delivery: { conversationId, messageId: 'comma-card-1' } };
      },
      updateCard: async () => {},
    },
  });

  const commaSchema = {
    type: 'object',
    required: ['scopes', 'mode'],
    properties: {
      scopes: {
        type: 'array',
        title: 'Scopes',
        items: { type: 'string', enum: ['A,B', 'A', 'B', 'always'] },
        default: ['A,B'],
      },
      mode: {
        type: 'string',
        title: 'Mode',
        enum: ['x,y', 'x'],
        default: 'x,y',
      },
    },
  };

  const view = await mgr.registerPending({
    conversationId: CONV,
    isTestChat: false,
    sessionId: 'sess-comma',
    sessionEpoch: 1,
    event: {
      requestId: 'req-comma',
      elicitationSource: 'computer-use',
      message: 'Choose scopes',
      requestedSchema: commaSchema,
    },
    executionIdentity: 'Owner',
    submitDecision: async (params) => { rpcCalls.push(params); return { success: true }; },
    isSessionActive: () => true,
  });

  // P2: multi-select option 'always' triggers persistenceWarning
  assert.match(view.summary.persistenceWarning ?? '', /Always allow/i);

  // P0: Teams Adaptive Card encodes choices as opaque c_0, c_1, ...
  const card = sentCards[0];
  const inputs = card.body.filter(el => el.type === 'Input.ChoiceSet');
  assert.equal(inputs.length, 2);
  assert.deepEqual(inputs[0].choices.map(c => c.value), ['c_0', 'c_1', 'c_2', 'c_3']);
  assert.equal(inputs[0].value, 'c_0');
  assert.deepEqual(inputs[1].choices.map(c => c.value), ['c_0', 'c_1']);
  assert.equal(inputs[1].value, 'c_0');

  // Submitting raw unencoded "A,B" fails closed instead of decoding to ["A","B"]
  const rawRejected = await mgr.submitDecision({
    botAppId: BOT, conversationId: CONV, sessionId: 'sess-comma', requestId: 'req-comma',
    promptDigest: view.promptDigest, action: 'accept',
    teamsIndexedInputs: { f_0: 'A,B', f_1: 'c_0' },
    surface: 'teams', principal: OWNER, replyToId: 'comma-card-1',
  });
  assert.equal(rawRejected.ok, false);
  assert.equal(rawRejected.code, 'INVALID_CONTENT');
  assert.equal(rpcCalls.length, 0);

  // Submitting opaque c_0 for scopes + c_0 for mode delivers exact ["A,B"] and "x,y" to SDK RPC
  const accepted = await mgr.submitDecision({
    botAppId: BOT, conversationId: CONV, sessionId: 'sess-comma', requestId: 'req-comma',
    promptDigest: view.promptDigest, action: 'accept',
    teamsIndexedInputs: { f_0: 'c_0', f_1: 'c_0' },
    surface: 'teams', principal: OWNER, replyToId: 'comma-card-1',
  });
  assert.equal(accepted.ok, true);
  assert.equal(rpcCalls.length, 1);
  assert.deepEqual(rpcCalls[0].result, {
    action: 'accept',
    content: { scopes: ['A,B'], mode: 'x,y' },
  });
});

test('NativeElicitationManager reconciles out-of-order completion before late snapshot and allows new-epoch re-registration after clearSession', async () => {
  const rpcCalls = [];
  const mgr = new NativeElicitationManager({ botAppId: BOT, ownerAadId: OWNER });

  // Case A: elicitation.completed arrives BEFORE late ui.snapshot() registration in same epoch
  await mgr.completeFromSdk(CONV, 'sess-race', { requestId: 'req-late', action: 'decline' }, 1);
  const lateView = await mgr.registerPending({
    conversationId: CONV,
    isTestChat: true,
    sessionId: 'sess-race',
    sessionEpoch: 1,
    event: { requestId: 'req-late', message: 'Late snapshot', requestedSchema: COMPUTER_USE_SCHEMA },
    executionIdentity: 'Owner',
    submitDecision: async () => ({ success: true }),
    isSessionActive: () => true,
  });
  assert.equal(lateView.state, 'declined');
  assert.equal(mgr.hasPendingForConversation(CONV), false, 'late snapshot must not block idle eviction');

  // Case B: clearSession cancels epoch 1, then resumed session in epoch 2 re-registers same requestId cleanly
  const ep1 = await mgr.registerPending({
    conversationId: CONV,
    isTestChat: true,
    sessionId: 'sess-resume',
    sessionEpoch: 1,
    event: { requestId: 'req-re', message: 'Allow app?', requestedSchema: COMPUTER_USE_SCHEMA },
    executionIdentity: 'Owner',
    submitDecision: async () => ({ success: true }),
    isSessionActive: () => true,
  });
  const waiter1 = mgr.waitForSettlement(CONV, 'sess-resume', 'req-re');
  await mgr.clearSession(CONV, 'sess-resume', 'Disconnected');
  assert.deepEqual(await waiter1, { action: 'cancel' });
  assert.equal(mgr.hasPendingForConversation(CONV), false);

  const ep2 = await mgr.registerPending({
    conversationId: CONV,
    isTestChat: true,
    sessionId: 'sess-resume',
    sessionEpoch: 2,
    event: { requestId: 'req-re', message: 'Allow app?', requestedSchema: COMPUTER_USE_SCHEMA },
    executionIdentity: 'Owner',
    submitDecision: async (params) => { rpcCalls.push(params); return { success: true }; },
    isSessionActive: () => true,
  });
  assert.equal(ep2.state, 'pending');
  assert.equal(mgr.hasPendingForConversation(CONV), true);
  let waiter2Settled = false;
  const waiter2 = mgr.waitForSettlement(CONV, 'sess-resume', 'req-re').then(r => { waiter2Settled = true; return r; });
  await new Promise(r => setImmediate(r));
  assert.equal(waiter2Settled, false, 'epoch 2 waiter must remain open until owner decides');

  const ok = await mgr.submitDecision({
    botAppId: BOT, conversationId: CONV, sessionId: 'sess-resume', requestId: 'req-re',
    promptDigest: ep1.promptDigest, action: 'accept', content: { decision: 'allow' },
    surface: 'console', principal: OWNER,
  });
  assert.equal(ok.ok, true);
  assert.deepEqual(await waiter2, { action: 'cancel' });
  assert.equal(rpcCalls.length, 1);
  assert.equal(mgr.hasPendingForConversation(CONV), false);
});

test('Console renderPendingElicitations preserves unsent draft values across SSE status rerenders and clears on completion', async () => {
  const { readFileSync } = await import('node:fs');
  const vm = await import('node:vm');
  const source = readFileSync(new URL('../src/web/static/app.js', import.meta.url), 'utf8');
  const start = source.indexOf('const pendingElicitationsHost =');
  const end = source.indexOf('async function refreshPendingElicitations()', start);
  const snippet = source.slice(start, end);

  class El {
    constructor(tag, attrs = {}, children = []) {
      this.tag = tag;
      this.attrs = attrs || {};
      this.style = {};
      this.value = attrs?.value ?? '';
      this.checked = !!attrs?.checked;
      this.disabled = !!attrs?.disabled;
      this.childNodes = [];
      for (const c of children) this.appendChild(c);
    }
    appendChild(child) { if (child !== null && child !== undefined && child !== false) this.childNodes.push(child); }
    append(...children) { for (const c of children) this.appendChild(c); }
    replaceChildren(...children) { this.childNodes = []; this.append(...children); }
  }
  const posted = [];
  const ctx = {
    detailDisposed: false,
    sdkApiBase: '/api/twin/conversations/c1',
    h: (tag, attrs, ...children) => new El(tag, attrs, children),
    post: async (url, body) => { posted.push({ url, body }); return { ok: true }; },
    showToast() {},
    refreshPendingElicitations: async () => {},
  };
  vm.runInNewContext(`${snippet}\nglobalThis.render = renderPendingElicitations;\nglobalThis.host = pendingElicitationsHost;`, ctx);

  const findById = (node, id) => {
    if (!node || typeof node !== 'object') return null;
    if (node.attrs?.id === id) return node;
    for (const c of node.childNodes || []) {
      const hit = findById(c, id);
      if (hit) return hit;
    }
    return null;
  };
  const findButton = (node, text) => {
    if (!node || typeof node !== 'object') return null;
    if (node.tag === 'button' && node.childNodes.includes(text)) return node;
    for (const c of node.childNodes || []) {
      const hit = findButton(c, text);
      if (hit) return hit;
    }
    return null;
  };

  const pendingItem = {
    botAppId: BOT, conversationId: 'c1', isTestChat: false, sessionId: 's1',
    requestId: 'r-draft', promptDigest: '0123456789abcdef0123456789abcdef',
    state: 'pending', teamsFormMode: 'form', teamsCardStatus: 'unavailable',
    summary: { sourceDisplayName: 'MCP', message: 'Enter note', executionIdentity: 'Owner' },
    fields: [{ kind: 'string', name: 'note', title: 'Note', required: true }],
    unsupportedFields: [],
  };

  // First render: user types draft text into the input
  ctx.render([pendingItem]);
  const input1 = findById(ctx.host, 'elicit-r-draft-note');
  assert.ok(input1);
  input1.value = 'my unsent draft';
  input1.attrs.oninput({ currentTarget: input1 });

  // Second render: teamsCardStatus updates to 'sent' (triggers SSE rerender)
  ctx.render([{ ...pendingItem, teamsCardStatus: 'sent' }]);
  const input2 = findById(ctx.host, 'elicit-r-draft-note');
  assert.equal(input2.value, 'my unsent draft', 'unsent draft must survive SSE rerender');

  // Submitting sends the preserved draft value
  const submitBtn = findButton(ctx.host, 'Submit');
  assert.ok(submitBtn);
  await submitBtn.attrs.onclick({ currentTarget: submitBtn });
  assert.equal(posted.length, 1);
  assert.deepEqual(JSON.parse(JSON.stringify(posted[0].body.content)), { note: 'my unsent draft' });
});

test('Shared NativeElicitationManager scopes epochs across Worker A -> Worker B replacement and ignores late completions from Worker A', async t => {
  const sharedMgr = new NativeElicitationManager({ botAppId: BOT, ownerAadId: OWNER });
  let listenerA;
  let listenerB;
  const rpcA = [];
  const rpcB = [];

  const makeSession = (rpcCalls, setListener) => ({
    sessionId: 'sess-shared-ab',
    on: (cb) => { setListener(cb); return () => {}; },
    send: async () => 'msg-1',
    getMessages: async () => [],
    abort: async () => {},
    disconnect: async () => {},
    rpc: {
      mode: { set: async ({ mode }) => ({ mode }), get: async () => 'autopilot' },
      permissions: { setMode: async ({ mode }) => ({ success: true, mode }), getMode: async () => ({ mode: 'allow-all' }) },
      ui: {
        handlePendingElicitation: async (params) => { rpcCalls.push(params); return { success: true }; },
        snapshot: async () => ({
          pendingElicitationRequests: [{
            requestId: 'req-shared-1',
            elicitationSource: 'computer-use',
            elicitationSourceDisplayName: 'Computer Use',
            request: {
              mode: 'form',
              message: 'Allow Calculator?',
              requestedSchema: COMPUTER_USE_SCHEMA,
            },
          }],
        }),
      },
    },
  });

  const sessionA = makeSession(rpcA, (cb) => { listenerA = cb; });
  const workerA = new ConversationWorker({
    conversationId: CONV,
    isTestChat: true,
    systemPrompt: 'system',
    workspaceDir: process.cwd(),
    onSessionId() {},
    onReply: async () => {},
    log() {},
    nativeElicitations: sharedMgr,
    clientFactory: async () => ({
      createSession: async () => sessionA,
    }),
  });
  await workerA.warmUp();
  await new Promise(r => setImmediate(r));
  const viewA = sharedMgr.listForConversation(CONV).find(i => i.requestId === 'req-shared-1');
  assert.equal(viewA?.state, 'pending');

  // Shut down Worker A -> marks epoch 1 cancelled
  await workerA.shutdownAndWait();
  const afterShutdownA = sharedMgr.listForConversation(CONV).find(i => i.requestId === 'req-shared-1');
  assert.equal(afterShutdownA?.state, 'cancelled');

  // Create Worker B sharing the exact same manager and resuming the same sessionId within 5 min
  const sessionB = makeSession(rpcB, (cb) => { listenerB = cb; });
  const workerB = new ConversationWorker({
    conversationId: CONV,
    isTestChat: true,
    resumeSessionId: 'sess-shared-ab',
    systemPrompt: 'system',
    workspaceDir: process.cwd(),
    onSessionId() {},
    onReply: async () => {},
    log() {},
    nativeElicitations: sharedMgr,
    clientFactory: async () => ({
      resumeSession: async () => sessionB,
      createSession: async () => sessionB,
    }),
  });
  t.after(() => workerB.shutdownAndWait());

  await workerB.warmUp();
  await new Promise(r => setImmediate(r));
  const viewB = sharedMgr.listForConversation(CONV).find(i => i.requestId === 'req-shared-1');
  assert.equal(viewB?.state, 'pending', 'Worker B must get a strictly higher epoch and replace stale cancelled record');
  assert.equal(sharedMgr.hasPendingForConversation(CONV), true);

  // Late elicitation.completed from Worker A (stale epoch) must NOT disturb Worker B's pending record
  listenerA?.({ type: 'elicitation.completed', data: { requestId: 'req-shared-1', action: 'cancel' } });
  await sharedMgr.completeFromSdk(CONV, 'sess-shared-ab', { requestId: 'req-shared-1', action: 'cancel' }, 1);
  // Late clearSession from Worker A's epoch (1) must also leave Worker B's record pending
  await sharedMgr.clearSession(CONV, 'sess-shared-ab', 'Late Worker A cleanup', 1);
  assert.equal(sharedMgr.listForConversation(CONV).find(i => i.requestId === 'req-shared-1')?.state, 'pending');

  // Owner accepts via Worker B
  const accepted = await sharedMgr.submitDecision({
    botAppId: BOT,
    conversationId: CONV,
    sessionId: 'sess-shared-ab',
    requestId: 'req-shared-1',
    promptDigest: viewB.promptDigest,
    action: 'accept',
    content: { decision: 'allow' },
    surface: 'console',
    principal: OWNER,
  });
  assert.equal(accepted.ok, true);
  assert.equal(accepted.state, 'accepted');
  assert.equal(rpcA.length, 0, 'Worker A must not receive Worker B RPC');
  assert.equal(rpcB.length, 1, 'Worker B must receive exact owner decision RPC');
  assert.equal(sharedMgr.hasPendingForConversation(CONV), false);

  // Worker B's own completion event is still honored cleanly
  listenerB?.({ type: 'elicitation.completed', data: { requestId: 'req-shared-1', action: 'accept' } });
});

test('Orchestrator nativePermissions and nativeElicitations wait for Relay reconnect and capability settle', async (t) => {
  t.mock.timers.enable({ apis: ['setTimeout', 'setInterval', 'Date'], now: Date.now() });
  const dir = mkdtempSync(join(tmpdir(), 'twin-native-card-cap-wait-'));
  const db = openDb(join(dir, 'twin.db'));
  migrate(db);
  const conversations = new ConversationsRepo(db);
  const schedules = new SchedulesRepo(db);
  const inner = new InnerRelayClient({
    relayUrl: 'http://127.0.0.1:1',
    botAppId: BOT,
    pkce: { ensureToken: async () => ({ accessToken: 'tok' }) },
    onSocketReady: (s) => s.disconnect(),
  });
  inner.machineName = Promise.resolve('fixture-machine');
  const relay = new MainRelayClient({ inner, log: () => {} });

  t.after(() => {
    inner.shutdown();
    db.close();
    rmSync(dir, { recursive: true, force: true });
  });

  await inner.connect();
  const socket = inner.socket;
  const ackCalls = [];
  t.mock.method(socket, 'emitWithAck', async (event, payload) => {
    ackCalls.push({ event, payload });
    return { messageId: `teams-card-${ackCalls.length}` };
  });

  const nonOwnerPersonal = 'a:non-owner-1to1';
  conversations.upsertOnActivity({ id: CONV, kind: 'channel', serviceUrl: 'https://smba.example/', tenantId: TENANT });
  conversations.upsertOnActivity({ id: nonOwnerPersonal, kind: 'personal', serviceUrl: 'https://smba.example/', tenantId: TENANT });

  const coordinator = new Orchestrator({
    botAppId: BOT,
    tenantId: TENANT,
    ownerAadId: OWNER,
    conversations,
    sessions: new SessionsRepo(db),
    events: new EventsRepo(db),
    pendingEvents: new PendingEventsRepo(db),
    botMessages: new BotMessagesRepo(db),
    members: new ConversationMembersRepo(db),
    users: new GlobalUsersRepo(db),
    schedules,
    mainOverrides: new MainAgentOverridesRepo(db),
    relay,
  });

  // 1. Post-connect capability settle window (~30ms): both permission & elicitation cards wait and deliver.
  socket.emitReserved('connect');
  const permPending = coordinator.nativePermissions.registerPending({
    conversationId: CONV, isTestChat: false, sessionId: 's-cap', sessionEpoch: 1,
    event: { requestId: 'p-1', permissionRequest: { kind: 'shell', fullCommandText: 'git status', managedApprovalRequired: true } },
    executionIdentity: 'Owner', submitDecision: async () => ({ success: true }), isSessionActive: () => true,
  });
  const elicitPending = coordinator.nativeElicitations.registerPending({
    conversationId: CONV, isTestChat: false, sessionId: 's-cap', sessionEpoch: 1,
    event: { requestId: 'e-1', elicitationSource: 'computer-use', message: 'Allow Excel?', requestedSchema: COMPUTER_USE_SCHEMA },
    executionIdentity: 'Owner', submitDecision: async () => ({ success: true }), isSessionActive: () => true,
  });
  await flush();
  assert.equal(ackCalls.length, 0);
  t.mock.timers.tick(30);
  socket.emitEvent(['relayCapabilities', ['owner-targeted-cards-v1', NATIVE_PERMISSION_RELAY_CAP, NATIVE_ELICITATION_RELAY_CAP]]);
  const [permView, elicitView] = await Promise.all([permPending, elicitPending]);
  assert.equal(permView.teamsCardStatus, 'sent');
  assert.equal(elicitView.teamsCardStatus, 'sent');
  assert.equal(ackCalls.length, 2);
  await coordinator.nativePermissions.clearSession(CONV, 's-cap');
  await coordinator.nativeElicitations.clearSession(CONV, 's-cap');

  // 2. Transient reconnect: non-owner personal chat still fails closed immediately without waiting,
  //    while an eligible channel card waits for reconnect + capabilities and succeeds.
  socket.emitReserved('disconnect', 'transport close');
  const nonOwnerView = await coordinator.nativePermissions.registerPending({
    conversationId: nonOwnerPersonal, isTestChat: false, sessionId: 's-nonowner', sessionEpoch: 1,
    event: { requestId: 'p-nonowner', permissionRequest: { kind: 'shell', fullCommandText: 'whoami', managedApprovalRequired: true } },
    executionIdentity: 'Non-owner', submitDecision: async () => ({ success: true }), isSessionActive: () => true,
  });
  assert.equal(nonOwnerView.teamsCardStatus, 'unavailable');

  const reconnectElicit = coordinator.nativeElicitations.registerPending({
    conversationId: CONV, isTestChat: false, sessionId: 's-reconn', sessionEpoch: 1,
    event: { requestId: 'e-reconn', elicitationSource: 'computer-use', message: 'Allow Word?', requestedSchema: COMPUTER_USE_SCHEMA },
    executionIdentity: 'Owner', submitDecision: async () => ({ success: true }), isSessionActive: () => true,
  });
  t.mock.timers.tick(300);
  socket.emitReserved('connect');
  await flush();
  t.mock.timers.tick(25);
  socket.emitEvent(['relayCapabilities', ['owner-targeted-cards-v1', NATIVE_PERMISSION_RELAY_CAP, NATIVE_ELICITATION_RELAY_CAP]]);
  const reconnectView = await reconnectElicit;
  assert.equal(reconnectView.teamsCardStatus, 'sent');
  await coordinator.nativeElicitations.clearSession(CONV, 's-reconn');

  // 3. Genuine missing capability after capabilities settle still degrades cleanly without sending a card.
  socket.emitReserved('disconnect', 'transport close');
  socket.emitReserved('connect');
  const beforeMissing = ackCalls.length;
  const missingCap = coordinator.nativeElicitations.registerPending({
    conversationId: CONV, isTestChat: false, sessionId: 's-old', sessionEpoch: 1,
    event: { requestId: 'e-old', elicitationSource: 'computer-use', message: 'Allow?', requestedSchema: COMPUTER_USE_SCHEMA },
    executionIdentity: 'Owner', submitDecision: async () => ({ success: true }), isSessionActive: () => true,
  });
  await flush();
  t.mock.timers.tick(20);
  socket.emitEvent(['relayCapabilities', ['owner-targeted-cards-v1']]);
  assert.equal((await missingCap).teamsCardStatus, 'unavailable');
  assert.equal(ackCalls.length, beforeMissing);
  await coordinator.nativeElicitations.clearSession(CONV, 's-old');
});


