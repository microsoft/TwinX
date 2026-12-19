import test from 'node:test';
import assert from 'node:assert/strict';
import Database from 'better-sqlite3';
import { randomUUID } from 'node:crypto';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { migrate } from '../dist/db.js';
import { TeamsCommands, parseTeamsCommand, teamsCommandHelp } from '../dist/teams-commands.js';
import { Orchestrator } from '../dist/agent/orchestrator.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { ConversationWorker } from '../dist/agent/worker.js';
import { SessionLifecycleError } from '../dist/agent/session-lifecycle.js';
import { SessionsRepo } from '../dist/repo/sessions.js';
import { EventsRepo } from '../dist/repo/events.js';
import { PendingEventsRepo } from '../dist/repo/pending-events.js';
import { MainAgentOverridesRepo } from '../dist/repo/main-agent-overrides.js';
import { BotMessagesRepo } from '../dist/repo/bot-messages.js';
import { SchedulesRepo } from '../dist/schedule/repo.js';
import { handleActivity } from '../dist/server.js';

const BOT = '0419f592-2268-48ab-a0e4-d432994b516e';
const TENANT = '00000000-0000-4000-8000-000000000001';
const OWNER = '11111111-2222-4333-8444-555555555555';
const OTHER = 'aaaaaaaa-bbbb-4ccc-8ddd-eeeeeeeeeeee';
function fixture(t) {
  const db = new Database(':memory:'); migrate(db); t.after(() => db.close());
  const calls = [];
  const request = { botAppId: BOT, tenantId: TENANT, actorOid: OWNER,
    conversationId: '19:channel@thread.tacv2;messageid=123', activityId: '456',
    command: 'usage', deadline: Date.now() + 120_000 };
  const deps = { db, config: () => ({ botAppId: BOT, aadTenantId: TENANT, ownerOid: OWNER }),
    conversations: { getEffective: id => ({ id, tenantId: TENANT, enabled: 1 }) },
    users: { getByStableId: () => null },
    run: async (...args) => { calls.push(args); return { ok: true, text: 'Native output', markdown: true }; },
  };
  return { db, request, deps, calls, service: new TeamsCommands(deps) };
}
test('native chat commands resolve a known child and never execute an unresolved thread against main', async t => {
  const f = fixture(t);
  const mainId = '19:command-chat@thread.v2', childId = 'twin.chat-thread.command-child';
  f.deps.conversations.getEffective = id => ({ id, kind: 'groupChat', enabled: 1, tenantId: TENANT });
  f.deps.conversations.chatThreadByAddress = () => null;
  const request = { ...f.request, conversationId: mainId, chatId: mainId, chatRootMessageId: '100',
    command: '/new-session confirm' };
  const unknown = await f.service.handle(request);
  assert.equal(unknown.ok, false);
  assert.match(unknown.text, /no session for this thread/i);
  assert.equal(f.calls.length, 0);
  f.deps.conversations.chatThreadByAddress = () => ({ id: childId, tenantId: TENANT });
  assert.equal((await f.service.handle({ ...request, activityId: '457' })).ok, true);
  assert.equal(f.calls[0][0], childId);
  f.deps.conversations.chatThreadByAddress = () => null;
  f.deps.conversations.getEffective = id => ({ id, kind: 'personal', enabled: 1, tenantId: TENANT,
    teamsChatId: '19:legacy@unq.gbl.spaces', chatRootMessageId: '100' });
  assert.equal((await f.service.handle({ ...request, conversationId: 'a:legacy',
    chatId: '19:legacy@unq.gbl.spaces', activityId: '458' })).ok, true);
  assert.equal(f.calls[1][0], 'a:legacy', 'The observed legacy main keeps its command target');
});

test('credential-bearing command arguments are rejected before execution and receipt storage', async t => {
  const f = fixture(t);
  const token = 'ghp_' + 'synthetic7'.repeat(3);
  const reply = await f.service.handle({ ...f.request, command: `/diagnose check ${token}` });
  assert.equal(reply.ok, false);
  assert.match(reply.text, /GitHub token/);
  assert.ok(!reply.text.includes(token));
  assert.equal(f.calls.length, 0);
  assert.deepEqual(f.service.history(f.request.conversationId).items, []);
  assert.equal((await f.service.handle(f.request)).ok, true);
});

test('only explicit safe command arguments are admitted', () => {
  for (const text of ['usage', '/context', '/todos', 'session info', 'session checkpoints 2', 'skills info test-skill',
    '/autopilot', '/plan', 'model gpt-5-mini', 'compact focus on tests', 'new-session', 'new-session confirm', 'restart',
    'restart-copilot', 'restart-copilot confirm', 'login', 'login github', 'login microsoft.ghe.com', 'login switch 2',
    'login logout confirm', 'login cancel',
    '/diagnose', '/diagnose Investigate timeout\nUse the most recent request'])
    assert.ok(parseTeamsCommand(text), text);
  for (const text of ['usage extra', 'session delete-all', 'session rename hi', 'mcp auth', 'skills add url',
    'model --global gpt-5', 'model x\n--global', 'status extra', 'restart all', 'restart-copilot --force',
    'restart confirm', 'restart confirm abc-123', 'restart-copilot confirm abc-123', 'new-session confirm abc-123',
    'login localhost', 'login switch', 'login logout now',
    'todos all', '/todos pending', '/autopilot do work', '/plan make a change', 'arbitrary private input'])
    assert.equal(parseTeamsCommand(text), null, text);
});
test('main owns empty defaults, slash parsing and exact bot-scoped legacy aliases', () => {
  for (const text of ['', ' \t\n ', '/', '/ \t'])
    assert.deepEqual(parseTeamsCommand(text, BOT), { name: 'help', input: '' });
  for (const text of ['usage', '/usage', '/ usage', `/twin-${BOT.slice(0, 8)}:usage`,
    `twin-${BOT.slice(0, 8)}:usage`, `/ twin-${BOT.slice(0, 8)}:usage`])
    assert.deepEqual(parseTeamsCommand(text, BOT), { name: 'usage', input: '' });
  for (const text of [`/twin-${OTHER.slice(0, 8)}:usage`, `/twin-${BOT.slice(0, 8)}:unknown`,
    `/twin-${BOT.slice(0, 8)}:restart confirm`, 'unknown', '//help'])
    assert.equal(parseTeamsCommand(text, BOT), null);
});
test('raw empty/default and legacy requests use the shared guarded executor with canonical receipts', async t => {
  const f = fixture(t);
  for (const [command, name] of [['', 'help'], ['/', 'help'], ['/ context', 'context'],
    [`/twin-${BOT.slice(0, 8)}:usage`, 'usage']]) {
    const request = { ...f.request, activityId: String(f.calls.length), command };
    assert.equal((await f.service.handle(request)).ok, true);
    assert.deepEqual(f.calls.at(-1), [f.request.conversationId, name, '']);
    assert.equal(f.service.history(f.request.conversationId).items.at(-1).command, '/' + name);
  }
  const id = 'canonical-help';
  await f.service.handle({ ...f.request, activityId: id, command: '' });
  const before = f.calls.length;
  await f.service.handle({ ...f.request, activityId: id, command: '/help' });
  assert.equal(f.calls.length, before, 'default and explicit help replay one receipt');
});
test('defaults do not bypass owner, tenant, expiry, block or exact conversation checks', async t => {
  const f = fixture(t), request = { ...f.request, command: '' };
  for (const patch of [{ actorOid: OTHER }, { botAppId: OTHER }, { tenantId: OTHER }, { deadline: 1 }])
    assert.equal((await f.service.handle({ ...request, ...patch })).ok, false);
  for (const value of [null, { enabled: false, tenantId: TENANT }, { enabled: true, tenantId: OTHER }]) {
    f.deps.conversations.getEffective = () => value;
    assert.equal((await f.service.handle(request)).ok, false);
  }
  f.deps.conversations.getEffective = () => ({ enabled: true, tenantId: TENANT });
  f.deps.users.getByStableId = () => ({ blockedAt: 1 });
  assert.equal((await f.service.handle(request)).ok, false);
  assert.deepEqual(f.calls, []);
});
test('unknown raw commands are rejected by main without invoking the executor', async t => {
  const f = fixture(t);
  for (const command of ['arbitrary private text', '/future-command --new', 'usage extra']) {
    const reply = await f.service.handle({ ...f.request, activityId: command, command });
    assert.equal(reply.ok, false);
    assert.match(reply.text, /Unsupported command/);
  }
  assert.deepEqual(f.calls, []);
  assert.ok(f.service.history(f.request.conversationId).items.every(row => row.status === 'failed'));
});
test('settings require a Relay-admitted owner command in a supported, enabled conversation', async t => {
  const f = fixture(t), command = '/setting set twin-fleet true';
  let kind = 'channel', enabled = true, blocked = false;
  f.deps.conversations.getEffective = id => ({ id, tenantId: TENANT, enabled, kind });
  f.deps.users.getByStableId = () => blocked ? { blockedAt: 1 } : null;
  f.deps.run = async (...args) => {
    f.calls.push(args);
    args[3].authorizeSetting();
    return { ok: true, text: 'Saved' };
  };
  const request = { ...f.request, command, ownerManualSetting: true };
  for (const patch of [{ ownerManualSetting: undefined }, { actorOid: OTHER }, { tenantId: OTHER }, { deadline: 1 }])
    assert.equal((await f.service.handle({ ...request, ...patch })).ok, false);
  kind = 'unknown';
  assert.equal((await f.service.handle(request)).ok, false);
  kind = 'channel';
  enabled = false;
  assert.equal((await f.service.handle(request)).ok, false);
  enabled = true;
  blocked = true;
  assert.equal((await f.service.handle(request)).ok, false);
  blocked = false;
  assert.deepEqual(f.calls, []);
  await Promise.all([f.service.handle(request), f.service.handle(request)]);
  assert.equal(f.calls.length, 1);
  assert.deepEqual(f.calls[0].slice(0, 3), [request.conversationId, 'setting', 'set twin-fleet true']);
  assert.equal(f.service.history(request.conversationId).items[0].command, '/setting');
});
test('first-contact personal help is static and never borrows or creates a model session', async t => {
  const f = fixture(t);
  f.deps.conversations.getEffective = () => null;
  const request = { ...f.request, conversationId: 'a:new-personal-chat', command: '/help' };
  const reply = await f.service.handle(request);
  assert.equal(reply.ok, true);
  assert.match(reply.text, /`\/usage`/);
  assert.match(reply.text, /`\/todos`/);
  assert.deepEqual(await f.service.handle(request), reply);
  assert.deepEqual(await f.service.handle({ ...request, command: '' }), reply);
  f.deps.users.getByStableId = () => ({ blockedAt: 1 });
  assert.equal((await f.service.handle(request)).ok, false, 'cached static help still rechecks account access');
  f.deps.users.getByStableId = () => null;
  for (const command of ['/usage', '/todos', '/stop', '/restart', '/compact',
    '/restart-copilot confirm', '/new-session confirm']) {
    const result = await f.service.handle({ ...request, activityId: command, command });
    assert.equal(result.ok, false);
    assert.match(result.text, /No Copilot session/);
  }
  const unknown = await f.service.handle({ ...request, activityId: 'unknown', command: '/unknown' });
  assert.equal(unknown.ok, false);
  assert.match(unknown.text, /Unsupported command/);
  assert.deepEqual(f.calls, []);
  for (const table of ['conversations', 'conversation_sessions', 'events', 'pending_events'])
    assert.equal(f.db.prepare(`SELECT count(*) AS n FROM ${table}`).get().n, 0);
});
test('pre-first-task /model routes new personal chats and reliably identified threads while failing closed on unresolved/disabled scopes', async t => {
  const f = fixture(t);
  const channelRoot = '19:enabled-channel@thread.tacv2';
  const disabledChannelRoot = '19:disabled-channel@thread.tacv2';
  const enabledGroup = '19:enabled-group@thread.v2';
  const disabledGroup = '19:disabled-group@thread.v2';
  const enabledPersonal = 'a:existing-personal';
  const disabledPersonal = 'a:disabled-personal';
  const rows = new Map([
    [channelRoot, { id: channelRoot, kind: 'channel', enabled: 1, tenantId: TENANT }],
    [disabledChannelRoot, { id: disabledChannelRoot, kind: 'channel', enabled: 0, tenantId: TENANT }],
    [enabledGroup, { id: enabledGroup, kind: 'groupChat', enabled: 1, tenantId: TENANT, teamsChatId: enabledGroup }],
    [disabledGroup, { id: disabledGroup, kind: 'groupChat', enabled: 0, tenantId: TENANT, teamsChatId: disabledGroup }],
    [enabledPersonal, { id: enabledPersonal, kind: 'personal', enabled: 1, tenantId: TENANT, teamsChatId: '19:owner_bot@unq.gbl.spaces', chatRootMessageId: null }],
    [disabledPersonal, { id: disabledPersonal, kind: 'personal', enabled: 0, tenantId: TENANT, teamsChatId: '19:disabled_bot@unq.gbl.spaces', chatRootMessageId: null }],
  ]);
  f.deps.conversations.getEffective = id => rows.get(id) ?? null;
  f.deps.conversations.chatThreadByAddress = () => null;

  // 1. Brand-new personal 1:1 chat routes to the exact conversation ID with owner actor metadata.
  const firstPersonal = await f.service.handle({
    ...f.request, activityId: 'm1', conversationId: 'a:brand-new-personal', command: '/model gpt-6-astra',
  });
  assert.equal(firstPersonal.ok, true);
  assert.equal(f.calls.at(-1)[0], 'a:brand-new-personal');
  assert.equal(f.calls.at(-1)[1], 'model');
  assert.equal(f.calls.at(-1)[2], 'gpt-6-astra');
  assert.equal(f.calls.at(-1)[3].source, 'teams');

  // 2. Unseen channel thread in an enabled known channel routes to the thread ID, never the parent channel.
  const unseenChannelThread = `${channelRoot};messageid=999`;
  const chReply = await f.service.handle({
    ...f.request, activityId: 'm2', conversationId: unseenChannelThread, command: '/model effort=high',
  });
  assert.equal(chReply.ok, true);
  assert.equal(f.calls.at(-1)[0], unseenChannelThread);

  // 3. Unseen chat thread in an enabled group chat resolves deterministically to the child thread ID.
  const groupThreadReply = await f.service.handle({
    ...f.request, activityId: 'm3', conversationId: enabledGroup,
    chatId: enabledGroup, chatRootMessageId: '100', command: '/model tier=default',
  });
  assert.equal(groupThreadReply.ok, true);
  assert.notEqual(f.calls.at(-1)[0], enabledGroup, 'must never target parent group chat');
  assert.equal(f.calls.at(-1)[0], `twin.chat-thread.${Buffer.from(enabledGroup).toString('base64url')}.100`);

  // 4. Unseen personal message thread in an enabled personal chat resolves to the personal thread ID.
  const personalThreadReply = await f.service.handle({
    ...f.request, activityId: 'm4', conversationId: enabledPersonal,
    chatId: '19:owner_bot@unq.gbl.spaces', chatRootMessageId: '200', command: '/model gpt-6-astra',
  });
  assert.equal(personalThreadReply.ok, true);
  assert.equal(f.calls.at(-1)[0], `${enabledPersonal};messageid=200`);

  // 5. Unseen personal message thread in a brand-new personal chat resolves to the personal thread ID.
  const brandNewPersonalThread = await f.service.handle({
    ...f.request, activityId: 'm5', conversationId: 'a:fresh-threaded-personal',
    chatId: '19:fresh_bot@unq.gbl.spaces', chatRootMessageId: '300', command: '/model gpt-6-astra',
  });
  assert.equal(brandNewPersonalThread.ok, true);
  assert.equal(f.calls.at(-1)[0], 'a:fresh-threaded-personal;messageid=300');

  // 5b. Personal parent whose mutable chatRootMessageId equals the replyChain root R (from a prior
  //     top-level message with activityId === R) MUST still resolve a reply /model (activityId !== R)
  //     to the child thread, never falling back to the parent.
  const parentWithRecordedRoot = 'a:personal-with-root';
  rows.set(parentWithRecordedRoot, {
    id: parentWithRecordedRoot, kind: 'personal', enabled: 1, tenantId: TENANT,
    teamsChatId: '19:parent_root@unq.gbl.spaces', chatRootMessageId: '400',
  });
  const replyUnderRecordedRoot = await f.service.handle({
    ...f.request, activityId: '401', conversationId: parentWithRecordedRoot,
    chatId: '19:parent_root@unq.gbl.spaces', chatRootMessageId: '400', command: '/model gpt-6-astra',
  });
  assert.equal(replyUnderRecordedRoot.ok, true);
  assert.equal(f.calls.at(-1)[0], `${parentWithRecordedRoot};messageid=400`,
    'reply /model under parent chatRootMessageId must target child thread, never parent');

  // 5c. Personal chat using a `@thread.v2` Teams chat ID
  //     resolves reply /model to the deterministic twin.chat-thread child ID.
  const threadV2Personal = '19:chat-personal-v2@thread.v2';
  rows.set(threadV2Personal, {
    id: threadV2Personal, kind: 'personal', enabled: 1, tenantId: TENANT,
    teamsChatId: threadV2Personal, chatRootMessageId: null,
  });
  const threadV2PersonalReply = await f.service.handle({
    ...f.request, activityId: '411', conversationId: threadV2Personal,
    chatId: threadV2Personal, chatRootMessageId: '410', command: '/model gpt-6-astra',
  });
  assert.equal(threadV2PersonalReply.ok, true);
  assert.equal(
    f.calls.at(-1)[0],
    `twin.chat-thread.${Buffer.from(threadV2Personal).toString('base64url')}.410`,
  );

  const countBeforeRejects = f.calls.length;
  // 6. Fail-closed rejections: missing chatId on reply thread, mismatched chatId, disabled/unknown parents,
  //    bare channel scope, spoofed personal thread id without chat address, non-owner, blocked owner, non-model commands.
  const rejected = [
    // Missing chatId while inside a reply thread -> NEVER silently target parent!
    { activityId: 'r1', conversationId: enabledGroup, chatRootMessageId: '100', command: '/model gpt-6-astra' },
    // Mismatched chatId -> NEVER silently target parent!
    { activityId: 'r2', conversationId: enabledGroup, chatId: '19:other-group@thread.v2', chatRootMessageId: '100', command: '/model gpt-6-astra' },
    { activityId: 'r3', conversationId: enabledPersonal, chatId: '19:wrong@unq.gbl.spaces', chatRootMessageId: '200', command: '/model gpt-6-astra' },
    // Disabled or unknown parents
    { activityId: 'r4', conversationId: `${disabledChannelRoot};messageid=999`, command: '/model gpt-6-astra' },
    { activityId: 'r5', conversationId: '19:unknown-channel@thread.tacv2;messageid=999', command: '/model gpt-6-astra' },
    { activityId: 'r6', conversationId: disabledGroup, chatId: disabledGroup, chatRootMessageId: '100', command: '/model gpt-6-astra' },
    { activityId: 'r7', conversationId: '19:unknown-group@thread.v2', chatId: '19:unknown-group@thread.v2', chatRootMessageId: '100', command: '/model gpt-6-astra' },
    { activityId: 'r8', conversationId: disabledPersonal, chatId: '19:disabled_bot@unq.gbl.spaces', chatRootMessageId: '200', command: '/model gpt-6-astra' },
    // Bare channel scope, pending channel thread, sandbox, spoofed personal thread ID
    { activityId: 'r9', conversationId: channelRoot, command: '/model gpt-6-astra' },
    { activityId: 'r10', conversationId: `${channelRoot};messageid=twin.pending.occ-1`, command: '/model gpt-6-astra' },
    { activityId: 'r11', conversationId: 'test.sandbox', command: '/model gpt-6-astra' },
    { activityId: 'r12', conversationId: `${disabledPersonal};messageid=200`, command: '/model gpt-6-astra' },
    // Non-owner / wrong tenant
    { activityId: 'r13', actorOid: OTHER, conversationId: 'a:brand-new-personal', command: '/model gpt-6-astra' },
    { activityId: 'r14', tenantId: OTHER, conversationId: unseenChannelThread, command: '/model gpt-6-astra' },
    // Other commands on unseen threads remain rejected
    { activityId: 'r15', conversationId: enabledGroup, chatId: enabledGroup, chatRootMessageId: '100', command: '/new-session confirm' },
    { activityId: 'r16', conversationId: unseenChannelThread, command: '/usage' },
  ];
  for (const patch of rejected) {
    const res = await f.service.handle({ ...f.request, ...patch });
    assert.equal(res.ok, false, `expected reject for ${patch.activityId}`);
  }
  f.deps.users.getByStableId = () => ({ blockedAt: 1 });
  assert.equal((await f.service.handle({
    ...f.request, activityId: 'r17', conversationId: 'a:brand-new-personal', command: '/model gpt-6-astra',
  })).ok, false);
  f.deps.users.getByStableId = () => null;
  assert.equal(f.calls.length, countBeforeRejects, 'no rejected command may invoke executor');
});

function pendingFixture(db) {
  migrate(db);
  const conversations = new ConversationsRepo(db);
  const sessions = new SessionsRepo(db);
  const pendingEvents = new PendingEventsRepo(db);
  const events = new EventsRepo(db);
  const mainOverrides = new MainAgentOverridesRepo(db);
  const botMessages = new BotMessagesRepo(db);
  const firstTurn = Promise.withResolvers();
  const created = [], resumed = [], live = new Map();
  const catalog = ['model-a', 'model-b', 'auto', 'fusion'].map(id => ({
    id, reasoningEfforts: id === 'model-a' ? ['low', 'high'] : [],
    contextTiers: id === 'model-a' ? [{ id: 'default' }, { id: 'long_context' }] : [{ id: 'default' }],
  }));
  const client = {
    async createSession(cfg) {
      created.push(cfg);
      const sessionId = `fixture-${created.length}`;
      let mode = 'interactive';
      const session = {
        sessionId, on: () => () => {}, async getEvents() { return []; },
        async send() {
          firstTurn.resolve(sessionId);
          cfg.events.onEvent({ type: 'session.idle', data: {} });
          return 'fixture-turn';
        },
        async abort() {}, async disconnect() {},
        rpc: {
          agent: { async deselect() {} },
          mode: { async get() { return mode; }, async set(input) { mode = input.mode; return {}; } },
          permissions: { async getMode() { return { mode: 'manual' }; } },
          model: {
            async list() { return { list: catalog }; },
            async getCurrent() { return { modelId: cfg.model, ...cfg.inference, autoTier: cfg.github?.capi?.autoTier }; },
            async switchTo() { assert.fail('must not overwrite the saved session selection'); },
          },
        },
      };
      live.set(sessionId, session);
      return session;
    },
    async resumeSession(id) { resumed.push(id); return live.get(id); },
  };
  const host = new Orchestrator({
    conversations, sessions, events, pendingEvents, mainOverrides, botMessages, schedules: new SchedulesRepo(db),
    relay: { async sendActivity() { return { messageId: 'synthetic-reply' }; } },
    botAppId: BOT, tenantId: TENANT, ownerAadId: OWNER, ownerUpn: 'owner@example.test',
    listCopilotModels: async () => catalog,
    createWorker: opts => new ConversationWorker({ ...opts, clientFactory: async () => client }),
  });
  const service = new TeamsCommands({
    db, conversations, config: () => ({ botAppId: BOT, aadTenantId: TENANT, ownerOid: OWNER }),
    users: { getByStableId: () => null }, run: host.runTeamsCommand.bind(host),
  });
  const command = (conversationId, text, address = {}) => service.handle({
    botAppId: BOT, tenantId: TENANT, actorOid: OWNER, conversationId, command: text,
    deadline: Date.now() + 120_000, activityId: randomUUID(), ...address,
  });
  const observe = (id, kind) => {
    conversations.upsertOnActivity({ id, kind, tenantId: TENANT, serviceUrl: 'https://example.test/' });
    conversations.setEnabled(conversations.configScopeId(id), true);
  };
  const start = async id => host.getOrCreateWorker(conversations.getEffective(id)).warmUp();
  return { host, command, observe, start, sessions, conversations, events, pendingEvents, mainOverrides,
    created, resumed, botMessages, firstTurn: firstTurn.promise };
}

test('pending selection survives reopening, applies to the first session only and retains the native choice on restart', async t => {
  const dir = mkdtempSync(join(tmpdir(), 'pending-model-'));
  const path = join(dir, 'test.db');
  let db = new Database(path);
  let f = pendingFixture(db);
  t.after(async () => { await f.host.shutdown(); db.close(); rmSync(dir, { recursive: true, force: true }); });
  const personal = 'a:first-owner';
  const defaults = { model: 'model-a', reasoningEffort: 'low', contextTier: 'long_context' };
  f.mainOverrides.replaceAll('default', defaults);
  assert.match((await f.command(personal, '/model')).text, /Status: pending \(inherited defaults\)/);
  const saved = await f.command(personal, '/model effort=high');
  assert.match(saved.text, /Model: model-a \(effort: high, tier: long_context\)/);
  for (const invalid of ['absent', 'model-b effort=high', 'model-b tier=long_context', 'fusion tier=default']) {
    assert.equal((await f.command(personal, `/model ${invalid}`)).ok, false);
  }
  assert.equal(f.sessions.getPendingModel(personal).reasoningEffort, 'high');
  assert.equal(f.conversations.get(personal), null);
  assert.equal(f.sessions.get(personal), null);
  assert.equal(f.created.length, 0);
  await f.host.shutdown();
  db.close();
  db = new Database(path);
  f = pendingFixture(db);
  assert.match((await f.command(personal, '/model')).text, /Status: pending \(saved/);
  f.observe(personal, 'personal');
  await f.start(personal);
  assert.equal(f.created[0].model, 'model-a');
  assert.equal(f.created[0].inference.reasoningEffort, 'high');
  assert.equal(f.created[0].inference.contextTier, 'long_context');
  assert.equal(f.sessions.getPendingModel(personal), null);
  assert.equal(f.sessions.usesNativeModel(personal), true);
  assert.match((await f.command(personal, '/model')).text, /Status: running/);
  assert.equal((await f.command(personal, '/new-session confirm')).ok, true);
  assert.equal((await f.command(personal, '/model model-b')).ok, true);
  await f.start(personal);
  assert.equal(f.created[1].model, 'model-b');
  assert.equal(f.created[1].inference?.reasoningEffort, undefined);
  assert.equal(f.created[1].inference?.contextTier, undefined);
  assert.equal((await f.command(personal, '/restart')).ok, true);
  assert.deepEqual(f.resumed, ['fixture-2']);
  assert.deepEqual(f.mainOverrides.getAll('default'), defaults);
});

test('pending model is isolated to each thread and survives busy and disabled commands', async t => {
  const db = new Database(':memory:');
  const f = pendingFixture(db);
  t.after(async () => { await f.host.shutdown(); db.close(); });
  const channel = '19:project@thread.tacv2', a = `${channel};messageid=101`, b = `${channel};messageid=102`;
  f.observe(b, 'channel');
  f.conversations.setModelConfig(channel, { model: 'model-a', reasoningEffort: 'low', contextTier: 'default' });
  assert.match((await f.command(a, '/model effort=high')).text, /Model: model-a \(effort: high, tier: default\)/);
  assert.equal(f.conversations.get(a), null);
  f.observe(a, 'channel');
  const evt = f.events.append({ conversationId: a, source: 'user', actorKind: 'user', actorId: OWNER,
    kind: 'message', text: 'queued', raw: {}, fedToModel: 0 });
  f.pendingEvents.enqueue(evt.id, a);
  assert.match((await f.command(a, '/model model-b')).text, /pending messages/);
  f.pendingEvents.deleteByIds([evt.id]);
  f.conversations.setEnabled(channel, false);
  assert.equal((await f.command(a, '/model model-b')).ok, false);
  f.conversations.setEnabled(channel, true);
  await f.start(a);
  await f.start(b);
  assert.deepEqual(f.created.map(cfg => cfg.inference.reasoningEffort), ['high', 'low']);
  const parent = 'a:main', chatId = '19:personal@unq.gbl.spaces';
  f.observe(parent, 'personal');
  f.conversations.recordChatAddress(parent, chatId, '100');
  await f.start(parent);
  const address = { chatId, chatRootMessageId: '100' };
  assert.match((await f.command(parent, '/model fusion', address)).text, /this personal chat thread/);
  const child = f.conversations.createChatThread(parent, chatId, '100', 'Thread');
  assert.match((await f.command(parent, '/model', address)).text, /Tiers: router-managed/);
  assert.equal(f.sessions.getPendingModel(parent), null);
  await f.start(child.id);
  assert.equal(f.created.at(-1).model, 'auto');
  assert.equal(f.created.at(-1).github.capi.autoTier, 'hydrafusion');
  assert.equal(f.sessions.get(parent).mainSessionId, 'fixture-3');
});

test('the first inbound Teams reply consumes only the pending child model, not the recorded personal root', { timeout: 10000 }, async t => {
  const db = new Database(':memory:');
  const f = pendingFixture(db);
  t.after(async () => { await f.host.shutdown(); db.close(); });
  const parent = 'a:personal', chatId = '19:owner_bot@unq.gbl.spaces';
  f.observe(parent, 'personal');
  f.conversations.recordChatAddress(parent, chatId, '201');
  assert.equal((await f.command(parent, '/model model-a')).ok, true);
  const saved = await f.command(parent, '/model model-b', { chatId, chatRootMessageId: '201' });
  assert.match(saved.text, /this personal chat thread/);
  assert.equal(f.created.length, 0);
  await handleActivity({
    id: '203', receivedAt: Date.now(), activity: {
      type: 'message', id: '203', text: 'First task', serviceUrl: 'https://example.test/',
      conversation: { id: parent, conversationType: 'personal', tenantId: TENANT },
      from: { id: '29:owner', aadObjectId: OWNER }, recipient: { id: `28:${BOT}` },
      replyToId: '201', channelData: { chat: { id: chatId }, replyChain: { id: '201' } },
    },
  }, {
    orchestrator: f.host, conversations: f.conversations, events: f.events, botMessages: f.botMessages,
    members: { upsert() {} }, users: { recordSeen() {}, recordBotSeen() {} },
  }, OWNER, { relay: null });
  assert.equal(await f.firstTurn, 'fixture-1');
  assert.equal(f.created[0].model, 'model-b');
  assert.equal(f.sessions.getPendingModel(`${parent};messageid=201`), null);
  assert.equal(f.sessions.getPendingModel(parent).model, 'model-a');
  assert.equal(f.sessions.get(parent), null);
});
test('first-contact help retains identity, expiry, block and all data-access boundaries', async t => {
  const f = fixture(t);
  f.deps.conversations.getEffective = () => null;
  const request = { ...f.request, conversationId: 'a:new-personal-chat', command: '/help' };
  for (const patch of [{ actorOid: OTHER }, { botAppId: OTHER }, { tenantId: OTHER }, { deadline: 1 },
    { conversationId: '19:unknown@thread.tacv2;messageid=1' }, { conversationId: 'test.unknown' }])
    assert.equal((await f.service.handle({ ...request, ...patch })).ok, false);
  assert.throws(() => f.service.history(request.conversationId), /No known conversation/);
  assert.throws(() => f.service.submitConsole(request.conversationId, {
    requestId: 'aaaaaaaa-bbbb-4ccc-8ddd-eeeeeeeeeeee', command: '/help',
  }), /No known conversation/);
  f.deps.users.getByStableId = () => ({ blockedAt: 1 });
  assert.equal((await f.service.handle(request)).ok, false);
  f.deps.users.getByStableId = () => null;
  for (const conversation of [{ enabled: false, tenantId: TENANT }, { enabled: true, tenantId: OTHER }]) {
    f.deps.conversations.getEffective = () => conversation;
    assert.equal((await f.service.handle(request)).ok, false);
  }
  assert.deepEqual(f.calls, []);
});
test('help is concise Markdown with one command per line and accurate allowed syntax', () => {
  const help = teamsCommandHelp();
  assert.equal(help.markdown, true);
  assert.match(help.text, /^\*\*Copilot\*\*\n- `\/usage`/);
  assert.match(help.text, /\n\*\*Twin\*\*\n- `\/status`/);
  assert.match(help.text, /- `\/mcp list` - MCP servers/);
  assert.match(help.text, /- `\/plan` - Toggle Plan mode/);
  assert.match(help.text, /- `\/restart-copilot confirm`/);
  assert.match(help.text, /- `\/login` - Copilot accounts \(1:1\)/);
  assert.match(help.text, /- `\/todos` - Session todos/);
  assert.match(help.text, /Copilot commands need an active session/);
  assert.match(help.text, /`\/model` also works before the first task/);
  assert.ok(help.text.length < 1000);
  const available = teamsCommandHelp(['usage', 'env', 'delete-all']);
  assert.match(available.text, /`\/usage`/);
  assert.match(available.text, /`\/env`/);
  assert.doesNotMatch(available.text, /`\/compact|delete-all|need an active session/);
  assert.match(available.text, /`\/todos`/);
});
test('todos is owner-only, routed to the exact known conversation, and deduplicated', async t => {
  const f = fixture(t), request = { ...f.request, command: '/todos' };
  f.deps.conversations.getEffective = id => id === request.conversationId ? { id, enabled: true, tenantId: TENANT } : null;
  assert.equal((await f.service.handle({ ...request, actorOid: OTHER })).ok, false);
  assert.equal((await f.service.handle({ ...request, conversationId: 'another-conversation' })).ok, false);
  assert.equal((await f.service.handle({ ...request, activityId: 'bad-arguments', command: '/todos all' })).ok, false);
  assert.deepEqual(f.calls, []);
  await Promise.all([f.service.handle(request), f.service.handle(request)]);
  assert.deepEqual(f.calls, [[request.conversationId, 'todos', '']]);
});
test('owner command returns native output from exact current conversation without transforming it', async t => {
  const f = fixture(t);
  assert.deepEqual(await f.service.handle(f.request), { ok: true, text: 'Native output', markdown: true, shareable: true });
  assert.deepEqual(f.calls, [[f.request.conversationId, 'usage', '']]);
});
test('identity, expiry, block and conversation guards execute before command logic', async t => {
  const f = fixture(t);
  for (const patch of [{ actorOid: OTHER }, { botAppId: OTHER }, { tenantId: OTHER }, { deadline: 1 },
    { deadline: Date.now() + 500_000 }, { actorOid: '29:owner' }, { sessionId: 'someone-else' }])
    assert.equal((await f.service.handle({ ...f.request, ...patch })).ok, false);
  for (const conversation of [null, { enabled: 0, tenantId: TENANT }, { enabled: 1, tenantId: OTHER }, { enabled: 1 }]) {
    f.deps.conversations.getEffective = () => conversation;
    assert.equal((await f.service.handle(f.request)).ok, false);
  }
  f.deps.conversations.getEffective = () => ({ enabled: 1, tenantId: TENANT });
  f.deps.users.getByStableId = () => ({ blockedAt: 1 });
  assert.equal((await f.service.handle(f.request)).ok, false);
  assert.deepEqual(f.calls, []);
});
test('duplicates share one operation and persisted receipts survive service replacement', async t => {
  const f = fixture(t);
  let finish;
  f.deps.run = async () => { f.calls.push('run'); return new Promise(resolve => { finish = resolve; }); };
  const first = f.service.handle(f.request);
  const second = f.service.handle(f.request);
  assert.equal((await new TeamsCommands(f.deps).handle(f.request)).ok, false);
  finish({ ok: true, text: 'Completed once' });
  assert.deepEqual(await first, await second);
  assert.equal((await new TeamsCommands(f.deps).handle(f.request)).text, 'Completed once');
  assert.deepEqual(f.calls, ['run']);
  assert.equal((await f.service.handle({ ...f.request, command: 'compact' })).ok, false);
});
test('authorization is checked again before replaying a cached result', async t => {
  const f = fixture(t);
  await f.service.handle(f.request);
  f.deps.users.getByStableId = () => ({ blockedAt: 1 });
  assert.equal((await f.service.handle(f.request)).ok, false);
});
test('simplified restart and reset commands retain owner authorization and durable retry deduplication', async t => {
  for (const name of ['restart', 'restart-copilot', 'new-session']) {
    const f = fixture(t);
    const input = name === 'restart' ? '' : 'confirm';
    const request = { ...f.request, command: `${name} ${input}`.trim() };
    assert.equal((await f.service.handle({ ...request, actorOid: OTHER })).ok, false);
    assert.equal(f.calls.length, 0);
    await Promise.all([f.service.handle(request), f.service.handle(request)]);
    await new TeamsCommands(f.deps).handle(request);
    assert.deepEqual(f.calls, [[request.conversationId, name, input]]);
  }
});

test('obsolete confirmation codes never reach command execution', async t => {
  const f = fixture(t);
  for (const name of ['restart', 'restart-copilot', 'new-session']) {
    assert.equal((await f.service.handle({ ...f.request, command: `${name} confirm old-code` })).ok, false);
  }
  assert.deepEqual(f.calls, []);
});
test('known lifecycle refusals retain their reason and failed receipt without re-executing', async t => {
  for (const [code, text] of [
    ['CONVERSATION_BUSY', 'Conversation is busy. Wait for the current activity to finish before starting a new session.'],
    ['CONVERSATION_BUSY', 'Conversation has 2 pending events. Wait until delivery is idle before starting a new session.'],
    ['CONVERSATION_BUSY', 'Copilot or a conversation is already undergoing maintenance.'],
    ['NO_CONVERSATION_SESSION', 'The current Copilot session changed or does not exist.'],
  ]) {
    const f = fixture(t), request = { ...f.request, command: '/new-session confirm' };
    let runs = 0;
    f.deps.run = async () => { runs++; throw new SessionLifecycleError(code, text); };
    const result = await f.service.handle(request);
    assert.deepEqual(result, { ok: false, text });
    const record = f.service.history(request.conversationId).items[0];
    assert.equal(record.status, 'failed');
    assert.deepEqual(record.result, result);
    assert.ok(record.finishedAt);
    assert.deepEqual(await new TeamsCommands(f.deps).handle(request), result);
    assert.equal(runs, 1);
  }
});
test('unexpected execution errors always return their message but not the stack and remain uncertain', async t => {
  for (const error of [
    new Error('SDK connection lost'),
    Object.assign(new Error('SDK connection lost'), { code: 'CONVERSATION_BUSY' }),
    new SessionLifecycleError('UNKNOWN_LIFECYCLE_ERROR', 'SDK connection lost'),
    'SDK connection lost',
  ]) {
    const f = fixture(t);
    if (error instanceof Error) error.stack += '\n    at stack-only-detail';
    f.deps.run = async () => { throw error; };
    const result = await f.service.handle(f.request);
    assert.deepEqual(result, { ok: false, text: 'SDK connection lost' });
    assert.doesNotMatch(result.text, /stack-only-detail/);
    assert.equal(f.service.history(f.request.conversationId).items[0].status, 'unknown');
    assert.deepEqual(await new TeamsCommands(f.deps).handle(f.request), result);
  }
});

function workerFixture(t, result = { kind: 'text', text: '**Native output**', markdown: true }) {
  const invocations = [], sends = [], replies = [], configs = [];
  let selected = 'gpt-5-mini', saved = 0;
  const session = {
    sessionId: 'command-session', on: () => () => {}, getEvents: async () => [],
    send: async input => { sends.push(input); }, abort: async () => {}, disconnect: async () => {},
    setModel: async id => { configs.push(id); },
    rpc: { commands: {
      list: async () => ({ commands: [
        { name: 'usage', description: 'Native usage description', kind: 'builtin', allowDuringAgentExecution: true },
        { name: 'model', description: 'Native model description', kind: 'builtin', allowDuringAgentExecution: false },
        { name: 'compact', description: 'Native compact description', kind: 'builtin', allowDuringAgentExecution: false },
        { name: 'autopilot', kind: 'builtin', allowDuringAgentExecution: false },
        { name: 'plan', kind: 'builtin', allowDuringAgentExecution: true },
      ] }),
      invoke: async args => { invocations.push(args); if (args.name === 'model' && args.input) selected = args.input; return result; },
    }, model: {
      list: async () => ({ list: [{ id: 'gpt-5-mini' }, { id: 'blocked', disabled: true }] }),
      getCurrent: async () => ({ modelId: selected }),
      switchTo: async ({ modelId }) => {
        await session.setModel(modelId);
        selected = modelId;
        return { status: 'applied', modelId };
      },
    } },
  };
  const opts = { conversationId: 'conv', systemPrompt: 'system', workspaceDir: process.cwd(),
    sessionFactory: async () => session, onSessionId() {}, onReply: async text => replies.push(text),
    onNativeModelSelected: () => { saved++; },
  };
  const worker = new ConversationWorker(opts);
  t.after(() => worker.shutdownAndWait());
  return { worker, session, opts, invocations, sends, replies, configs, saved: () => saved };
}
test('autopilot toggles the SDK and the worker continuation policy only after verified readback', async t => {
  const f = workerFixture(t);
  await f.worker.warmUp();
  let mode = 'interactive';
  f.session.rpc.mode = { get: async () => mode, set: async args => { mode = args.mode; return {}; } };
  for (const expected of ['autopilot', 'interactive']) {
    const res = await f.worker.runCommand('autopilot', '');
    assert.equal(res.ok, true);
    assert.equal(res.text, `Current mode: ${expected}.`);
    assert.ok(Array.isArray(res.quickActions) && res.quickActions.length > 0);
    assert.equal(mode, expected);
    assert.equal(f.worker.usesNativeAutopilot(), expected === 'autopilot');
  }
  f.session.rpc.mode.set = async () => ({});
  await assert.rejects(f.worker.runCommand('autopilot', ''), /mode mismatch/);
  assert.equal(f.worker.usesNativeAutopilot(), false);
  assert.deepEqual(f.sends, []);
});

test('plan toggles only when idle and restores the verified previous mode without sending a prompt', async t => {
  const f = workerFixture(t);
  await f.worker.warmUp();
  let mode = 'interactive';
  const sets = [];
  const set = async args => {
    sets.push(args);
    assert.equal(args.expectedMode, mode);
    mode = args.mode;
    return { modeApplied: true };
  };
  f.session.rpc.mode = { get: async () => mode, set };
  const toggle = () => f.worker.runCommand('plan', '');
  f.worker.nativeSdkTurnInFlight = true;
  assert.deepEqual(await toggle(), {
    ok: false, text: 'Wait for the current turn to finish before switching modes.',
  });
  assert.deepEqual(sets, []);
  f.worker.nativeSdkTurnInFlight = false;

  for (const previous of ['interactive', 'autopilot']) {
    mode = previous;
    const entered = await toggle();
    assert.equal(entered.ok, true);
    assert.equal(entered.text, 'Current mode: plan.');
    assert.ok(Array.isArray(entered.quickActions) && entered.quickActions.some(a => a.command === '/plan'));
    assert.equal(f.opts.agentMode, 'plan');
    assert.equal(mode, 'plan');
    assert.equal((await f.worker.runCommand('autopilot', '')).ok, false);
    f.session.rpc.mode.set = async () => ({ modeApplied: true });
    await assert.rejects(toggle(), /mode mismatch/);
    assert.equal(f.opts.agentMode, 'plan');
    f.session.rpc.mode.set = set;
    const restored = await toggle();
    assert.equal(restored.ok, true);
    assert.equal(restored.text, `Current mode: ${previous}.`);
    assert.ok(Array.isArray(restored.quickActions) && restored.quickActions.length > 0);
    assert.equal(f.opts.agentMode, previous);
    assert.equal(mode, previous);
  }
  mode = 'plan';
  const fallback = await toggle();
  assert.equal(fallback.ok, true);
  assert.equal(fallback.text, 'Current mode: interactive.');
  assert.ok(Array.isArray(fallback.quickActions) && fallback.quickActions.length > 0);
  assert.deepEqual(f.sends, []);
  assert.deepEqual(f.invocations, []);
});

test('side-question aliases call only the transient RPC, including during an active turn', async t => {
  const f = workerFixture(t), questions = [];
  f.session.rpc.ui = { ephemeralQuery: async input => { questions.push(input); return { answer: '**Side answer**' }; } };
  await f.worker.warmUp();
  f.worker.nativeSdkTurnInFlight = true;
  for (const name of ['btw', 'ask']) {
    assert.deepEqual(parseTeamsCommand(`/${name} Explain\nthis?`), { name, input: 'Explain\nthis?' });
    assert.deepEqual(await f.worker.runCommand(name, 'Explain\nthis?'),
      { ok: true, text: '**Side answer**', markdown: true });
  }
  assert.deepEqual(questions, [{ question: 'Explain\nthis?' }, { question: 'Explain\nthis?' }]);
  assert.deepEqual(f.sends, []);
  assert.deepEqual(f.replies, []);
  assert.deepEqual(f.invocations, []);
  assert.equal(f.worker.nativeSdkTurnInFlight, true);
});

test('side-question failures and unsupported runtimes never fall back to a normal prompt', async t => {
  const f = workerFixture(t);
  await f.worker.warmUp();
  const help = await f.worker.runCommand('btw', '');
  assert.match(help.text, /Teams slash-command menu/);
  assert.match(help.text, /question and answer are private/);
  assert.match(help.text, /Do not send an ordinary @mention/);
  assert.doesNotMatch(help.text, /console/i);
  assert.match((await f.worker.runCommand('btw', 'Question')).text, /not supported/);
  for (const error of [Object.assign(new Error('missing RPC'), { code: -32601 }), new Error('provider failed')]) {
    f.session.rpc.ui = { ephemeralQuery: async () => { throw error; } };
    const result = await f.worker.runCommand('ask', 'Question');
    assert.equal(result.ok, false);
    assert.match(result.text, error.code === -32601 ? /not supported/ : /failed/);
  }
  for (const result of [null, {}, { answer: '' }, { answer: '\x1b[0m' }, { answer: 12 }]) {
    f.session.rpc.ui = { ephemeralQuery: async () => result };
    assert.equal((await f.worker.runCommand('btw', 'Question')).ok, false);
  }
  assert.deepEqual(f.sends, []);
  assert.deepEqual(f.replies, []);
});

test('a timed-out side question retains its in-flight guard and never publishes its late answer', async t => {
  const f = workerFixture(t);
  await f.worker.warmUp();
  let finish, timeout, cleared = 0, calls = 0;
  f.opts.setTimer = (callback, ms) => { assert.equal(ms, 110_000); timeout = callback; return 123; };
  f.opts.clearTimer = timer => { assert.equal(timer, 123); cleared++; };
  f.session.rpc.ui = { ephemeralQuery: () => { calls++; return new Promise(resolve => { finish = resolve; }); } };
  const first = f.worker.runCommand('btw', 'First');
  await new Promise(resolve => setImmediate(resolve));
  assert.match((await f.worker.runCommand('ask', 'Second')).text, /still running/);
  timeout();
  const timedOut = await first;
  assert.equal(timedOut.ok, false);
  assert.match(timedOut.text, /timed out after 110s.*may still be running/);
  assert.match(timedOut.text, /large contexts or high reasoning effort/i);
  assert.match(timedOut.text, /\/compact/);
  assert.match(timedOut.text, /\/model/);
  assert.equal(cleared, 1);
  assert.match((await f.worker.runCommand('btw', 'Third')).text, /still running/);
  finish({ answer: 'Late answer' });
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(f.worker.sideQuestion, null);
  assert.equal(calls, 1);
  assert.deepEqual(f.replies, []);
});

test('side answers from a replaced SDK session object are discarded even when its ID is unchanged', async t => {
  const f = workerFixture(t);
  let finish;
  f.session.rpc.ui = { ephemeralQuery: () => new Promise(resolve => { finish = resolve; }) };
  await f.worker.warmUp();
  const pending = f.worker.runCommand('btw', 'Question');
  await new Promise(resolve => setImmediate(resolve));
  f.worker.session = { ...f.session };
  finish({ answer: 'Old session answer' });
  const result = await pending;
  assert.equal(result.ok, false);
  assert.match(result.text, /session changed.*discarded/);
});

test('ephemeral query chunks reach diagnostics but never main-turn bookkeeping or replies', async t => {
  const f = workerFixture(t), diagnostics = [];
  let emit;
  f.session.on = callback => { emit = callback; return () => {}; };
  f.opts.onSdkMessage = event => diagnostics.push(event);
  await f.worker.warmUp();
  const before = f.worker.managedEventsPending;
  emit({ type: 'ui.ephemeral_query', data: { kind: 'delta', text: 'Side answer' }, ephemeral: true });
  assert.equal(f.worker.managedEventsPending, before);
  assert.equal(f.worker.isBusy(), false);
  assert.equal(diagnostics.at(-1).type, 'ui.ephemeral_query');
  await new Promise(resolve => setImmediate(resolve));
  assert.deepEqual(f.replies, []);
});
test('worker returns SDK text/markdown directly, strips only ANSI and never sends a prompt or normal reply', async t => {
  const f = workerFixture(t, { kind: 'text', text: '\x1b[31mNative\x1b[0m\noutput', markdown: true });
  await f.worker.warmUp();
  assert.deepEqual(await f.worker.runCommand('usage', ''), { ok: true, text: 'Native\noutput', markdown: true });
  assert.deepEqual(f.sends, []); assert.deepEqual(f.replies, []);
});
test('worker help uses the runtime catalog without invoking a native command or model', async t => {
  const f = workerFixture(t);
  await f.worker.warmUp();
  const reply = await f.worker.runCommand('help', '');
  assert.equal(reply.markdown, true);
  assert.match(reply.text, /`\/compact \[focus\]`/);
  assert.doesNotMatch(reply.text, /`\/env`|Native usage description/);
  assert.deepEqual(f.invocations, []);
  assert.deepEqual(f.sends, []);
  assert.deepEqual(f.replies, []);
});
test('todos reads only current-session title/status rows, preserves SDK order and does not call the model', async t => {
  const f = workerFixture(t), reads = [];
  const result = { rows: [
    { id: 'id-1', title: 'Keep **markup**, `code`, <tags> and | pipes', status: 'in_progress', description: 'Not displayed' },
    { id: 'id-2', title: 'Line one\nLine two', status: 'blocked' },
    { id: 'id-3', title: 'Already finished', status: 'done' },
    {},
  ], dependencies: [{ todoId: 'id-2', dependsOn: 'id-1' }] };
  const original = structuredClone(result);
  f.session.rpc.plan = { readSqlTodosWithDependencies: async (...args) => { reads.push(args); return result; } };
  f.session.rpc.commands.list = async () => { throw Error('Should not discover native slash commands for /todos'); };
  await f.worker.warmUp();
  const isBusy = f.worker.isBusy;
  f.worker.isBusy = () => true;
  const reply = await f.worker.runCommand('todos', '');
  f.worker.isBusy = isBusy;
  assert.deepEqual(reply, {
    ok: true, preformatted: true,
    text: 'in_progress: Keep **markup**, `code`, <tags> and | pipes\nblocked: Line one\nLine two\ndone: Already finished\n(status not set): (title not set)',
  });
  assert.deepEqual(reads, [[]]);
  assert.deepEqual(result, original);
  assert.deepEqual(f.invocations, []); assert.deepEqual(f.sends, []); assert.deepEqual(f.replies, []);
  assert.deepEqual(f.configs, []); assert.equal(f.saved(), 0);
});
test('todos reports SDK empty rows honestly and does not accept arguments or create an absent session', async t => {
  const f = workerFixture(t);
  let reads = 0;
  f.session.rpc.plan = { readSqlTodosWithDependencies: async () => { reads++; return { rows: [], dependencies: [] }; } };
  assert.equal((await f.worker.runCommand('todos', '')).ok, false);
  assert.equal(reads, 0);
  await f.worker.warmUp();
  assert.equal((await f.worker.runCommand('todos', 'all')).ok, false);
  assert.equal(reads, 0);
  assert.deepEqual(await f.worker.runCommand('todos', ''), { ok: true, preformatted: true, text: 'No todos reported for this session.' });
  assert.equal(reads, 1);
});
test('todo reads cannot borrow another worker session', async t => {
  const first = workerFixture(t), other = workerFixture(t);
  first.session.sessionId = 'first-session'; other.session.sessionId = 'other-session';
  let otherReads = 0;
  first.session.rpc.plan = { readSqlTodosWithDependencies: async () => ({ rows: [{ title: 'First only', status: 'pending' }], dependencies: [] }) };
  other.session.rpc.plan = { readSqlTodosWithDependencies: async () => { otherReads++; return { rows: [{ title: 'Other only', status: 'done' }], dependencies: [] }; } };
  await first.worker.warmUp(); await other.worker.warmUp();
  assert.equal((await first.worker.runCommand('todos', '')).text, 'pending: First only');
  assert.equal(otherReads, 0);
});
test('unsupported, failed and malformed todo reads never become an empty success or a model fallback', async t => {
  const f = workerFixture(t); await f.worker.warmUp();
  assert.match((await f.worker.runCommand('todos', '')).text, /not supported/);
  f.session.rpc.plan = { readSqlTodosWithDependencies: async () => { throw Object.assign(new Error('method missing'), { code: -32601 }); } };
  assert.match((await f.worker.runCommand('todos', '')).text, /not supported/);
  f.session.rpc.plan.readSqlTodosWithDependencies = async () => { throw new Error('private failure detail'); };
  const failure = await f.worker.runCommand('todos', '');
  assert.equal(failure.ok, false);
  assert.match(failure.text, /Could not read/);
  assert.doesNotMatch(failure.text, /private failure detail|No todos/);
  for (const result of [null, {}, { rows: null }, { rows: [null] }, { rows: [[]] }, { rows: [{ title: 7 }] }, { rows: [{ status: false }] }]) {
    f.session.rpc.plan.readSqlTodosWithDependencies = async () => result;
    assert.equal((await f.worker.runCommand('todos', '')).ok, false);
  }
  assert.deepEqual(f.invocations, []); assert.deepEqual(f.sends, []); assert.deepEqual(f.replies, []);
});
test('worker handles real result union without admitting agent prompts', async t => {
  for (const result of [
    { kind: 'completed', message: 'Native completion' },
    { kind: 'select-subcommand', title: 'Choose', options: [{ name: 'info', description: 'Native info' }] },
    { kind: 'agent-prompt', prompt: 'DO NOT SEND', displayPrompt: 'Private' },
    { kind: 'future-result' },
  ]) {
    const f = workerFixture(t, result); await f.worker.warmUp();
    const reply = await f.worker.runCommand('usage', '');
    assert.equal(reply.ok, ['completed', 'select-subcommand'].includes(result.kind));
    assert.deepEqual(f.sends, []); assert.deepEqual(f.replies, []);
  }
});
test('native terminal spacing survives Teams rendering without changing report content', async t => {
  const text = 'Context\n  123 / 456\n```literal fence```';
  const f = workerFixture(t, { kind: 'text', text, preserveAnsi: true });
  await f.worker.warmUp();
  assert.deepEqual(await f.worker.runCommand('usage', ''), { ok: true, text, preformatted: true });
});
test('model command validates native catalog and retains native session model on resume', async t => {
  const f = workerFixture(t); await f.worker.warmUp();
  for (const input of ['not-real', 'blocked']) assert.equal((await f.worker.runCommand('model', input)).ok, false);
  assert.equal(f.invocations.length, 0);
  await f.worker.runCommand('model', 'gpt-5-mini');
  assert.equal(f.saved(), 1);
  assert.equal(f.opts.preserveSdkModel, true);
  const resumed = new ConversationWorker({ ...f.opts, model: 'configured-default', resumeSessionId: 'command-session' });
  t.after(() => resumed.shutdownAndWait());
  await resumed.warmUp('command-session');
  // Only the explicit command switched the model; resuming must not re-apply
  // the configured default over it.
  assert.deepEqual(f.configs, ['gpt-5-mini']);
});
test('unsupported runtime command is explicit and does not fall back to a model turn', async t => {
  const f = workerFixture(t); await f.worker.warmUp();
  assert.equal((await f.worker.runCommand('env', '')).ok, false);
  assert.deepEqual(f.invocations, []); assert.deepEqual(f.sends, []);
});
test('native model selection persists on same session only', t => {
  const f = fixture(t), repo = new SessionsRepo(f.db);
  f.db.prepare("INSERT INTO conversations(id,kind,service_url,first_seen_at,last_event_at) VALUES('conv','personal','https://example.test',1,1)").run();
  repo.upsert('conv', 'first');
  repo.selectNativeModel('conv');
  repo.upsert('conv', 'first');
  assert.equal(repo.usesNativeModel('conv'), true);
  repo.upsert('conv', 'second');
  assert.equal(repo.usesNativeModel('conv'), false);
});
test('known commands normalize benign argument case and spacing while rejecting bad args with specific usage', async t => {
  assert.deepEqual(parseTeamsCommand('/session Info'), { name: 'session', input: 'info' });
  assert.deepEqual(parseTeamsCommand('/session checkpoints  2'), { name: 'session', input: 'checkpoints 2' });
  assert.deepEqual(parseTeamsCommand('/mcp LIST'), { name: 'mcp', input: 'list' });
  assert.deepEqual(parseTeamsCommand('/skills INFO  My-Skill'), { name: 'skills', input: 'info My-Skill' });
  assert.deepEqual(parseTeamsCommand('/new-session CONFIRM'), { name: 'new-session', input: 'confirm' });
  assert.deepEqual(parseTeamsCommand('/restart-copilot Confirm'), { name: 'restart-copilot', input: 'confirm' });
  assert.equal(parseTeamsCommand('/restart-worker'), null);

  const f = fixture(t);
  const unknown = await f.service.handle({ ...f.request, activityId: 'restart-worker', command: '/restart-worker' });
  assert.equal(unknown.ok, false);
  assert.equal(unknown.text, 'Unsupported command or arguments. Use /help. Nothing was sent to the model.');
  assert.deepEqual(f.calls, []);

  const help = teamsCommandHelp();
  assert.match(help.text, /`\/session /);
  assert.match(help.text, /`\/enable` \/ `\/disable \[target\]`/);
  assert.ok(help.text.length < 1000);
});

test('/enable and /disable: disabled-chat gate, unseen channel fallback, configScopeId resolution, target lookup, and owner-only boundaries', async t => {
  const db = new Database(':memory:');
  migrate(db);
  t.after(() => db.close());

  const conversations = new ConversationsRepo(db);
  conversations.setOwnerOid(OWNER);

  // Seed Owner 1:1
  const ownerPersonal = 'a:owner-personal';
  conversations.upsertOnActivity({
    id: ownerPersonal, kind: 'personal', serviceUrl: 'https://smba.example/', tenantId: TENANT,
    displayNameHint: 'Owner 1:1',
    personalIdentity: { tenantId: TENANT, botAppId: BOT, userId: OWNER },
  });
  conversations.recordChatAddress(ownerPersonal, '19:owner_bot@unq.gbl.spaces');

  // Seed a channel with a known thread
  const channelScope = '19:alpha@thread.tacv2';
  const channelThread = `${channelScope};messageid=100`;
  const unseenThread = `${channelScope};messageid=999`;
  conversations.upsertOnActivity({
    id: channelThread, kind: 'channel', serviceUrl: 'https://smba.example/', tenantId: TENANT,
    displayNameHint: 'Alpha Channel',
  });
  db.prepare('UPDATE conversations SET display_name = ? WHERE id = ?').run('Alpha Channel', channelScope);

  // Seed two channels with overlapping names to test ambiguity
  const dupA = '19:dup-a@thread.tacv2';
  const dupB = '19:dup-b@thread.tacv2';
  conversations.upsertOnActivity({
    id: `${dupA};messageid=1`, kind: 'channel', serviceUrl: 'https://smba.example/', tenantId: TENANT,
  });
  conversations.upsertOnActivity({
    id: `${dupB};messageid=1`, kind: 'channel', serviceUrl: 'https://smba.example/', tenantId: TENANT,
  });
  db.prepare('UPDATE conversations SET display_name = ? WHERE id = ?').run('Project Beta', dupA);
  db.prepare('UPDATE conversations SET display_name = ? WHERE id = ?').run('Project Beta Ops', dupB);

  // Seed a group chat and a cross-tenant channel
  const groupChat = '19:team-chat@thread.v2';
  conversations.upsertOnActivity({
    id: groupChat, kind: 'groupChat', serviceUrl: 'https://smba.example/', tenantId: TENANT,
    displayNameHint: 'Launch War Room',
  });
  const foreignChannel = '19:foreign@thread.tacv2';
  conversations.upsertOnActivity({
    id: `${foreignChannel};messageid=1`, kind: 'channel', serviceUrl: 'https://smba.example/', tenantId: OTHER,
  });
  db.prepare('UPDATE conversations SET display_name = ? WHERE id = ?').run('Foreign Channel', foreignChannel);

  const commandRuntime = {
    opts: { conversations, ownerAadId: OWNER, tenantId: TENANT },
    threadRouteStores: { conversations },
  };
  const completedWaiters = new Map();
  const waitForCommandDone = (id) => new Promise((resolve) => {
    const existing = completedWaiters.get(id);
    if (existing?.done) return resolve(existing.record);
    completedWaiters.set(id, { resolve });
  });
  const service = new TeamsCommands({
    db,
    config: () => ({ botAppId: BOT, aadTenantId: TENANT, ownerOid: OWNER }),
    conversations,
    users: { getByStableId: () => null },
    run: Orchestrator.prototype.runTeamsCommand.bind(commandRuntime),
    onChange: (record) => {
      if (record.status === 'running') return;
      const entry = completedWaiters.get(record.id);
      if (entry?.resolve) entry.resolve(record);
      else completedWaiters.set(record.id, { done: true, record });
    },
  });

  let seq = 1;
  const send = (conversationId, command, overrides = {}) => service.handle({
    botAppId: BOT, tenantId: TENANT, actorOid: OWNER,
    conversationId, activityId: `act-${seq++}`, command, deadline: Date.now() + 120_000,
    ...overrides,
  });

  // 1. Multiline arguments rejected with usage hint
  assert.equal(parseTeamsCommand('/enable foo\nbar'), null);
  const badArg = await send(ownerPersonal, '/enable foo\nbar');
  assert.equal(badArg.ok, false);
  assert.match(badArg.text, /Unsupported command arguments for `\/enable`/);

  // 2. Disable current channel from a channel thread -> mutates channel root via configScopeId()
  const disCh = await send(channelThread, '/disable');
  assert.equal(disCh.ok, true, disCh.text);
  assert.equal(conversations.get(channelScope).enabled, 0);
  assert.equal(conversations.getEffective(channelThread).enabled, 0);

  // 3. Inside disabled channel thread: all other commands (and /enable <target>) stay 409-blocked
  for (const cmd of ['/status', '/disable', '/help', `/enable ${groupChat}`]) {
    const blocked = await send(channelThread, cmd);
    assert.equal(blocked.ok, false, cmd);
    assert.match(blocked.text, /No enabled, known conversation/);
  }
  // Non-owner and cross-tenant remain strictly blocked even for /enable
  assert.equal((await send(channelThread, '/enable', { actorOid: OTHER })).ok, false);
  assert.equal((await send(channelThread, '/enable', { tenantId: OTHER })).ok, false);
  assert.equal(conversations.get(channelScope).enabled, 0);

  // 4. Re-enable disabled channel from an UNSEEN new thread in that same known disabled channel
  // Pending thread or unknown/cross-tenant channel unseen thread must fail closed
  assert.equal((await send(`${channelScope};messageid=twin.pending.occ1`, '/enable')).ok, false);
  assert.equal((await send('19:unknown-ch@thread.tacv2;messageid=1', '/enable')).ok, false);
  assert.equal((await send(`${foreignChannel};messageid=999`, '/enable')).ok, false);
  assert.equal((await send(unseenThread, '/disable')).ok, false);
  assert.equal(conversations.get(channelScope).enabled, 0);

  const reEnabledUnseen = await send(unseenThread, '/enable');
  assert.equal(reEnabledUnseen.ok, true, reEnabledUnseen.text);
  assert.equal(conversations.get(channelScope).enabled, 1);
  assert.equal(conversations.getEffective(channelThread).enabled, 1);

  // 5. Re-enable from an already-known disabled conversation (group chat)
  assert.equal((await send(groupChat, '/disable')).ok, true);
  assert.equal(conversations.get(groupChat).enabled, 0);
  const reEnabledKnown = await send(groupChat, '/enable');
  assert.equal(reEnabledKnown.ok, true, reEnabledKnown.text);
  assert.equal(conversations.get(groupChat).enabled, 1);

  // 6. Cross-scope [target] is blocked in shared chats/channels, allowed in Owner 1:1 and Console
  const blockedCross = await send(groupChat, `/disable ${channelScope}`);
  assert.equal(blockedCross.ok, false);
  assert.match(blockedCross.text, /Owner 1:1/);
  assert.equal(conversations.get(channelScope).enabled, 1);

  // Target by exact ID from Owner 1:1
  assert.equal((await send(ownerPersonal, `/disable ${channelScope}`)).ok, true);
  assert.equal(conversations.get(channelScope).enabled, 0);

  // Target by Teams channel message URL from Owner 1:1
  const channelUrl = `https://teams.microsoft.com/l/message/${encodeURIComponent(channelScope)}/1796993585434?parentMessageId=1796993585434`;
  assert.equal((await send(ownerPersonal, `/enable ${channelUrl}`)).ok, true);
  assert.equal(conversations.get(channelScope).enabled, 1);

  // Target by unambiguous display name (exact match beats substring; ambiguous substring fails closed)
  assert.equal((await send(ownerPersonal, '/disable Launch War Room')).ok, true);
  assert.equal(conversations.get(groupChat).enabled, 0);
  assert.equal((await send(ownerPersonal, '/enable Project Beta')).ok, true);
  const ambig = await send(ownerPersonal, '/disable Project');
  assert.equal(ambig.ok, false);
  assert.match(ambig.text, /Multiple chats or channels match/);
  assert.equal(conversations.get(dupA).enabled, 1);
  assert.equal(conversations.get(dupB).enabled, 1);

  // Unknown, cross-tenant, and non-Teams URL targets fail closed without mutating anything
  assert.equal((await send(ownerPersonal, '/disable Does Not Exist')).ok, false);
  assert.equal((await send(ownerPersonal, `/disable ${foreignChannel}`)).ok, false);
  assert.equal((await send(ownerPersonal, '/disable Foreign Channel')).ok, false);
  assert.equal((await send(ownerPersonal, '/disable https://example.com/not-teams')).ok, false);
  assert.equal(conversations.get(foreignChannel).enabled, 1);

  // 7. Manual /disable on Owner 1:1 works directly, and /enable inside disabled Owner 1:1 recovers it
  const ownerScope = conversations.configScopeId(ownerPersonal);
  assert.equal((await send(ownerPersonal, '/disable')).ok, true);
  assert.equal(conversations.get(ownerScope).enabled, 0);
  assert.equal((await send(ownerPersonal, '/status')).ok, false);
  assert.equal((await send(ownerPersonal, '/enable')).ok, true);
  assert.equal(conversations.get(ownerScope).enabled, 1);

  // 8. Console can toggle cross-scope targets from an enabled conversation and re-enable a disabled conversation
  assert.throws(() => service.submitConsole(groupChat, {
    requestId: '00000000-0000-4000-8000-000000000000',
    command: `/disable ${channelScope}`,
  }), /No enabled, known conversation/);
  const consoleDisable = service.submitConsole(ownerPersonal, {
    requestId: '00000000-0000-4000-8000-000000000001',
    command: `/disable ${channelScope}`,
  });
  await waitForCommandDone(consoleDisable.id);
  assert.equal(conversations.get(channelScope).enabled, 0, consoleDisable.id);
  const consoleEnable = service.submitConsole(channelThread, {
    requestId: '00000000-0000-4000-8000-000000000002',
    command: '/enable',
  });
  await waitForCommandDone(consoleEnable.id);
  assert.equal(conversations.get(channelScope).enabled, 1);
});
