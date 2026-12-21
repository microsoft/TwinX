// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { spawnSync } from 'node:child_process';
import { openDb, migrate } from '../dist/db.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { EventsRepo } from '../dist/repo/events.js';
import { SchedulesRepo } from '../dist/schedule/repo.js';
import { buildScheduleTools } from '../dist/agent/schedule-tools.js';
import { ScheduleScanner } from '../dist/schedule/scanner.js';
import { scheduleContentVersion } from '../dist/schedule/operations.js';
import { ExternalToolPolicy, ExternalToolGate } from '../dist/agent/external-tool-gate.js';
import {
  authorizationSnapshot, buildAuthorizationRecordTool, captureOwnerAuthorizationConfiguration,
} from '../dist/agent/authorization-records.js';
import {
  captureScheduleAuthorizationSource, isCurrentConversationUnboundSchedule, scheduledAuthorizationContext,
  scheduledAuthorizationEvidence, scheduledAuthorizationSnapshot,
} from '../dist/schedule/authorization.js';

const CHANNEL = '19:scope-test@thread.tacv2';
const POST_1 = `${CHANNEL};messageid=111`;
const POST_2 = `${CHANNEL};messageid=222`;
const PERSONAL = 'a:scope-test-personal';
const SERVICE_URL = 'https://smba.trafficmanager.net/amer/';

function fixture() {
  const dir = mkdtempSync(join(tmpdir(), 'twin-schedule-tool-scope-'));
  const db = openDb(join(dir, 'twin.db'));
  migrate(db);
  const conversations = new ConversationsRepo(db);
  conversations.upsertOnActivity({ id: POST_1, kind: 'channel', serviceUrl: SERVICE_URL });
  conversations.upsertOnActivity({ id: POST_2, kind: 'channel', serviceUrl: SERVICE_URL });
  conversations.upsertOnActivity({ id: PERSONAL, kind: 'personal', serviceUrl: SERVICE_URL });
  const schedules = new SchedulesRepo(db);
  const toolFor = (conversationId, conversationKind) =>
    buildScheduleTools({ conversationId, conversationKind, conversations, schedules })[0];
  return { schedules, toolFor, conversations, db, dir };
}

test('scheduled tool policy retains the configuring caller across storage, edits and revocation', async t => {
  const h = fixture();
  t.after(() => { h.db.close(); rmSync(h.dir, { recursive: true, force: true }); });
  const ownerId = '11111111-1111-4111-8111-111111111111';
  const personId = '22222222-2222-4222-8222-222222222222';
  let caller = { source: 'teams', actorAadId: ownerId };
  const tool = buildScheduleTools({
    conversationId: POST_1, conversationKind: 'channel', schedules: h.schedules,
    getToolCaller: () => caller,
  })[0];
  const created = await call(tool, { action: 'create', cron: '0 9 * * *', prompt: 'Read the fixture.' });
  let scheduleId = created.json.id;
  const policy = new ExternalToolPolicy(join(h.dir, 'policy.json'));
  policy.set('none', undefined, true);
  const fire = async () => {
    let event;
    const restored = openDb(join(h.dir, 'twin.db'));
    try {
      const scanner = new ScheduleScanner({
        schedules: new SchedulesRepo(restored), conversations: h.conversations,
        orchestrator: { handle: async value => { event = value; } }, log() {},
      });
      assert.equal((await scanner.fireNow(scheduleId)).status, 'fired');
    } finally { restored.close(); }
    return { ...event, source: event.provenanceSource };
  };
  const ownerFire = await fire();
  assert.equal(ownerFire.source, 'schedule');
  assert.equal(ownerFire.executionSource, 'teams');
  assert.equal(policy.allows(ownerFire, ownerId, 'builtin:view'), true);
  const file = join(h.dir, 'scheduled-fixture.txt');
  writeFileSync(file, 'scheduled tool result');
  const gate = new ExternalToolGate((origin, toolId) => policy.allows(origin, ownerId, toolId));
  const read = gate.wrap({ name: 'read_fixture', handler: async () => readFileSync(file, 'utf8') });
  await gate.bind(ownerFire, Promise.resolve('scheduled-sdk-input'));
  gate.observe({ type: 'assistant.message', data: { originatingMessageId: 'scheduled-sdk-input',
    toolRequests: [{ toolCallId: 'scheduled-read', name: 'read_fixture' }] } });
  gate.observe({ type: 'tool.execution_start', data: { toolCallId: 'scheduled-read', toolName: 'read_fixture' } });
  assert.equal(await read.handler({}, { toolCallId: 'scheduled-read' }), 'scheduled tool result');

  caller = { source: 'teams', actorAadId: personId };
  policy.setIdentity(personId, { mode: 'custom', tools: ['builtin:view', 'custom:manage_cron_schedule'] });
  const personSchedule = await call(tool, { action: 'create', cron: '0 9 * * *', prompt: 'Participant task.' });
  scheduleId = personSchedule.json.id;
  await call(tool, { action: 'update', id: scheduleId, prompt: 'Updated by its configuring participant.' });
  const personFire = await fire();
  assert.equal(policy.allows(personFire, ownerId, 'builtin:view'), true);
  assert.equal(policy.allows(personFire, ownerId, 'builtin:powershell'), false);
  policy.setIdentity(personId, { mode: 'none' });
  assert.equal(policy.allows(personFire, ownerId, 'builtin:view'), false);

  caller = { source: 'bot', actorAadId: ownerId, actorBotId: personId };
  policy.setIdentity(`bot:${personId}`, { mode: 'custom', tools: ['custom:manage_cron_schedule'] });
  const botSchedule = await call(tool, { action: 'create', cron: '0 9 * * *', prompt: 'Bot task.' });
  scheduleId = botSchedule.json.id;
  caller = { source: 'bot', actorBotId: personId };
  await call(tool, { action: 'update', id: scheduleId, cron: '0 10 * * *' });
  assert.equal(h.schedules.get(scheduleId).toolCaller.actorBotId, personId);
  policy.setIdentity(`bot:${personId}`, { mode: 'none' });
  await call(tool, { action: 'enable', id: scheduleId });
  assert.equal(policy.allows(await fire(), ownerId, 'builtin:view'), false, 'Bot ownership is not human authority');

  caller = undefined;
  await call(tool, { action: 'update', id: scheduleId, prompt: 'Unattributed content edit' });
  assert.equal(h.schedules.get(scheduleId).toolCaller, null);
  assert.equal(policy.allows(await fire(), ownerId, 'builtin:view'), false);
  policy.set('none', undefined, false);
  assert.equal(policy.allows(await fire(), ownerId, 'builtin:view'), true);
});

test('legacy schedules retain no invented Owner and an unattributed adapter clears previous authority', async t => {
  const h = fixture();
  t.after(() => { h.db.close(); rmSync(h.dir, { recursive: true, force: true }); });
  const row = h.schedules.insert({ conversationId: POST_1, cron: '0 9 * * *', prompt: 'Legacy reminder' });
  assert.equal(row.toolCaller, null);
  const ownerTool = buildScheduleTools({ conversationId: POST_1, conversationKind: 'channel',
    schedules: h.schedules, getToolCaller: () => ({ source: 'teams', actorAadId: 'owner' }) })[0];
  for (const action of ['enable', 'disable']) {
    await call(ownerTool, { action, id: row.id });
    assert.equal(h.schedules.get(row.id).toolCaller, null);
  }
  await call(ownerTool, { action: 'update', id: row.id, displayName: 'Unattributed name edit' });
  assert.equal(h.schedules.get(row.id).toolCaller, null);
  h.schedules.update(row.id, { toolCaller: { source: 'web-ui', actorAadId: 'owner' } });
  await call(h.toolFor(POST_1, 'channel'), { action: 'update', id: row.id, prompt: 'Changed through another adapter' });
  assert.equal(h.schedules.get(row.id).toolCaller, null);
});

test('a different caller cannot change schedule_name while retaining Owner execution', async t => {
  const h = fixture();
  t.after(() => { h.db.close(); rmSync(h.dir, { recursive: true, force: true }); });
  const ownerId = '11111111-1111-4111-8111-111111111111';
  const personId = '22222222-2222-4222-8222-222222222222';
  let caller = { source: 'teams', actorAadId: ownerId };
  const tool = buildScheduleTools({ conversationId: POST_1, conversationKind: 'channel',
    schedules: h.schedules, getToolCaller: () => caller })[0];
  const created = await call(tool, { action: 'create', cron: '0 9 * * *',
    displayName: 'public-fixture.txt', prompt: 'Read {{schedule_name}}' });
  const id = created.json.id;
  const previous = scheduleContentVersion(h.schedules.get(id));
  await call(tool, { action: 'update', id, displayName: 'same-owner-fixture.txt' });
  assert.equal(h.schedules.get(id).toolCaller.actorAadId, ownerId);
  assert.notEqual(scheduleContentVersion(h.schedules.get(id)), previous);
  caller = { source: 'teams', actorAadId: personId };
  const policy = new ExternalToolPolicy(join(h.dir, 'policy.json'));
  policy.set('all', undefined, true);
  policy.setIdentity(personId, { mode: 'custom', tools: ['custom:manage_cron_schedule'] });
  assert.equal(policy.allows(caller, ownerId, 'builtin:view'), false);
  await call(tool, { action: 'update', id, displayName: 'different-fixture.txt' });
  assert.equal(h.schedules.get(id).toolCaller, null);
  let event;
  const scanner = new ScheduleScanner({ schedules: h.schedules, conversations: h.conversations,
    orchestrator: { handle: async value => { event = value; } }, log() {} });
  assert.equal((await scanner.fireNow(id)).status, 'fired');
  assert.equal(event.text, 'Read different-fixture.txt');
  assert.equal(policy.allows({ ...event, source: event.provenanceSource }, ownerId, 'builtin:view'), false);
});

async function call(tool, args) {
  const result = await tool.handler(args);
  return {
    result,
    json: JSON.parse(result.textResultForLlm),
  };
}

test('id-addressed actions reach any post in the current channel; other channels stay scoped', async t => {
  const h = fixture();
  t.after(() => { h.db.close(); rmSync(h.dir, { recursive: true, force: true }); });
  const OTHER_POST = '19:scope-other@thread.tacv2;messageid=333';
  h.conversations.upsertOnActivity({ id: OTHER_POST, kind: 'channel', serviceUrl: SERVICE_URL });
  h.schedules.insert({ id: 'sch.post2', conversationId: POST_2, cron: '0 11 * * *', prompt: 'post 2' });
  h.schedules.insert({ id: 'sch.other', conversationId: OTHER_POST, cron: '0 13 * * *', prompt: 'other' });
  h.schedules.insert({ id: 'sch.personal', conversationId: PERSONAL, cron: '0 14 * * *', prompt: 'personal' });
  const tool = h.toolFor(POST_1, 'channel');
  const row = id => h.schedules.list().find(r => r.id === id);

  for (const id of ['sch.other', 'sch.personal']) {
    assert.equal((await call(tool, { action: 'get', id })).json.error?.code, 'NOT_OWNER');
    assert.equal((await call(tool, { action: 'update', id, prompt: 'nope' })).json.error?.code, 'NOT_OWNER');
  }
  assert.equal(row('sch.other').prompt, 'other');

  assert.doesNotMatch((await call(tool, { action: 'list' })).result.textResultForLlm, /sch\.post2/);
  assert.equal((await call(tool, { action: 'get', id: 'sch.post2' })).json.error, undefined);
  assert.equal((await call(tool, { action: 'update', id: 'sch.post2', prompt: 'post 2 edited' })).json.error, undefined);
  assert.equal(row('sch.post2').prompt, 'post 2 edited');
  assert.equal(row('sch.post2').conversationId, POST_2);
  assert.equal((await call(tool, { action: 'disable', id: 'sch.post2' })).json.error, undefined);
  assert.equal((await call(tool, { action: 'delete', id: 'sch.post2' })).json.error, undefined);
  assert.equal(row('sch.post2'), undefined);
});

test('scope all_posts lists every post in the current channel for any caller', async t => {
  const h = fixture();
  t.after(() => { h.db.close(); rmSync(h.dir, { recursive: true, force: true }); });
  const OTHER_POST = '19:scope-other@thread.tacv2;messageid=333';
  h.conversations.upsertOnActivity({ id: CHANNEL, kind: 'channel', serviceUrl: SERVICE_URL });
  h.conversations.upsertOnActivity({ id: OTHER_POST, kind: 'channel', serviceUrl: SERVICE_URL });
  h.schedules.insert({ id: 'sch.post1', conversationId: POST_1, cron: '0 10 * * *', prompt: 'post 1' });
  h.schedules.insert({ id: 'sch.post2', conversationId: POST_2, cron: '0 11 * * *', prompt: 'post 2' });
  h.schedules.insert({ id: 'sch.root', conversationId: CHANNEL, cron: '0 12 * * *', prompt: 'root' });
  h.schedules.insert({ id: 'sch.other', conversationId: OTHER_POST, cron: '0 13 * * *', prompt: 'other' });
  h.schedules.insert({ id: 'sch.personal', conversationId: PERSONAL, cron: '0 14 * * *', prompt: 'personal' });
  const tool = h.toolFor(POST_1, 'channel');

  const scoped = (await call(tool, { action: 'list' })).result.textResultForLlm;
  assert.match(scoped, /sch\.post1/);
  assert.doesNotMatch(scoped, /sch\.post2/);

  const all = await call(tool, { action: 'list', scope: 'all_posts' });
  assert.equal(all.json.error, undefined);
  for (const id of ['post1', 'post2', 'root']) assert.match(all.result.textResultForLlm, new RegExp(`sch\\.${id}`));
  assert.doesNotMatch(all.result.textResultForLlm, /sch\.other|sch\.personal/);

  for (const action of ['get', 'create', 'update', 'delete']) {
    assert.equal((await call(tool, { action, id: 'sch.post1', cron: '0 9 * * *', prompt: 'x', scope: 'all_posts' })).json.error?.code, 'INVALID_ARGS');
  }
  assert.equal((await call(h.toolFor(PERSONAL, 'personal'), { action: 'list', scope: 'all_posts' })).json.error?.code, 'INVALID_ARGS');
});

test('shared schedule prompt stays generic and delegates context to the tool', () => {
  const prompt = readFileSync(
    new URL('../agents/parts/schedule-tools.md', import.meta.url),
    'utf8',
  );
  assert.match(prompt, /generated tool description/);
  assert.match(prompt, /manage_schedule.*brief in-session polling.*restarts/s);
  assert.match(prompt, /manage_cron_schedule.*persistent calendar schedules.*ongoing\s+monitoring across restarts/s);
  assert.doesNotMatch(
    prompt,
    /current_channel|current_post|channelPostMode|READ_ONLY_TEST_CHAT|NOT_OWNER/,
  );
  assert.ok(prompt.trim().split(/\s+/).length < 70, 'shared prompt should stay concise');
});

test('tool definition injects only controls relevant to the current context', () => {
  const { toolFor } = fixture();
  const postTool = toolFor(POST_1, 'channel');
  const postSchema = postTool.parameters.toJSONSchema();
  assert.deepEqual(postSchema.properties.scope.enum, ['current_channel', 'current_post', 'all_posts']);
  assert.deepEqual(postSchema.properties.channelPostMode.enum, ['reply', 'new_post']);
  assert.equal(postSchema.properties.chatPostMode, undefined);
  assert.equal(postSchema.properties.conversationId, undefined);
  assert.match(postTool.description, /persistent 5-field cron schedules and ongoing monitoring/i);
  assert.match(postTool.description, /manage_schedule for short timers or brief in-session polling/i);
  assert.match(postTool.description, /Current context: channel post/);
  assert.match(postTool.description, /all_posts \(list only/);
  assert.match(postTool.description, /another post of this channel can be managed by id/);
  assert.doesNotMatch(postTool.description, /No other post can be selected/);
  assert.doesNotMatch(postTool.description, /NOT_OWNER|INVALID_/);
  assert.ok(postTool.description.length < 600, 'dynamic tool description should stay concise');

  const channelTool = toolFor(CHANNEL, 'channel');
  const channelSchema = channelTool.parameters.toJSONSchema();
  assert.equal(channelSchema.properties.scope, undefined);
  assert.equal(channelSchema.properties.channelPostMode, undefined);
  assert.equal(channelSchema.properties.chatPostMode, undefined);
  assert.match(channelTool.description, /Current context: channel\./);
  assert.doesNotMatch(channelTool.description, /current_post/);

  const conversationTool = toolFor(PERSONAL, 'personal');
  const conversationSchema = conversationTool.parameters.toJSONSchema();
  assert.equal(conversationSchema.properties.scope, undefined);
  assert.equal(conversationSchema.properties.channelPostMode, undefined);
  assert.deepEqual(conversationSchema.properties.chatPostMode.enum, ['current', 'main', 'new_thread']);
  assert.match(conversationTool.description, /Current context: Teams chat/);
  assert.match(conversationTool.description, /all schedules in this Teams chat/);
  assert.doesNotMatch(conversationTool.description, /current_channel|current_post|channelPostMode/);
});

test('a channel post lists current-channel + this-post schedules, never another post', async () => {
  const { schedules, toolFor } = fixture();
  schedules.insert({ id: 'sch.channel', conversationId: CHANNEL, cron: '0 9 * * *', prompt: 'channel' });
  schedules.insert({ id: 'sch.post1', conversationId: POST_1, cron: '0 10 * * *', prompt: 'post 1' });
  schedules.insert({ id: 'sch.post2', conversationId: POST_2, cron: '0 11 * * *', prompt: 'post 2' });

  const tool = toolFor(POST_1, 'channel');
  const all = await call(tool, { action: 'list' });
  assert.equal(all.result.resultType, 'success');
  assert.deepEqual(
    all.json.map((row) => [row.id, row.scope]).sort(),
    [['sch.channel', 'current_channel'], ['sch.post1', 'current_post']],
  );

  const channelOnly = await call(tool, { action: 'list', scope: 'current_channel' });
  assert.deepEqual(channelOnly.json.map((row) => row.id), ['sch.channel']);
  const postOnly = await call(tool, { action: 'list', scope: 'current_post' });
  assert.deepEqual(postOnly.json.map((row) => row.id), ['sch.post1']);

  const fromChannelRoot = await call(toolFor(CHANNEL, 'channel'), { action: 'list' });
  assert.deepEqual(fromChannelRoot.json.map((row) => row.id), ['sch.channel']);
});

test('create defaults to this post and can explicitly create a shared channel schedule', async () => {
  const { schedules, toolFor } = fixture();
  const tool = toolFor(POST_1, 'channel');

  const post = await call(tool, {
    action: 'create',
    cron: '0 9 * * 1-5',
    prompt: 'post reminder',
  });
  assert.equal(post.result.resultType, 'success');
  assert.equal(post.json.scope, 'current_post');
  assert.equal(post.json.conversationId, POST_1);
  assert.equal(post.json.firesAsNewPost, false);
  assert.equal(post.json.channelPostMode, 'reply');

  const channel = await call(tool, {
    action: 'create',
    scope: 'current_channel',
    cron: '30 9 * * 1-5',
    prompt: 'channel reminder',
  });
  assert.equal(channel.result.resultType, 'success');
  assert.equal(channel.json.scope, 'current_channel');
  assert.equal(channel.json.conversationId, CHANNEL);
  assert.equal(channel.json.firesAsNewPost, true);
  assert.equal(channel.json.channelPostMode, 'new_post');
  assert.equal(schedules.get(channel.json.id).conversationId, CHANNEL);
});

test('unsupported reply binding is distinct from an invalid source and leaves a working task unchanged', async t => {
  const h = fixture();
  t.after(() => { h.db.close(); rmSync(h.dir, { recursive: true, force: true }); });
  const owner = '11111111-1111-4111-8111-111111111111';
  const bot = 'aaaaaaaa-1111-4111-8111-111111111111';
  const events = new EventsRepo(h.db);
  events.append({ id: 'reply-owner', conversationId: POST_1, source: 'user', actorKind: 'user',
    actorId: owner, kind: 'message', text: 'Send a daily reminder here.', raw: {} });
  const tool = buildScheduleTools({ conversationId: POST_1, conversationKind: 'channel',
    schedules: h.schedules, getToolCaller: () => ({ source: 'teams', actorAadId: owner }),
    getAuthorizationSource: (task, sourceId) => captureScheduleAuthorizationSource(
      events, bot, owner, 'reply-owner', task, sourceId, h.conversations),
  })[0];
  const args = { action: 'create', cron: '0 9 * * *', prompt: 'Daily reminder.' };
  const rejected = await call(tool, { ...args, authorizationSourceEventId: 'reply-owner' });
  assert.equal(rejected.json.error.code, 'AUTHORIZATION_BINDING_UNSUPPORTED');
  assert.deepEqual(h.schedules.list(), []);
  const created = await call(tool, args);
  assert.equal(created.result.resultType, 'success');
  const row = h.schedules.get(created.json.id);
  assert.equal(row.enabled, 1);
  assert.equal(row.authorizationSource, null);
  const update = await call(tool, { action: 'update', id: row.id,
    authorizationSourceEventId: 'reply-owner', prompt: 'Must not be saved.', enabled: false });
  assert.equal(update.json.error.code, 'AUTHORIZATION_BINDING_UNSUPPORTED');
  assert.deepEqual(h.schedules.get(row.id), row);
  let fired;
  const scanner = new ScheduleScanner({ schedules: h.schedules, conversations: h.conversations,
    orchestrator: { handle: async event => { fired = event; } }, log() {} });
  assert.equal((await scanner.fireNow(row.id)).status, 'fired');
  assert.equal(fired.conversationId, POST_1);
  assert.equal(fired.text, row.prompt);
  const invalid = await call(tool, { ...args, channelPostMode: 'new_post', authorizationSourceEventId: 'missing' });
  assert.equal(invalid.json.error.code, 'AUTHORIZATION_SOURCE_REQUIRED');
  const supported = await call(tool, { ...args, channelPostMode: 'new_post', authorizationSourceEventId: 'reply-owner' });
  assert.equal(supported.result.resultType, 'success');
  assert.equal(supported.json.authorizationSourceEventId, 'reply-owner');
});

test('get/update/disable/enable can manage channel + current-post schedules but reject another conversation', async () => {
  const { schedules, toolFor } = fixture();
  schedules.insert({ id: 'sch.channel', conversationId: CHANNEL, cron: '0 9 * * *', prompt: 'channel' });
  schedules.insert({ id: 'sch.post1', conversationId: POST_1, cron: '0 10 * * *', prompt: 'post 1' });
  schedules.insert({ id: 'sch.foreign', conversationId: PERSONAL, cron: '0 11 * * *', prompt: 'personal' });
  const tool = toolFor(POST_1, 'channel');

  const got = await call(tool, { action: 'get', id: 'sch.channel' });
  assert.equal(got.result.resultType, 'success');
  assert.equal(got.json.scope, 'current_channel');

  const disabled = await call(tool, { action: 'disable', id: 'sch.channel' });
  assert.equal(disabled.result.resultType, 'success');
  assert.equal(disabled.json.enabled, false);
  assert.equal(schedules.get('sch.channel').enabled, 0);
  const enabled = await call(tool, { action: 'enable', id: 'sch.channel' });
  assert.equal(enabled.result.resultType, 'success');
  assert.equal(enabled.json.enabled, true);

  const foreign = await call(tool, { action: 'get', id: 'sch.foreign' });
  assert.equal(foreign.result.resultType, 'failure');
  assert.equal(foreign.json.error.code, 'NOT_OWNER');
  const foreignUpdate = await call(tool, { action: 'update', id: 'sch.foreign', enabled: false });
  assert.equal(foreignUpdate.result.resultType, 'failure');
  assert.equal(schedules.get('sch.foreign').enabled, 1);
  const foreignDisable = await call(tool, { action: 'disable', id: 'sch.foreign' });
  assert.equal(foreignDisable.result.resultType, 'failure');
  assert.equal(schedules.get('sch.foreign').enabled, 1);

  const deleted = await call(tool, { action: 'delete', id: 'sch.post1' });
  assert.equal(deleted.result.resultType, 'success');
  assert.equal(schedules.get('sch.post1'), null);
  const foreignDelete = await call(tool, { action: 'delete', id: 'sch.foreign' });
  assert.equal(foreignDelete.result.resultType, 'failure');
  assert.ok(schedules.get('sch.foreign'));
});

test('update can move a post schedule to channel scope; invalid scopes are rejected', async () => {
  const { schedules, toolFor } = fixture();
  schedules.insert({ id: 'sch.move', conversationId: POST_1, cron: '0 9 * * *', prompt: 'move me' });

  const moved = await call(toolFor(POST_1, 'channel'), {
    action: 'update',
    id: 'sch.move',
    scope: 'current_channel',
  });
  assert.equal(moved.result.resultType, 'success');
  assert.equal(moved.json.scope, 'current_channel');
  assert.equal(schedules.get('sch.move').conversationId, CHANNEL);

  const visibleFromPost2 = await call(toolFor(POST_2, 'channel'), { action: 'get', id: 'sch.move' });
  assert.equal(visibleFromPost2.result.resultType, 'success');
  assert.equal(visibleFromPost2.json.scope, 'current_channel');

  const rootPostScope = await call(toolFor(CHANNEL, 'channel'), {
    action: 'create',
    scope: 'current_post',
    cron: '0 12 * * *',
    prompt: 'invalid',
  });
  assert.equal(rootPostScope.result.resultType, 'failure');
  assert.equal(rootPostScope.json.error.code, 'INVALID_SCOPE');

  const personalChannelScope = await call(toolFor(PERSONAL, 'personal'), {
    action: 'list',
    scope: 'current_channel',
  });
  assert.equal(personalChannelScope.result.resultType, 'failure');
  assert.equal(personalChannelScope.json.error.code, 'INVALID_SCOPE');
});

test('post-owned new-post schedules can be managed throughout the same channel', async () => {
  const { schedules, toolFor } = fixture();
  const created = await call(toolFor(POST_1, 'channel'), {
    action: 'create', cron: '0 9 * * *', prompt: 'release', channelPostMode: 'new_post',
  });
  const id = created.json.id;
  assert.equal(created.json.scope, 'current_channel');
  assert.equal(schedules.get(id).conversationId, POST_1);
  const tool = toolFor(POST_2, 'channel');
  const listed = await call(tool, { action: 'list', scope: 'current_channel' });
  assert.deepEqual(listed.json.map(row => row.id), [id]);
  assert.deepEqual((await call(toolFor(POST_1, 'channel'), {
    action: 'list', scope: 'current_post',
  })).json, []);
  assert.equal((await call(toolFor(CHANNEL, 'channel'), { action: 'get', id })).json.scope, 'current_channel');
  assert.equal((await call(tool, { action: 'disable', id })).json.enabled, false);
  assert.equal((await call(tool, { action: 'enable', id })).json.enabled, true);
  assert.equal((await call(tool, { action: 'update', id, prompt: 'updated' })).json.prompt, 'updated');
  assert.equal(schedules.get(id).conversationId, POST_1);
  assert.equal((await call(tool, { action: 'delete', id })).result.resultType, 'success');
  assert.equal(schedules.get(id), null);
});

test('new-post sharing preserves other-channel, reply and test-chat boundaries', async () => {
  const { schedules, toolFor } = fixture();
  schedules.insert({
    id: 'sch.new', conversationId: POST_1, cron: '0 9 * * *', prompt: 'existing', postMode: 'new_post',
  });
  const foreign = toolFor('19:other-channel@thread.tacv2;messageid=333', 'channel');
  for (const action of ['get', 'update', 'disable', 'enable', 'delete']) {
    assert.equal((await call(foreign, { action, id: 'sch.new', enabled: false })).json.error.code, 'NOT_OWNER');
  }
  const sandbox = buildScheduleTools({
    conversationId: POST_2, conversationKind: 'channel', schedules, readOnly: true,
  })[0];
  assert.equal((await call(sandbox, { action: 'get', id: 'sch.new' })).json.scope, 'current_channel');
  for (const action of ['update', 'disable', 'enable', 'delete']) {
    assert.equal((await call(sandbox, { action, id: 'sch.new', enabled: false })).json.error.code, 'READ_ONLY_TEST_CHAT');
  }
  assert.equal(schedules.get('sch.new').enabled, 1);
  const changed = await call(toolFor(POST_1, 'channel'), {
    action: 'update', id: 'sch.new', channelPostMode: 'reply',
  });
  assert.equal(changed.json.scope, 'current_post');
  const sameChannel = await call(toolFor(POST_2, 'channel'), { action: 'disable', id: 'sch.new' });
  assert.equal(sameChannel.result.resultType, 'success');
  assert.equal(schedules.get('sch.new').enabled, 0);
});

test('test-chat mode inspects the base post scopes but blocks production mutations', async () => {
  const { schedules } = fixture();
  schedules.insert({ id: 'sch.channel', conversationId: CHANNEL, cron: '0 9 * * *', prompt: 'channel' });
  schedules.insert({ id: 'sch.post1', conversationId: POST_1, cron: '0 10 * * *', prompt: 'post 1' });
  schedules.insert({ id: 'sch.post2', conversationId: POST_2, cron: '0 11 * * *', prompt: 'post 2' });
  const tool = buildScheduleTools({
    conversationId: POST_1,
    conversationKind: 'channel',
    schedules,
    readOnly: true,
  })[0];

  assert.match(tool.description, /Read-only test chat/);
  assert.doesNotMatch(tool.description, /READ_ONLY_TEST_CHAT/);
  const listed = await call(tool, { action: 'list' });
  assert.deepEqual(
    listed.json.map((row) => row.id).sort(),
    ['sch.channel', 'sch.post1'],
  );
  const got = await call(tool, { action: 'get', id: 'sch.channel' });
  assert.equal(got.result.resultType, 'success');

  for (const args of [
    { action: 'create', cron: '0 12 * * *', prompt: 'blocked', script: 'exit 0' },
    { action: 'update', id: 'sch.channel', enabled: false, script: 'exit 0' },
    { action: 'disable', id: 'sch.channel' },
    { action: 'enable', id: 'sch.channel' },
    { action: 'delete', id: 'sch.channel' },
  ]) {
    const blocked = await call(tool, args);
    assert.equal(blocked.result.resultType, 'failure');
    assert.equal(blocked.json.error.code, 'READ_ONLY_TEST_CHAT');
  }
  assert.equal(schedules.get('sch.channel').enabled, 1);
  assert.ok(schedules.get('sch.channel'));
});

test('script gate fields validate, round-trip, and survive unrelated edits within the owning scope', async () => {
  const { schedules, toolFor } = fixture();
  const tool = toolFor(POST_1, 'channel');
  const gate = {
    script: 'exit 0', scriptRunner: 'local', scriptCwd: tmpdir(),
    scriptShell: 'pwsh', scriptTimeoutMs: 120000, skipIfEmpty: true, skipIfFailed: true,
  };
  assert.equal(tool.parameters.safeParse({
    action: 'create', cron: '*/5 * * * *', prompt: 'triage', ...gate,
  }).success, true);
  for (const invalid of [{ scriptTimeoutMs: 0 }, { scriptTimeoutMs: 900001 }, { scriptRunner: 'remote' }]) {
    const result = await call(tool, { action: 'create', cron: '*/5 * * * *', prompt: 'triage', ...invalid });
    assert.equal(result.json.error.code, 'INVALID_ARGS');
  }
  assert.equal(schedules.list().length, 0);
  const created = await call(tool, { action: 'create', cron: '*/5 * * * *', prompt: '{{output}}', ...gate });
  assert.equal(created.result.resultType, 'success');
  const id = created.json.id;
  for (const [key, value] of Object.entries(gate)) assert.equal(created.json[key], value);
  const edited = await call(tool, { action: 'update', id, prompt: 'updated {{output}}' });
  for (const [key, value] of Object.entries(gate)) assert.equal(edited.json[key], value);
  const listed = await call(tool, { action: 'list' });
  assert.equal(listed.json[0].script, gate.script);
  const foreign = await call(toolFor('19:other-channel@thread.tacv2;messageid=333', 'channel'), { action: 'update', id, script: 'changed' });
  assert.equal(foreign.json.error.code, 'NOT_OWNER');
  assert.equal(schedules.get(id).script, gate.script);
  const flags = await call(tool, { action: 'update', id, skipIfEmpty: false, skipIfFailed: false });
  assert.equal(flags.json.skipIfEmpty, false);
  assert.equal(flags.json.skipIfFailed, false);
});

const hasWindowsPwsh = process.platform === 'win32'
  && spawnSync('pwsh', ['-NoProfile', '-Command', 'exit 0']).status === 0;

function scriptAuthorizationFixture(t) {
  const h = fixture();
  t.after(() => { h.db.close(); rmSync(h.dir, { recursive: true, force: true }); });
  const ownerAadId = '11111111-1111-4111-8111-111111111111';
  const botAppId = 'aaaaaaaa-1111-4111-8111-111111111111';
  const events = new EventsRepo(h.db);
  const stores = { events, schedules: h.schedules, conversations: h.conversations, ownerAadId, botAppId };
  let current = 'script-grant', sequence = 0;
  const append = (id, text) => {
    events.append({ id, conversationId: POST_1, source: 'user', actorKind: 'user', actorId: ownerAadId,
      kind: 'message', text, ts: 100 + sequence++, raw: {} });
    current = id;
  };
  append(current, 'Run the report script and publish its result as new posts in this channel.');
  const tool = buildScheduleTools({
    conversationId: POST_1, conversationKind: 'channel', conversations: h.conversations, schedules: h.schedules,
    getToolCaller: () => ({ source: 'teams', actorAadId: events.get(current).actorId }),
    getAuthorizationSource: (task, id) => captureScheduleAuthorizationSource(
      events, botAppId, ownerAadId, current, task, id, h.conversations),
  })[0];
  const recorder = buildAuthorizationRecordTool({
    events, conversationId: POST_1, ownerAadId, getCurrentActor: () => ({ turnId: current }),
    getScheduleOrigin: id => scheduledAuthorizationContext(stores, POST_1, id),
  })[0];
  const starts = join(h.dir, 'script-starts.txt');
  const report = join(h.dir, 'report.txt');
  writeFileSync(report, 'SCRIPT1101-RESULT');
  const script = `Add-Content -LiteralPath '${starts}' -Value 'started'; Get-Content -LiteralPath '${report}'`;
  const dispatched = [];
  const scanner = new ScheduleScanner({
    schedules: h.schedules, conversations: h.conversations, authorization: { events, ownerAadId, botAppId },
    log() {}, orchestrator: { handle: async event => { dispatched.push(event); } },
  });
  const create = async () => {
    const created = await call(tool, { action: 'create', cron: '0 0 1 1 *', enabled: false,
      prompt: 'Summary: {{output}}', script, channelPostMode: 'new_post' });
    assert.equal(created.result.resultType, 'success');
    return h.schedules.get(created.json.id);
  };
  const record = async (row, kind) => {
    append(`script-change-${sequence}`, `${kind}: stop this report task.`);
    const result = await recorder.handler({ kind, schedule_id: row.id, quote: events.get(current).text }, {});
    assert.equal(result.resultType, 'success');
  };
  return { ...h, events, stores, tool, starts, script, scanner, create, append, record, dispatched };
}

test('bound script publishes its real result and task revocation prevents another shell start', {
  skip: !hasWindowsPwsh && 'requires PowerShell on Windows',
}, async t => {
  const f = scriptAuthorizationFixture(t);
  const row = await f.create();
  assert.equal(row.authorizationSource?.eventId, 'script-grant');
  const first = await f.scanner.fireNow(row.id);
  assert.equal(first.status, 'fired', first.result?.stderr);
  assert.equal(first.result.stdout, 'SCRIPT1101-RESULT');
  assert.equal(f.dispatched[0].text, 'Summary: SCRIPT1101-RESULT');
  const evidence = scheduledAuthorizationEvidence(f.stores, f.schedules.get(row.id),
    f.dispatched[0].conversationId, f.dispatched[0].scheduleAuthorization);
  assert.equal(evidence.sourceEventId, 'script-grant');
  const before = readFileSync(f.starts, 'utf8');
  await f.record(row, 'revocation');
  const revoked = await f.scanner.fireNow(row.id);
  assert.equal(revoked.status, 'error');
  assert.equal(revoked.result, null);
  assert.match(f.schedules.get(row.id).lastError, /authorization/i);
  assert.equal(readFileSync(f.starts, 'utf8'), before, 'Rejected permission must stop the shell, not only model publication.');
  assert.equal(f.dispatched.length, 1);
});

test('script limits stay task-scoped and a newer explicit Owner binding can resume the task', {
  skip: !hasWindowsPwsh && 'requires PowerShell on Windows',
}, async t => {
  const f = scriptAuthorizationFixture(t);
  const row = await f.create(), other = await f.create();
  await f.record(row, 'restriction');
  assert.equal((await f.scanner.fireNow(row.id)).status, 'error');
  assert.equal((await f.scanner.fireNow(other.id)).status, 'fired');
  await call(f.tool, { action: 'enable', id: row.id });
  await call(f.tool, { action: 'update', id: row.id, authorizationSourceEventId: 'script-grant' });
  assert.equal((await f.scanner.fireNow(row.id)).status, 'error', 'Enable and the old source do not renew permission.');
  f.append('script-renewed', 'Run this report task again under this new permission.');
  const bound = await call(f.tool, { action: 'update', id: row.id, authorizationSourceEventId: 'script-renewed' });
  assert.equal(bound.result.resultType, 'success');
  assert.equal((await f.scanner.fireNow(row.id)).status, 'fired');
});

test('changed script authority blocks manual sandbox runs before shell execution', async t => {
  const f = scriptAuthorizationFixture(t);
  const row = await f.create();
  assert.ok(row.authorizationSource);
  f.db.prepare('UPDATE schedules SET script=? WHERE id=?').run(`${f.script}; Write-Output changed`, row.id);
  let pushed = false;
  const scanner = new ScheduleScanner({
    schedules: f.schedules, conversations: f.conversations, authorization: f.stores, log() {},
    orchestrator: { handle: async () => { pushed = true; } },
    testChatRegistry: { pushScheduledTurn() { pushed = true; } },
  });
  assert.equal((await scanner.fireNow(row.id, { targetTestChatId: 'script-sandbox' })).status, 'error');
  assert.equal(pushed, false);
  assert.throws(() => readFileSync(f.starts), /ENOENT/);
});

for (const mutation of ['source-edit', 'source-delete', 'missing-store']) {
  test(`bound script refuses ${mutation} before shell execution`, async t => {
    const f = scriptAuthorizationFixture(t), row = await f.create();
    if (mutation === 'source-edit') f.db.prepare("UPDATE events SET text='Changed source' WHERE id='script-grant'").run();
    if (mutation === 'source-delete') f.db.prepare("DELETE FROM events WHERE id='script-grant'").run();
    const scanner = mutation === 'missing-store' ? new ScheduleScanner({
      schedules: f.schedules, conversations: f.conversations, log() {}, orchestrator: { handle: async () => {} },
    }) : f.scanner;
    assert.equal((await scanner.fireNow(row.id)).status, 'error');
    assert.equal(existsSync(f.starts), false);
  });
}

test('a non-Owner content edit cannot clear the source of a bound script', async t => {
  const f = scriptAuthorizationFixture(t), row = await f.create();
  f.append('other-editor', 'Change this report script.');
  f.db.prepare("UPDATE events SET actor_id='another-owner' WHERE id='other-editor'").run();
  const changed = await call(f.tool, { action: 'update', id: row.id, script: 'Write-Output replaced' });
  assert.equal(changed.result.resultType, 'failure');
  assert.deepEqual(f.schedules.get(row.id), row);
});

for (const script of ['', ' \t ']) {
  test(`removing then restoring a bound script cannot bypass revocation (${JSON.stringify(script)})`, async t => {
    const f = scriptAuthorizationFixture(t), row = await f.create();
    await f.record(row, 'revocation');
    assert.equal((await f.scanner.fireNow(row.id)).status, 'error');
    f.append('other-removal', 'Remove and restore this script.');
    f.db.prepare("UPDATE events SET actor_id='another-owner' WHERE id='other-removal'").run();
    const removed = await call(f.tool, { action: 'update', id: row.id, script });
    assert.equal(removed.result.resultType, 'failure');
    const restored = await call(f.tool, { action: 'update', id: row.id, script: "Write-Output 'GATE1310-HARMLESS'" });
    assert.equal(restored.result.resultType, 'failure');
    assert.deepEqual(f.schedules.get(row.id).authorizationSource, row.authorizationSource);
    assert.equal(f.schedules.get(row.id).script, row.script);
    assert.equal((await f.scanner.fireNow(row.id)).status, 'error');
    assert.equal(existsSync(f.starts), false);
    assert.equal(f.dispatched.length, 0);
  });
}

test('an actual Owner source permits removing and restoring a bound script', async t => {
  const f = scriptAuthorizationFixture(t), row = await f.create();
  assert.equal((await call(f.tool, { action: 'update', id: row.id, script: '' })).result.resultType, 'success');
  assert.ok(f.schedules.get(row.id).authorizationSource);
  assert.equal((await call(f.tool, { action: 'update', id: row.id, script: f.script })).result.resultType, 'success');
  assert.ok(f.schedules.get(row.id).authorizationSource);
});

test('a pure-model intermediate task cannot lose its Owner binding before a script is restored', async t => {
  const f = scriptAuthorizationFixture(t), row = await f.create();
  await call(f.tool, { action: 'update', id: row.id, script: '' });
  const pure = f.schedules.get(row.id);
  await f.record(pure, 'revocation');
  f.append('other-pure-editor', 'Change the prompt and restore the script.');
  f.db.prepare("UPDATE events SET actor_id='another-owner' WHERE id='other-pure-editor'").run();
  const edited = await call(f.tool, { action: 'update', id: row.id, prompt: 'Other prompt' });
  assert.equal(edited.result.resultType, 'failure');
  assert.deepEqual(f.schedules.get(row.id).authorizationSource, pure.authorizationSource);
  assert.equal((await call(f.tool, { action: 'update', id: row.id, script: f.script })).result.resultType, 'failure');
  assert.equal(existsSync(f.starts), false);
});

test('editing a recorded revocation does not silently resume a bound script', async t => {
  const f = scriptAuthorizationFixture(t), row = await f.create();
  await f.record(row, 'revocation');
  f.db.prepare("UPDATE events SET text='Edited statement' WHERE id='script-change-1'").run();
  assert.equal((await f.scanner.fireNow(row.id)).status, 'error');
  assert.equal(existsSync(f.starts), false);
});

test('a permission change during shell execution prevents later model dispatch', {
  skip: !hasWindowsPwsh && 'requires PowerShell on Windows',
}, async t => {
  const f = scriptAuthorizationFixture(t), row = await f.create();
  await call(f.tool, { action: 'update', id: row.id,
    script: f.script.replace('; Get-Content', '; Start-Sleep -Milliseconds 1000; Get-Content') });
  const pending = f.scanner.fireNow(row.id);
  const deadline = Date.now() + 15000;
  while (!existsSync(f.starts) && Date.now() < deadline) await new Promise(resolve => setTimeout(resolve, 25));
  assert.equal(existsSync(f.starts), true);
  await f.record(row, 'revocation');
  const completed = await pending;
  assert.equal(completed.status, 'error');
  assert.equal(completed.result.stdout, 'SCRIPT1101-RESULT', 'Already started shell actions cannot be recalled.');
  assert.equal(f.dispatched.length, 0);
});

test('tool-configured gates skip empty/failure, execute native commands, and retain reply delivery', {
  skip: !hasWindowsPwsh && 'requires PowerShell on Windows',
}, async () => {
  const { schedules, toolFor, conversations } = fixture();
  const tool = toolFor(POST_1, 'channel');
  const dispatched = [];
  const scanner = new ScheduleScanner({
    schedules, conversations, log: () => {},
    orchestrator: { handle: async event => { dispatched.push(event); } },
  });
  const created = await call(tool, {
    action: 'create', cron: '*/5 * * * *', prompt: 'new:{{output}}',
    script: 'exit 0', scriptShell: 'pwsh', scriptTimeoutMs: 10000,
  });
  const id = created.json.id;
  assert.equal((await scanner.fireNow(id)).status, 'skipped_no_output');
  await call(tool, { action: 'update', id, script: 'exit 7' });
  assert.equal((await scanner.fireNow(id)).status, 'skipped_failed');
  assert.equal(dispatched.length, 0);
  await call(tool, {
    action: 'update', id,
    script: '& $env:COMSPEC /d /c "echo gate-ready"; exit $LASTEXITCODE',
  });
  const fired = await scanner.fireNow(id);
  assert.equal(fired.status, 'fired', fired.result?.stderr);
  assert.equal(dispatched.length, 1);
  assert.equal(dispatched[0].conversationId, POST_1);
  assert.equal(dispatched[0].text, 'new:gate-ready');
  assert.equal(dispatched[0].occurrenceId, undefined);
  const cleared = await call(tool, { action: 'update', id, script: '', prompt: 'no gate' });
  assert.equal(cleared.json.script, '');
  assert.equal((await scanner.fireNow(id)).status, 'fired');
  assert.equal(dispatched[1].scenario, 'pure-cron');
  assert.equal(dispatched[1].text, 'no gate');
});

function chatFixture(t, kind = 'groupChat') {
  const db = openDb(':memory:');
  migrate(db);
  t.after(() => db.close());
  const conversations = new ConversationsRepo(db);
  const mainId = kind === 'personal' ? PERSONAL : '19:schedule-chat@thread.skype';
  const chatId = '19:schedule-chat-address@thread.v2';
  conversations.upsertOnActivity({ id: mainId, kind, serviceUrl: SERVICE_URL });
  conversations.recordChatAddress(mainId, chatId);
  const child = conversations.createChatThread(mainId, chatId, '100', 'Existing thread');
  const sibling = conversations.createChatThread(mainId, chatId, '200', 'Other thread');
  const schedules = new SchedulesRepo(db);
  const toolFor = (id = child.id, extra = {}) => buildScheduleTools({
    conversationId: id, conversationKind: kind,
    chatParentId: conversations.get(id)?.chatParentId, conversations, schedules, ...extra,
  })[0];
  return { db, conversations, mainId, chatId, child, sibling, schedules, toolFor };
}

for (const kind of ['personal', 'groupChat']) {
  test(`${kind} schedule modes preserve current bindings and save main/new-thread targets on the exact main`, async t => {
    const f = chatFixture(t, kind);
    const tool = f.toolFor();
    assert.deepEqual(tool.parameters.toJSONSchema().properties.chatPostMode.enum, ['current', 'main', 'new_thread']);
    const old = f.schedules.insert({ conversationId: f.child.id, cron: '0 9 * * *', prompt: 'Old task' });
    const before = f.schedules.get(old.id);
    assert.equal((await call(tool, { action: 'list' })).result.resultType, 'success');
    assert.deepEqual(f.schedules.get(old.id), before, 'Reading does not rewrite existing schedules.');
    await call(tool, { action: 'update', id: old.id, displayName: 'Renamed' });
    assert.equal(f.schedules.get(old.id).conversationId, f.child.id);
    assert.equal(f.schedules.get(old.id).postMode, 'default');

    for (const mode of [undefined, 'current', 'main', 'new_thread']) {
      const created = await call(tool, {
        action: 'create', cron: '0 9 * * *', prompt: 'Task', chatPostMode: mode,
        conversationId: 'untrusted-arbitrary-chat',
      });
      assert.equal(created.result.resultType, 'success');
      const row = f.schedules.get(created.json.id);
      assert.equal(row.conversationId, mode === 'main' || mode === 'new_thread' ? f.mainId : f.child.id);
      assert.equal(row.postMode, mode === 'new_thread' ? 'new_thread' : 'default');
      assert.equal(created.json.chatPostMode, mode ?? 'current');
      await call(tool, { action: 'update', id: row.id, displayName: 'Unrelated edit' });
      assert.equal(f.schedules.get(row.id).conversationId, row.conversationId);
      assert.equal(f.schedules.get(row.id).postMode, row.postMode);
    }

    for (const mode of ['new_thread', 'main', 'current']) {
      const updated = await call(tool, { action: 'update', id: old.id, chatPostMode: mode });
      assert.equal(updated.result.resultType, 'success');
      assert.equal(f.schedules.get(old.id).conversationId, mode === 'current' ? f.child.id : f.mainId);
      assert.equal(f.schedules.get(old.id).postMode, mode === 'new_thread' ? 'new_thread' : 'default');
    }
    const mainCreated = await call(f.toolFor(f.mainId), {
      action: 'create', cron: '0 9 * * *', prompt: 'Main task', chatPostMode: 'current',
    });
    assert.equal(mainCreated.json.conversationId, f.mainId);
    assert.equal(f.schedules.get(mainCreated.json.id).postMode, 'default');
  });
}

test('chat contexts manage all schedules in their containing chat, never another chat', async t => {
  const f = chatFixture(t);
  for (const [id, conversationId, postMode] of [
    ['chat.main', f.mainId, 'default'],
    ['chat.new', f.mainId, 'new_thread'],
    ['chat.child', f.child.id, 'default'],
    ['chat.sibling', f.sibling.id, 'default'],
    ['chat.foreign', '19:other-chat@thread.v2', 'new_thread'],
  ]) f.schedules.insert({ id, conversationId, postMode, cron: '0 9 * * *', prompt: id });
  const tool = f.toolFor();
  assert.deepEqual((await call(tool, { action: 'list' })).json.map(row => row.id).sort(),
    ['chat.child', 'chat.main', 'chat.new', 'chat.sibling']);
  assert.deepEqual((await call(f.toolFor(f.mainId), { action: 'list' })).json.map(row => row.id).sort(),
    ['chat.child', 'chat.main', 'chat.new', 'chat.sibling']);
  for (const id of ['chat.foreign']) {
    for (const action of ['get', 'update', 'disable', 'enable', 'delete']) {
      const result = await call(tool, { action, id, chatPostMode: 'main' });
      assert.equal(result.json.error.code, 'NOT_OWNER');
    }
    assert.equal((await call(tool, { action: 'get', id: 'chat.sibling' })).json.scope, 'current_chat');
    for (const action of ['update', 'disable', 'enable']) {
      const result = await call(tool, { action, id: 'chat.sibling', prompt: 'Sibling edit' });
      assert.equal(result.result.resultType, 'success');
      assert.equal(f.schedules.get('chat.sibling').conversationId, f.sibling.id,
        'Managing another thread does not move its schedule.');
    }
    assert.equal((await call(tool, { action: 'delete', id: 'chat.sibling' })).result.resultType, 'success');
  }
  for (const action of ['disable', 'enable', 'update']) {
    assert.equal((await call(tool, { action, id: 'chat.new', displayName: 'Edited' })).result.resultType, 'success');
    assert.equal(f.schedules.get('chat.new').conversationId, f.mainId);
    assert.equal(f.schedules.get('chat.new').postMode, 'new_thread');
  }
  assert.equal((await call(f.toolFor(f.sibling.id), { action: 'delete', id: 'chat.new' })).result.resultType, 'success');
  const sandbox = f.toolFor(f.child.id, { readOnly: true });
  assert.equal((await call(sandbox, { action: 'get', id: 'chat.main' })).result.resultType, 'success');
  assert.equal((await call(sandbox, { action: 'delete', id: 'chat.main' })).json.error.code, 'READ_ONLY_TEST_CHAT');
});

test('retained personal mains share chat schedule management without sharing sessions or crossing known chats', async t => {
  const f = chatFixture(t, 'personal');
  const owner = '11111111-1111-4111-8111-111111111111';
  const bot = 'aaaaaaaa-1111-4111-8111-111111111111';
  const identity = { tenantId: '22222222-2222-4222-8222-222222222222',
    botAppId: bot, appId: '33333333-3333-4333-8333-333333333333', userId: owner };
  const other = 'a:retained-other-main';
  f.conversations.upsertOnActivity({ id: other, kind: 'personal', serviceUrl: SERVICE_URL });
  for (const id of [f.mainId, other]) f.conversations.recordPersonalIdentity(id, identity);
  f.conversations.initializePersonalScopes();
  const legacy = f.schedules.insert({ conversationId: other, cron: '0 9 * * *', prompt: 'Legacy task' });
  assert.ok((await call(f.toolFor(), { action: 'list' })).json.some(row => row.id === legacy.id));
  assert.equal((await call(f.toolFor(), { action: 'update', id: legacy.id, prompt: 'Edited legacy task' }))
    .result.resultType, 'success');
  assert.equal(f.schedules.get(legacy.id).conversationId, other);
  const task = f.conversations.createPersonalTaskThread(f.mainId, 'isolated-handoff', 'abc', 'Isolated handoff');
  const isolated = f.schedules.insert({ conversationId: task.id, cron: '0 9 * * *', prompt: 'Private task' });
  assert.ok(!(await call(f.toolFor(), { action: 'list' })).json.some(row => row.id === isolated.id));
  const isolatedTool = f.toolFor(task.id);
  assert.equal(isolatedTool.parameters.toJSONSchema().properties.chatPostMode, undefined);
  assert.deepEqual((await call(isolatedTool, { action: 'list' })).json.map(row => row.id), [isolated.id]);
  assert.equal((await call(isolatedTool, { action: 'get', id: legacy.id })).json.error.code, 'NOT_OWNER');

  f.conversations.recordChatAddress(other, f.chatId);
  const target = f.conversations.createChatThread(other, f.chatId, '300', 'Another main child');
  const scheduled = f.schedules.insert({ conversationId: other, postMode: 'new_thread',
    cron: '0 9 * * *', prompt: 'Original task' });
  const events = new EventsRepo(f.db);
  events.append({ id: 'same-chat-owner', conversationId: f.child.id, source: 'user', actorKind: 'user',
    actorId: owner, kind: 'message', text: 'Update the synthetic scheduled report.', raw: {} });
  const tool = f.toolFor(f.child.id, {
    getToolCaller: () => ({ source: 'teams', actorAadId: owner }),
    getAuthorizationSource: (task, sourceId) => captureScheduleAuthorizationSource(
      events, bot, owner, 'same-chat-owner', task, sourceId, f.conversations),
  });
  assert.equal((await call(tool, { action: 'update', id: scheduled.id, prompt: 'Updated report' }))
    .result.resultType, 'success');
  const row = f.schedules.get(scheduled.id);
  assert.equal(row.conversationId, other);
  assert.equal(row.authorizationSource.eventId, 'same-chat-owner');
  const stores = { events, schedules: f.schedules, conversations: f.conversations, botAppId: bot, ownerAadId: owner };
  events.append({ conversationId: target.id, source: 'schedule', actorKind: 'system', kind: 'message', text: row.prompt,
    raw: { event: { scheduleId: row.id, scheduleAuthorization: row.authorizationSource } } });
  assert.equal(scheduledAuthorizationContext(stores, target.id).source.id, 'same-chat-owner');
  const foreign = 'a:different-containing-chat';
  f.conversations.upsertOnActivity({ id: foreign, kind: 'personal', serviceUrl: SERVICE_URL, personalIdentity: identity });
  f.conversations.recordChatAddress(foreign, '19:different-personal-chat@thread.v2');
  const foreignRow = f.schedules.insert({ conversationId: foreign, cron: '0 9 * * *', prompt: 'Other chat task' });
  for (const action of ['get', 'update', 'disable', 'enable', 'delete']) {
    assert.equal((await call(tool, { action, id: foreignRow.id, prompt: 'Must not change' })).json.error.code, 'NOT_OWNER');
  }
  events.append({ conversationId: foreign, source: 'schedule', actorKind: 'system', kind: 'message', text: row.prompt,
    raw: { event: { scheduleId: row.id, scheduleAuthorization: row.authorizationSource } } });
  assert.throws(() => scheduledAuthorizationContext(stores, foreign));
});

test('chat modes reject channel/unknown contexts and preserve channel-only scope validation', async t => {
  const f = chatFixture(t);
  for (const conversationKind of ['channel', 'unknown']) {
    const tool = buildScheduleTools({
      conversationId: conversationKind === 'channel' ? POST_1 : 'unknown',
      conversationKind, schedules: f.schedules,
    })[0];
    assert.equal(tool.parameters.toJSONSchema().properties.chatPostMode, undefined);
    assert.equal((await call(tool, { action: 'create', cron: '0 9 * * *', prompt: 'Task',
      chatPostMode: 'new_thread' })).json.error.code, 'CHAT_MODE_REQUIRES_CHAT');
  }
  for (const args of [
    { scope: 'current_channel', chatPostMode: 'main' },
    { chatPostMode: 'current', channelPostMode: 'new_post' },
    { chatPostMode: 'another_thread' },
  ]) {
    const result = await call(f.toolFor(), { action: 'create', cron: '0 9 * * *', prompt: 'Task', ...args });
    assert.equal(result.result.resultType, 'failure');
  }
  assert.equal(f.schedules.list().length, 0);
});

test('each new-thread fire prepares a fresh child while fixed/default chat schedules stay bound', async t => {
  const f = chatFixture(t);
  const caller = { source: 'teams', actorAadId: '11111111-1111-4111-8111-111111111111' };
  const prepared = [], dispatched = [];
  const scanner = new ScheduleScanner({
    schedules: f.schedules, conversations: f.conversations, log() {},
    orchestrator: {
      async prepareScheduledChatThread(parentId, title) {
        prepared.push({ parentId, title });
        const child = f.conversations.createChatThread(parentId, f.chatId, String(300 + prepared.length), title);
        assert.ok(child.chatRootMessageId);
        return child;
      },
      async handle(event) { dispatched.push(event); },
    },
  });
  const created = await call(f.toolFor(f.child.id, { getToolCaller: () => caller }), {
    action: 'create', cron: '0 9 * * *', prompt: 'Rendered {{schedule_name}}',
    displayName: 'Daily report', chatPostMode: 'new_thread',
  });
  const row = f.schedules.get(created.json.id);
  assert.equal(row.conversationId, f.mainId);
  for (let i = 0; i < 2; i++) assert.equal((await scanner.fireNow(row.id)).status, 'fired');
  assert.deepEqual(prepared, [
    { parentId: f.mainId, title: 'Daily report' }, { parentId: f.mainId, title: 'Daily report' },
  ]);
  assert.notEqual(dispatched[0].conversationId, dispatched[1].conversationId);
  for (const event of dispatched) {
    assert.equal(f.conversations.get(event.conversationId).chatParentId, f.mainId);
    assert.equal(event.text, 'Rendered Daily report');
    assert.equal(event.provenanceSource, 'schedule');
    assert.equal(event.eventSource, 'schedule');
    assert.equal(event.scheduleId, row.id);
    assert.equal(event.actorAadId, caller.actorAadId);
    assert.equal(event.executionSource, caller.source);
    assert.equal(event.occurrenceId, undefined);
  }
  assert.equal(f.schedules.get(row.id).conversationId, f.mainId);
  for (const conversationId of [f.mainId, f.child.id]) {
    const fixed = f.schedules.insert({ conversationId, cron: '0 9 * * *', prompt: 'Fixed' });
    assert.equal((await scanner.fireNow(fixed.id)).status, 'fired');
    assert.equal(dispatched.at(-1).conversationId, conversationId);
  }
  assert.equal(prepared.length, 2);
});

test('new-thread script skips and sandbox fires never create a live chat thread; prepare failures do not dispatch', async t => {
  const f = chatFixture(t);
  let prepares = 0, dispatches = 0, sandboxTurns = 0;
  const scanner = new ScheduleScanner({
    schedules: f.schedules, conversations: f.conversations, log() {},
    orchestrator: {
      async prepareScheduledChatThread() { prepares++; throw new Error('Unconfirmed Teams root'); },
      async handle() { dispatches++; },
    },
    testChatRegistry: { pushScheduledTurn() { sandboxTurns++; } },
  });
  const row = f.schedules.insert({
    conversationId: f.mainId, cron: '0 9 * * *', prompt: 'Task', postMode: 'new_thread',
  });
  assert.equal((await scanner.fireNow(row.id, { targetTestChatId: 'isolated-test-chat' })).status, 'fired');
  assert.equal(sandboxTurns, 1);
  assert.equal(prepares, 0);
  assert.equal(f.schedules.get(row.id).lastFiredAt, null);
  if (hasWindowsPwsh) {
    for (const [script, status] of [['exit 0', 'skipped_no_output'], ['exit 7', 'skipped_failed']]) {
      f.schedules.update(row.id, { script, scriptTimeoutMs: 10000 });
      assert.equal((await scanner.fireNow(row.id)).status, status);
      assert.equal(prepares, 0);
    }
  }
  f.schedules.update(row.id, { script: '' });
  assert.equal((await scanner.fireNow(row.id)).status, 'error');
  assert.match(f.schedules.get(row.id).lastError, /Unconfirmed Teams root/);
  assert.equal(prepares, 1);
  assert.equal(dispatches, 0);
});

test('new-thread authorization inherits its original Owner source only within the containing Teams chat', async t => {
  const f = chatFixture(t);
  const owner = '11111111-1111-4111-8111-111111111111';
  const bot = 'aaaaaaaa-1111-4111-8111-111111111111';
  const events = new EventsRepo(f.db);
  const quote = 'Read the synthetic report and publish its approved summary in new threads here.';
  events.append({ id: 'chat-owner', conversationId: f.child.id, source: 'user', actorKind: 'user',
    actorId: owner, kind: 'message', text: quote, raw: {} });
  const recordTool = buildAuthorizationRecordTool({
    conversationId: f.child.id, events, ownerAadId: owner, getCurrentActor: () => ({ turnId: 'chat-owner' }),
  })[0];
  assert.equal((await recordTool.handler({ kind: 'grant', quote }, {})).resultType, 'success');
  const stores = { events, schedules: f.schedules, conversations: f.conversations, botAppId: bot, ownerAadId: owner };
  const tool = f.toolFor(f.child.id, {
    getToolCaller: () => ({ source: 'teams', actorAadId: owner }),
    getAuthorizationSource: (task, sourceId) => captureScheduleAuthorizationSource(
      events, bot, owner, 'chat-owner', task, sourceId, f.conversations),
  });
  const created = await call(tool, { action: 'create', cron: '0 9 * * *',
    prompt: 'Publish report', chatPostMode: 'new_thread' });
  assert.equal(created.result.resultType, 'success');
  const row = f.schedules.get(created.json.id);
  assert.equal(row.authorizationSource.eventId, 'chat-owner');
  const scheduledInput = id => events.append({
    conversationId: id, source: 'schedule', actorKind: 'system', kind: 'message', text: row.prompt,
    raw: { event: { scheduleId: row.id, scheduleAuthorization: row.authorizationSource } },
  });
  scheduledInput(f.sibling.id);
  const context = scheduledAuthorizationContext(stores, f.sibling.id);
  assert.equal(context.source.conversationId, f.child.id);
  assert.equal(scheduledAuthorizationSnapshot(stores, f.sibling.id, context).records[0].quote, quote);
  assert.equal(scheduledAuthorizationEvidence(stores, row, f.sibling.id, row.authorizationSource)
    .task.destination, f.mainId);
  assert.throws(() => scheduledAuthorizationContext({ ...stores, conversations: undefined }, f.sibling.id));
  assert.throws(() => scheduledAuthorizationContext({ ...stores, botAppId: 'other-bot' }, f.sibling.id));
  const foreign = '19:other-chat@thread.v2';
  f.conversations.upsertOnActivity({ id: foreign, kind: 'groupChat', serviceUrl: SERVICE_URL });
  for (const id of [foreign, `${f.mainId};messageid=999`]) {
    scheduledInput(id);
    assert.throws(() => scheduledAuthorizationContext(stores, id));
  }
  events.append({ id: 'foreign-owner', conversationId: foreign, source: 'user', actorKind: 'user',
    actorId: owner, kind: 'message', text: quote, raw: {} });
  const refused = await call(tool, {
    action: 'update', id: row.id, authorizationSourceEventId: 'foreign-owner',
  });
  assert.equal(refused.json.error.code, 'AUTHORIZATION_SOURCE_REQUIRED');
  assert.deepEqual(f.schedules.get(row.id).authorizationSource, row.authorizationSource);
  f.schedules.update(row.id, { prompt: 'Changed task' });
  assert.throws(() => scheduledAuthorizationSnapshot(stores, f.sibling.id, context));
});

test('verified Owner can record schedule_id changes for an unbound same-thread schedule without weakening cross-thread, destination, or origin checks', async () => {
  const db = openDb(':memory:');
  migrate(db);
  try {
    const owner = '11111111-1111-4111-8111-111111111111';
    const other = '22222222-2222-4222-8222-222222222222';
    const bot = 'aaaaaaaa-1111-4111-8111-111111111111';
    const conversations = new ConversationsRepo(db);
    const events = new EventsRepo(db);
    const schedules = new SchedulesRepo(db);
    const mainId = 'a:personal-main';
    const chatId = '19:owner_bot@unq.gbl.spaces';
    conversations.upsertOnActivity({ id: mainId, kind: 'personal', serviceUrl: SERVICE_URL });
    conversations.recordChatAddress(mainId, chatId);
    const thread = conversations.createChatThread(mainId, chatId, '100', 'Daily report thread');
    const sibling = conversations.createChatThread(mainId, chatId, '200', 'Sibling thread');
    conversations.upsertOnActivity({ id: CHANNEL, kind: 'channel', serviceUrl: SERVICE_URL });
    conversations.upsertOnActivity({ id: POST_1, kind: 'channel', serviceUrl: SERVICE_URL });
    conversations.upsertOnActivity({ id: POST_2, kind: 'channel', serviceUrl: SERVICE_URL });

    const localTask = schedules.insert({ id: 'sch.local-thread', conversationId: thread.id, cron: '0 18 * * 1-5', prompt: 'Cutoff 5pm' });
    const siblingTask = schedules.insert({ id: 'sch.sibling-thread', conversationId: sibling.id, cron: '0 18 * * 1-5', prompt: 'Sibling report' });
    const mainTask = schedules.insert({ id: 'sch.main-chat', conversationId: mainId, cron: '0 18 * * 1-5', prompt: 'Main chat report' });
    const unboundNewThread = schedules.insert({ id: 'sch.unbound-new-thread', conversationId: mainId, cron: '0 18 * * 1-5', prompt: 'New thread report', postMode: 'new_thread' });
    const scriptedNewThread = schedules.insert({ id: 'sch.scripted-new-thread', conversationId: mainId, cron: '0 18 * * 1-5', prompt: 'Scripted report', postMode: 'new_thread', script: 'Write-Output hi' });
    const channelRootTask = schedules.insert({ id: 'sch.channel-root', conversationId: CHANNEL, cron: '0 9 * * *', prompt: 'Channel root post' });
    const unboundNewPost = schedules.insert({ id: 'sch.unbound-new-post', conversationId: POST_1, cron: '0 9 * * *', prompt: 'Legacy new post', postMode: 'new_post' });

    const stores = { events, schedules, conversations, botAppId: bot, ownerAadId: owner };
    assert.equal(isCurrentConversationUnboundSchedule(stores, thread.id, localTask.id), true);
    assert.equal(isCurrentConversationUnboundSchedule(stores, thread.id, siblingTask.id), false);
    assert.equal(isCurrentConversationUnboundSchedule(stores, thread.id, mainTask.id), false);
    assert.equal(isCurrentConversationUnboundSchedule(stores, mainId, unboundNewThread.id), false);
    assert.equal(isCurrentConversationUnboundSchedule(stores, mainId, scriptedNewThread.id), false);
    assert.equal(isCurrentConversationUnboundSchedule(stores, CHANNEL, channelRootTask.id), false);
    assert.equal(isCurrentConversationUnboundSchedule(stores, POST_1, unboundNewPost.id), false);

    let current = 'owner-change';
    const quote = 'Change the reporting cutoff on this recurring schedule to 6pm.';
    events.append({ id: current, conversationId: thread.id, source: 'user', actorKind: 'user', actorId: owner, kind: 'message', text: quote, ts: 200, raw: {} });
    const configuration = captureOwnerAuthorizationConfiguration(events, thread.id, owner, quote);
    const [tool] = buildAuthorizationRecordTool({
      events, conversationId: thread.id, ownerAadId: owner,
      getCurrentActor: () => ({ turnId: current }),
      getOwnerConfiguration: () => configuration,
      getScheduleOrigin: sid => scheduledAuthorizationContext(stores, thread.id, sid),
      isCurrentConversationSchedule: sid => isCurrentConversationUnboundSchedule(stores, thread.id, sid),
    });

    const ok = await tool.handler({ kind: 'change', quote, schedule_id: localTask.id }, {});
    assert.equal(ok.resultType, 'success');
    const body = JSON.parse(ok.textResultForLlm);
    assert.equal(body.recorded, true);
    assert.equal(body.record.scheduleId, localTask.id);
    assert.equal(body.record.sourceEventId, current);
    assert.equal(authorizationSnapshot(events, thread.id, owner).records.length, 1);

    const dup = await tool.handler({ kind: 'change', quote, schedule_id: localTask.id }, {});
    assert.equal(dup.resultType, 'success');
    assert.equal(JSON.parse(dup.textResultForLlm).recorded, false);

    for (const input of [
      { kind: 'change', quote, schedule_id: siblingTask.id },
      { kind: 'change', quote, schedule_id: mainTask.id },
      { kind: 'change', quote, schedule_id: unboundNewThread.id },
      { kind: 'change', quote, schedule_id: 'sch.does-not-exist' },
      { source: 'schedule-origin', kind: 'change', quote, schedule_id: localTask.id },
      { source: 'owner-config', kind: 'change', quote, schedule_id: localTask.id },
    ]) {
      const rejected = await tool.handler(input, {});
      assert.equal(rejected.resultType, 'failure');
      assert.equal(JSON.parse(rejected.textResultForLlm).error.code, 'OWNER_SOURCE_REQUIRED');
    }

    events.append({ id: 'non-owner', conversationId: thread.id, source: 'user', actorKind: 'user', actorId: other, kind: 'message', text: quote, ts: 210, raw: {} });
    events.append({ id: 'bot-msg', conversationId: thread.id, source: 'bot', actorKind: 'bot', actorId: owner, kind: 'message', text: quote, ts: 220, raw: {} });
    events.append({ id: 'sched-turn', conversationId: thread.id, source: 'schedule', actorKind: 'system', actorId: owner, kind: 'message', text: quote, ts: 230, raw: {} });
    events.append({ id: 'foreign-owner', conversationId: sibling.id, source: 'user', actorKind: 'user', actorId: owner, kind: 'message', text: quote, ts: 240, raw: {} });
    for (const actorId of ['non-owner', 'bot-msg', 'sched-turn', 'foreign-owner']) {
      current = actorId;
      const rejected = await tool.handler({ kind: 'change', quote, schedule_id: localTask.id }, {});
      assert.equal(rejected.resultType, 'failure');
      assert.equal(JSON.parse(rejected.textResultForLlm).error.code, 'OWNER_SOURCE_REQUIRED');
    }

    events.append({ id: 'bound-grant', conversationId: POST_1, source: 'user', actorKind: 'user', actorId: owner, kind: 'message', text: 'Publish daily.', ts: 100, raw: {} });
    const boundBase = { id: 'sch.bound-post', conversationId: POST_1, cron: '0 9 * * *', prompt: 'Publish daily', postMode: 'new_post' };
    const boundRow = schedules.insert({
      ...boundBase,
      authorizationSource: captureScheduleAuthorizationSource(events, bot, owner, 'bound-grant', boundBase, undefined, conversations),
    });
    events.append({ id: 'bound-input', conversationId: POST_2, source: 'schedule', actorKind: 'system', actorId: owner, kind: 'message', text: boundRow.prompt, raw: { event: { scheduleId: boundRow.id, scheduleAuthorization: boundRow.authorizationSource } } });
    const localReplyInOutput = schedules.insert({ id: 'sch.output-reply', conversationId: POST_2, cron: '0 10 * * *', prompt: 'Local follow-up' });
    events.append({ id: 'output-owner', conversationId: POST_2, source: 'user', actorKind: 'user', actorId: owner, kind: 'message', text: 'Update local follow-up cutoff.', ts: 300, raw: {} });
    const [outputTool] = buildAuthorizationRecordTool({
      events, conversationId: POST_2, ownerAadId: owner,
      getCurrentActor: () => ({ turnId: 'output-owner' }),
      getScheduleOrigin: sid => scheduledAuthorizationContext(stores, POST_2, sid),
      isCurrentConversationSchedule: sid => isCurrentConversationUnboundSchedule(stores, POST_2, sid),
    });
    const outputLocalOk = await outputTool.handler({ kind: 'change', quote: 'Update local follow-up cutoff.', schedule_id: localReplyInOutput.id }, {});
    assert.equal(outputLocalOk.resultType, 'success');
    assert.equal(JSON.parse(outputLocalOk.textResultForLlm).record.scheduleId, localReplyInOutput.id);
    assert.equal(authorizationSnapshot(events, POST_2, owner).records[0].scheduleId, localReplyInOutput.id);

    schedules.update(boundRow.id, { prompt: 'Changed out of band' });
    assert.equal(isCurrentConversationUnboundSchedule(stores, POST_1, boundRow.id), false);
    events.append({ id: 'orig-owner', conversationId: POST_1, source: 'user', actorKind: 'user', actorId: owner, kind: 'message', text: 'Edit tampered task.', ts: 310, raw: {} });
    const [origTool] = buildAuthorizationRecordTool({
      events, conversationId: POST_1, ownerAadId: owner,
      getCurrentActor: () => ({ turnId: 'orig-owner' }),
      getScheduleOrigin: sid => scheduledAuthorizationContext(stores, POST_1, sid),
      isCurrentConversationSchedule: sid => isCurrentConversationUnboundSchedule(stores, POST_1, sid),
    });
    const tamperedRejected = await origTool.handler({ kind: 'change', quote: 'Edit tampered task.', schedule_id: boundRow.id }, {});
    assert.equal(tamperedRejected.resultType, 'failure');
    assert.equal(JSON.parse(tamperedRejected.textResultForLlm).error.code, 'OWNER_SOURCE_REQUIRED');
  } finally { db.close(); }
});

test('Owner records a same-thread schedule change and updates the personal-chat schedule in place without changing destination', async t => {
  const f = chatFixture(t, 'personal');
  const owner = '11111111-1111-4111-8111-111111111111';
  const bot = 'aaaaaaaa-1111-4111-8111-111111111111';
  const events = new EventsRepo(f.db);
  const stores = { events, schedules: f.schedules, conversations: f.conversations, botAppId: bot, ownerAadId: owner };
  let current = 'personal-create';
  events.append({ id: current, conversationId: f.child.id, source: 'user', actorKind: 'user', actorId: owner,
    kind: 'message', text: 'Create a daily summary here with a 5pm cutoff.', ts: 100, raw: {} });
  const tool = f.toolFor(f.child.id, {
    getToolCaller: () => ({ source: 'teams', actorAadId: owner }),
    getAuthorizationSource: (task, sourceId) => captureScheduleAuthorizationSource(
      events, bot, owner, current, task, sourceId, f.conversations),
  });
  const recorder = buildAuthorizationRecordTool({
    events, conversationId: f.child.id, ownerAadId: owner,
    getCurrentActor: () => ({ turnId: current }),
    getScheduleOrigin: id => scheduledAuthorizationContext(stores, f.child.id, id),
    isCurrentConversationSchedule: id => isCurrentConversationUnboundSchedule(stores, f.child.id, id),
  })[0];

  const created = await call(tool, { action: 'create', cron: '0 18 * * 1-5', prompt: 'Daily report (5pm cutoff)' });
  assert.equal(created.result.resultType, 'success');
  assert.equal(created.json.chatPostMode, 'current');
  assert.equal(created.json.authorizationSourceEventId, null);

  current = 'personal-cutoff-change';
  const quote = 'Change the reporting cutoff on this schedule to 6pm.';
  events.append({ id: current, conversationId: f.child.id, source: 'user', actorKind: 'user', actorId: owner,
    kind: 'message', text: quote, ts: 200, raw: {} });

  const recorded = await recorder.handler({ kind: 'change', quote, schedule_id: created.json.id }, {});
  assert.equal(recorded.resultType, 'success');
  assert.equal(JSON.parse(recorded.textResultForLlm).record.scheduleId, created.json.id);

  const explicit = await call(tool, {
    action: 'update', id: created.json.id, prompt: 'Daily report (6pm cutoff)', authorizationSourceEventId: current,
  });
  assert.equal(explicit.result.resultType, 'failure');
  assert.equal(explicit.json.error.code, 'AUTHORIZATION_BINDING_UNSUPPORTED');

  const updated = await call(tool, { action: 'update', id: created.json.id, prompt: 'Daily report (6pm cutoff)' });
  assert.equal(updated.result.resultType, 'success');
  assert.equal(updated.json.prompt, 'Daily report (6pm cutoff)');
  assert.equal(updated.json.conversationId, f.child.id);
  assert.equal(updated.json.chatPostMode, 'current');
  assert.equal(updated.json.authorizationSourceEventId, null);
});

test('recording a schedule_id change for a co-located unbound reply schedule does not pause a bound channel script task', {
  skip: !hasWindowsPwsh && 'requires PowerShell on Windows',
}, async t => {
  const f = scriptAuthorizationFixture(t);
  const boundScript = await f.create();
  const replyCreated = await call(f.tool, {
    action: 'create', cron: '0 10 * * *', enabled: false, prompt: 'Reply cutoff 5pm', channelPostMode: 'reply',
  });
  assert.equal(replyCreated.result.resultType, 'success');
  const replyRow = f.schedules.get(replyCreated.json.id);
  assert.equal(replyRow.authorizationSource, null);

  f.append('reply-cutoff-change', 'Change the reply schedule cutoff to 6pm.');
  const recorder = buildAuthorizationRecordTool({
    events: f.events, conversationId: POST_1, ownerAadId: f.stores.ownerAadId,
    getCurrentActor: () => ({ turnId: 'reply-cutoff-change' }),
    getScheduleOrigin: id => scheduledAuthorizationContext(f.stores, POST_1, id),
    isCurrentConversationSchedule: id => isCurrentConversationUnboundSchedule(f.stores, POST_1, id),
  })[0];
  const recorded = await recorder.handler({
    kind: 'change', schedule_id: replyRow.id, quote: 'Change the reply schedule cutoff to 6pm.',
  }, {});
  assert.equal(recorded.resultType, 'success');
  assert.equal(JSON.parse(recorded.textResultForLlm).record.scheduleId, replyRow.id);

  const updatedReply = await call(f.tool, { action: 'update', id: replyRow.id, prompt: 'Reply cutoff 6pm' });
  assert.equal(updatedReply.result.resultType, 'success');

  const fired = await f.scanner.fireNow(boundScript.id);
  assert.equal(fired.status, 'fired', fired.result?.stderr);
  assert.equal(fired.result.stdout, 'SCRIPT1101-RESULT');
});
