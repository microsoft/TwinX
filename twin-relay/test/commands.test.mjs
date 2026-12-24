// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { randomUUID } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { Activity } from '@microsoft/agents-activity';
import { handleTeamsCommand, splitCommandOutput } from '../dist/relay/commands.js';
import { getBotState, state } from '../dist/relay/state.js';
import { log } from '../dist/shared/log.js';
import { messageStats } from '../dist/shared/message-stats.js';
import { BotsRepo } from '../dist/registry/bots-repo.js';
import { mountMessagesRoute, handleMessageCheckView } from '../dist/relay/teams.js';
const BOT = '0419f592-2268-48ab-a0e4-d432994b516e';
const TENANT = '11111111-1111-4111-8111-111111111111';
const OWNER = '11111111-2222-4333-8444-555555555555';
const OTHER = 'aaaaaaaa-bbbb-4ccc-8ddd-eeeeeeeeeeee';
test.beforeEach(() => state.bots.clear());
function fixture(overrides = {}) {
  const activity = Activity.fromObject({
    type: 'message', id: randomUUID(), channelId: 'msteams', text: 'context',
    serviceUrl: 'https://smba.trafficmanager.net/amer/',
    conversation: { id: '19:test@thread.tacv2;messageid=111', tenantId: TENANT, conversationType: 'channel' },
    from: { id: '29:owner', aadObjectId: OWNER },
    recipient: { id: `28:${BOT}`, isTargeted: true },
    channelData: { tenant: { id: TENANT } }, ...overrides,
  });
  const requests = [], posts = [], personal = [], invokes = [];
  const socket = { connected: true, timeout(ms) { assert.equal(ms, 120000); return this; },
    async emitWithAck(event, request) { requests.push({ event, request }); return { ok: true, text: 'Native **output**', markdown: true }; } };
  Object.assign(getBotState(BOT), { ownerOid: OWNER, caps: ['teams-commands'], socket });
  const bot = { botAppId: BOT, ownerOid: OWNER, status: 'active', adminEnabled: null, enabled: true };
  const deps = { bot, tenantId: TENANT, currentBot: async () => bot,
    connector: { axiosInstance: { post: async (url, body, options) => {
      posts.push({ url, body, options }); return { data: { id: randomUUID() } };
    } } },
    sendPersonal: async (text, markdown) => { personal.push({ text, markdown }); },
  };
  return { activity, deps, requests, posts, personal, invokes, socket };
}

function inboundCommand(f, repo, targeted = true) {
  let post;
  const adapter = {
    ConnectorClientKey: 'connector',
    process: async (_req, _res, turn) => turn({
      activity: f.activity,
      turnState: new Map([['connector', f.deps.connector]]),
      sendActivity: activity => {
        if (activity.type === 'invokeResponse') { f.invokes.push(activity.value); return Promise.resolve(); }
        return f.deps.sendPersonal(activity.text, activity.textFormat === 'markdown');
      },
    }),
  };
  mountMessagesRoute({
    use() {},
    post(path, handler) { assert.equal(path, '/api/messages'); post = handler; },
  }, () => ({ adapters: new Map([[BOT, adapter]]), authConfig: { tenantId: TENANT } }), repo);
  // Exercise the mounted post-JWT handler with an isolated adapter, never a real Teams transport.
  return () => post({
    headers: { authorization: `Bearer e30.${Buffer.from(JSON.stringify({ aud: BOT })).toString('base64url')}.test` },
    body: { recipient: { isTargeted: targeted } },
  }, {});
}

test('chat commands forward only authenticated native chat address to capable Main clients', async () => {
  for (const kind of ['personal', 'groupChat', 'channel']) {
    for (const capable of [false, true]) {
      const f = fixture({
        text: '/fork',
        conversation: { id: kind === 'personal' ? 'a:parent' : '19:chat@thread.v2', tenantId: TENANT, conversationType: kind },
        channelData: { tenant: { id: TENANT }, chat: { id: '19:chat@thread.v2' }, replyChain: { id: '12345' } },
      });
      if (capable) getBotState(BOT).caps.push('chat-threads-v1');
      await handleTeamsCommand(f.activity, true, f.deps);
      assert.equal(f.requests.length, 1);
      const request = f.requests[0].request;
      assert.equal(request.conversationId, f.activity.conversation.id);
      if (capable && kind !== 'channel') {
        assert.equal(request.chatId, '19:chat@thread.v2');
        assert.equal(request.chatRootMessageId, '12345');
      } else {
        assert.equal(Object.hasOwn(request, 'chatId'), false);
        assert.equal(Object.hasOwn(request, 'chatRootMessageId'), false);
      }
    }
  }
});

for (const [verb, capability, data] of [
  ['twinMessageCheckView', 'message-check-user-views', { noticeId: randomUUID() }],
]) {
test(`${verb} invoke returns a user-specific response, not a public message`, async () => {
  for (const [actor, statusCode] of [[OWNER, 200], [OTHER, 200], [OWNER, 500]]) {
    const f = fixture({
      type: 'invoke', name: 'adaptiveCard/action', replyToId: 'message-check-card',
      from: { id: `29:${actor}`, aadObjectId: actor },
      value: { action: { type: 'Action.Execute', verb, data } },
    });
    getBotState(BOT).caps.push(capability);
    const responses = [];
    f.socket.timeout = ms => { assert.equal(ms, 4000); return f.socket; };
    const reply = { status: 200, body: statusCode === 500 ? {
      statusCode, type: 'application/vnd.microsoft.error',
      value: { code: 'BindingPending', message: 'Wait a moment, then refresh the card.' },
    } : {
      statusCode: 200, type: 'application/vnd.microsoft.card.adaptive',
      value: { type: 'AdaptiveCard', body: [{ type: 'TextBlock', text: 'Reply review details' }] },
    } };
    f.socket.emitWithAck = async (event, request) => {
      f.requests.push({ event, request });
      return reply;
    };
    assert.equal(await handleMessageCheckView({
      activity: f.activity, sendActivity: async value => { responses.push(value); },
    }, f.deps.bot, TENANT), true);
    assert.equal(f.requests[0].event, 'feedbackView');
    assert.equal(f.requests[0].request.from.aadObjectId, actor, 'forward the actual viewer identity');
    assert.equal(responses[0].type, 'invokeResponse');
    assert.deepEqual(responses[0].value, reply);
    assert.deepEqual(f.posts, []);
    assert.deepEqual(f.personal, []);
  }
});
}

for (const [verb, capability] of [
  ['twinMessageCheckView', 'message-check-user-views'],
]) {
test(`unavailable ${verb} views never post a public or private fallback`, async () => {
  for (const failure of ['old-client', 'disabled', 'invalid-bot', 'timeout']) {
    const f = fixture({
      type: 'invoke', name: 'adaptiveCard/action', replyToId: 'message-check-card',
      value: { action: { type: 'Action.Execute', verb, data: { noticeId: randomUUID() } } },
    });
    if (failure !== 'old-client') getBotState(BOT).caps.push(capability);
    if (failure === 'disabled') f.deps.bot.enabled = false;
    if (failure === 'invalid-bot') f.activity.recipient.id = `28:${OTHER}`;
    f.socket.timeout = () => f.socket;
    f.socket.emitWithAck = async () => { throw new Error('test view unavailable'); };
    const responses = [];
    await handleMessageCheckView({
      activity: f.activity, sendActivity: async value => { responses.push(value); },
    }, f.deps.bot, TENANT);
    assert.equal(responses[0].type, 'invokeResponse');
    assert.equal(responses[0].value.status, 503);
    assert.deepEqual(f.posts, []);
    assert.deepEqual(f.personal, []);
  }
  const f = fixture({ type: 'invoke', name: 'adaptiveCard/action',
    value: { action: { verb: 'another-feature' } } });
  assert.equal(await handleMessageCheckView({ activity: f.activity }, f.deps.bot, TENANT), false);
});
}

test('mounted product feedback card invokes return only 400 even with legacy capabilities', async (t) => {
  const f = fixture({ type: 'invoke', name: 'adaptiveCard/action', replyToId: 'feedback-card',
    value: { action: { type: 'Action.Execute', verb: 'twinFeedbackView', data: { draftId: randomUUID() } } } });
  const repo = new BotsRepo({ describe: () => 'legacy-card-view-test', loadBots: async () => [f.deps.bot] });
  await repo.init();
  getBotState(BOT).caps.push('feedback-user-views', 'message-check-user-views');
  f.socket.timeout = () => f.socket;
  f.socket.emit = t.mock.fn();
  await inboundCommand(f, repo)();
  assert.deepEqual(f.invokes, [{ status: 400 }]);
  assert.equal(f.socket.emit.mock.callCount(), 0);
  assert.deepEqual(f.requests, []);
  assert.deepEqual(f.posts, []);
  assert.deepEqual(f.personal, []);
});

for (const [name, elapsed, refreshElsewhere, fail, expectedPosts] of [
  ['within-window result', 29_999, false, false, 1],
  ['expiry-boundary revocation', 30_000, false, false, 0],
  ['long-running command revocation', 120_000, false, false, 0],
  ['another caller already refreshed', 1_000, true, false, 0],
  ['expired storage failure', 30_000, false, true, 0],
]) {
  test(`mounted private command uses delay at entry and return: ${name}`, async t => {
    t.mock.timers.enable({ apis: ['Date'], now: 100_000 });
    const f = fixture(), row = { ...f.deps.bot };
    let reads = 0, unavailable = false;
    const repo = new BotsRepo({
      describe: () => 'command-delay-test',
      loadBots: async () => {
        reads++;
        if (unavailable) throw new Error('command policy unavailable');
        return [structuredClone(row)];
      },
    });
    await repo.init();
    const reload = repo.reload.bind(repo), modes = [];
    t.mock.method(repo, 'reload', mode => { modes.push(mode); return reload(mode); });
    row.status = 'disabled';
    f.socket.emitWithAck = async (event, request) => {
      f.requests.push({ event, request });
      t.mock.timers.tick(elapsed);
      if (refreshElsewhere) await repo.reload();
      unavailable = fail;
      return { ok: true, text: 'Private result' };
    };
    await inboundCommand(f, repo)();
    assert.equal(f.requests.length, 1, 'entry accepts a cached active policy');
    assert.equal(f.posts.length, expectedPosts);
    assert.deepEqual(f.personal, []);
    assert.equal(reads, elapsed >= 30_000 || refreshElsewhere ? 2 : 1);
    assert.deepEqual(modes, refreshElsewhere ? ['delay', undefined, 'delay'] : ['delay', 'delay']);
    if (expectedPosts) {
      assert.equal(f.posts[0].body.text, 'Private result');
      assert.equal(f.posts[0].body.recipient.isTargeted, true);
    }
  });
}

test('mounted private command refreshes an expired entry snapshot before executing', async t => {
  t.mock.timers.enable({ apis: ['Date'], now: 100_000 });
  const f = fixture(), row = { ...f.deps.bot };
  let reads = 0;
  const repo = new BotsRepo({
    describe: () => 'command-entry-test',
    loadBots: async () => { reads++; return [structuredClone(row)]; },
  });
  await repo.init();
  row.status = 'disabled';
  t.mock.timers.tick(30_000);
  await inboundCommand(f, repo)();
  assert.equal(reads, 2, 'entry and result checks share one refreshed snapshot');
  assert.equal(f.requests.length, 0);
  assert.equal(f.posts.length, 1);
  assert.equal(f.posts[0].body.text, 'This bot is disabled.');
  assert.equal(f.posts[0].body.recipient.isTargeted, true);
});

test('channel approval clicks go only to a connected owner client with no Teams reply', async t => {
  const observations = [];
  t.mock.method(log, 'info', (message, fields) => {
    if (message === '[memory-card] action evaluated') observations.push(fields);
  });
  for (const condition of ['owner', 'other', 'offline', 'disabled', 'wrong-tenant']) {
    const f = fixture({ value: { action: 'channelMemoryApproval', operation: 'approve' },
      ...(condition === 'other' ? { from: { id: '29:other', aadObjectId: OTHER } } : {}),
      ...(condition === 'wrong-tenant' ? { channelData: { tenant: { id: OTHER } } } : {}) });
    const receipts = [];
    f.socket.emit = (event, payload) => receipts.push([event, payload]);
    if (condition === 'offline') f.socket.connected = false;
    if (condition === 'disabled') f.deps.bot.status = 'disabled';
    await inboundCommand(f, { reload: async () => {}, getByBotAppId: () => f.deps.bot })();
    assert.deepEqual(receipts.map(([event, payload]) => [event, payload.id, payload.activity.value]),
      condition === 'owner' ? [['ownerTargetedCardAction', f.activity.id, f.activity.value]] : []);
    assert.deepEqual([...f.posts, ...f.personal, ...f.requests, ...f.invokes], []);
    const observed = observations.at(-1);
    assert.equal(observed.outcome, condition === 'owner' ? 'forwarded' : 'rejected');
    assert.deepEqual(observed.failedChecks, {
      owner: [], other: ['owner'], offline: ['connected'], disabled: ['enabled'], 'wrong-tenant': ['channelTenant'],
    }[condition]);
    assert.equal(JSON.stringify(observed).includes('channelMemoryApproval'), false);
  }
});

test('main-agent Stop card clicks go only to a connected owner client across channel, groupChat, and personal with no Teams reply', async t => {
  const observations = [];
  t.mock.method(log, 'info', (message, fields) => {
    if (message === '[main-agent-stop] action evaluated') observations.push(fields);
  });
  const turnId = 'aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa';
  for (const condition of [
    'channel-owner', 'group-owner', 'personal-owner',
    'other', 'offline', 'disabled', 'wrong-tenant', 'missing-reply', 'bare-channel', 'oversized',
  ]) {
    const convOverrides = condition === 'group-owner'
      ? { conversation: { id: '19:group-chat@thread.v2', conversationType: 'groupChat', tenantId: TENANT } }
      : condition === 'personal-owner'
        ? { conversation: { id: 'a:personal-chat', conversationType: 'personal', tenantId: TENANT },
            channelData: { tenant: { id: TENANT }, app: { id: 'teams-app-1' } } }
        : condition === 'bare-channel'
          ? { conversation: { id: '19:chan@thread.tacv2', conversationType: 'channel', tenantId: TENANT } }
          : {};
    const f = fixture({
      replyToId: condition === 'missing-reply' ? undefined : 'card-msg-1',
      value: condition === 'oversized'
        ? { action: 'mainAgentStop', turnId, pad: 'x'.repeat(5_000) }
        : { action: 'mainAgentStop', turnId },
      ...convOverrides,
      ...(condition === 'other' ? { from: { id: '29:other', aadObjectId: OTHER } } : {}),
      ...(condition === 'wrong-tenant' ? { channelData: { tenant: { id: OTHER } } } : {}),
    });
    const receipts = [];
    f.socket.emit = (event, payload) => receipts.push([event, payload]);
    if (condition === 'offline') f.socket.connected = false;
    if (condition === 'disabled') f.deps.bot.status = 'disabled';
    await inboundCommand(f, { reload: async () => {}, getByBotAppId: () => f.deps.bot })();
    const allowed = condition === 'channel-owner' || condition === 'group-owner' || condition === 'personal-owner';
    assert.deepEqual(receipts.map(([event, payload]) => [event, payload.id, payload.activity.value, payload.activity.replyToId]),
      allowed ? [['ownerTargetedCardAction', f.activity.id, f.activity.value, 'card-msg-1']] : []);
    if (condition === 'personal-owner') {
      assert.equal(receipts[0][1].activity.channelData?.app?.id, 'teams-app-1');
    }
    assert.deepEqual([...f.posts, ...f.personal, ...f.requests, ...f.invokes], []);
    const observed = observations.at(-1);
    assert.equal(observed.outcome, allowed ? 'forwarded' : 'rejected');
    assert.deepEqual(observed.failedChecks, {
      'channel-owner': [], 'group-owner': [], 'personal-owner': [],
      other: ['owner'], offline: ['connected'], disabled: ['enabled'],
      'wrong-tenant': ['channelTenant'], 'missing-reply': ['replyToId'],
      'bare-channel': ['scope'], oversized: ['size'],
    }[condition]);
  }
});

test('guardrailSetup card clicks forward only for connected owner in channel thread, groupChat, or owner personal 1:1 and reject non-owner/wrong-tenant', async t => {
  const observations = [];
  t.mock.method(log, 'info', (message, fields) => {
    if (message === '[guardrail-setup-card] action evaluated') observations.push(fields);
  });
  for (const condition of [
    'channel-owner', 'group-owner', 'personal-owner',
    'other', 'offline', 'disabled', 'wrong-tenant', 'missing-reply', 'bare-channel', 'oversized',
  ]) {
    const convOverrides = condition === 'group-owner'
      ? { conversation: { id: '19:group-chat@thread.v2', conversationType: 'groupChat', tenantId: TENANT } }
      : condition === 'personal-owner'
        ? { conversation: { id: 'a:personal-chat', conversationType: 'personal', tenantId: TENANT } }
        : condition === 'bare-channel'
          ? { conversation: { id: '19:chan@thread.tacv2', conversationType: 'channel', tenantId: TENANT } }
          : {};
    const f = fixture({
      replyToId: condition === 'missing-reply' ? undefined : 'guardrail-card-1',
      value: condition === 'oversized'
        ? { action: 'guardrailSetup', operation: 'apply', pad: 'x'.repeat(9_000) }
        : { action: 'guardrailSetup', operation: 'apply', scopeId: '19:chan@thread.tacv2' },
      ...convOverrides,
      ...(condition === 'other' ? { from: { id: '29:other', aadObjectId: OTHER } } : {}),
      ...(condition === 'wrong-tenant' ? { channelData: { tenant: { id: OTHER } } } : {}),
    });
    const receipts = [];
    f.socket.emit = (event, payload) => receipts.push([event, payload]);
    if (condition === 'offline') f.socket.connected = false;
    if (condition === 'disabled') f.deps.bot.status = 'disabled';
    await inboundCommand(f, { reload: async () => {}, getByBotAppId: () => f.deps.bot })();
    const allowed = condition === 'channel-owner' || condition === 'group-owner' || condition === 'personal-owner';
    assert.deepEqual(
      receipts.map(([event, payload]) => [event, payload.id, payload.activity.value, payload.activity.replyToId]),
      allowed ? [['ownerTargetedCardAction', f.activity.id, f.activity.value, 'guardrail-card-1']] : [],
    );
    assert.deepEqual([...f.posts, ...f.personal, ...f.requests, ...f.invokes], []);
    const observed = observations.at(-1);
    assert.equal(observed.outcome, allowed ? 'forwarded' : 'rejected');
    assert.deepEqual(observed.failedChecks, {
      'channel-owner': [], 'group-owner': [], 'personal-owner': [],
      other: ['owner'], offline: ['connected'], disabled: ['enabled'],
      'wrong-tenant': ['channelTenant'], 'missing-reply': ['replyToId'],
      'bare-channel': ['scope'], oversized: ['size'],
    }[condition]);
  }
});

test('ownerPersonalSetup card clicks forward only for connected owner in personal 1:1 and reject shared spaces, non-owner, or invalid scope', async t => {
  const observations = [];
  t.mock.method(log, 'info', (message, fields) => {
    if (message === '[owner-personal-setup-card] action evaluated') observations.push(fields);
  });
  for (const condition of [
    'personal-owner',
    'group-owner', 'channel-owner', 'other', 'offline', 'disabled', 'wrong-tenant', 'missing-reply', 'oversized',
  ]) {
    const convOverrides = condition === 'group-owner'
      ? { conversation: { id: '19:group-chat@thread.v2', conversationType: 'groupChat', tenantId: TENANT } }
      : condition === 'channel-owner'
        ? { conversation: { id: '19:chan@thread.tacv2;messageid=123', conversationType: 'channel', tenantId: TENANT } }
        : { conversation: { id: 'a:personal-chat', conversationType: 'personal', tenantId: TENANT } };
    const f = fixture({
      replyToId: condition === 'missing-reply' ? undefined : 'personal-setup-card-1',
      value: condition === 'oversized'
        ? { action: 'ownerPersonalSetup', operation: 'apply', pad: 'x'.repeat(5_000) }
        : { action: 'ownerPersonalSetup', operation: 'apply', scopeId: 'twin.personal.abc' },
      ...convOverrides,
      ...(condition === 'other' ? { from: { id: '29:other', aadObjectId: OTHER } } : {}),
      ...(condition === 'wrong-tenant' ? { channelData: { tenant: { id: OTHER } } } : {}),
    });
    const receipts = [];
    f.socket.emit = (event, payload) => receipts.push([event, payload]);
    if (condition === 'offline') f.socket.connected = false;
    if (condition === 'disabled') f.deps.bot.status = 'disabled';
    await inboundCommand(f, { reload: async () => {}, getByBotAppId: () => f.deps.bot })();
    const allowed = condition === 'personal-owner';
    assert.deepEqual(
      receipts.map(([event, payload]) => [event, payload.id, payload.activity.value, payload.activity.replyToId]),
      allowed ? [['ownerTargetedCardAction', f.activity.id, f.activity.value, 'personal-setup-card-1']] : [],
    );
    assert.deepEqual([...f.posts, ...f.personal, ...f.requests, ...f.invokes], []);
    const observed = observations.at(-1);
    assert.equal(observed.outcome, allowed ? 'forwarded' : 'rejected');
    assert.deepEqual(observed.failedChecks, {
      'personal-owner': [],
      'group-owner': ['scope'], 'channel-owner': ['scope'],
      other: ['owner'], offline: ['connected'], disabled: ['enabled'],
      'wrong-tenant': ['channelTenant'], 'missing-reply': ['replyToId'],
      oversized: ['size'],
    }[condition]);
  }
});

test('authenticated targeted command forwards to capable client and renders native output privately', async () => {
  const f = fixture();
  assert.equal(f.activity.recipient.isTargeted, undefined);
  assert.equal(await handleTeamsCommand(f.activity, true, f.deps), true);
  assert.equal(f.requests[0].event, 'teamsCommand');
  assert.equal(f.requests[0].request.command, 'context');
  assert.equal(Object.hasOwn(f.requests[0].request, 'ownerManualSetting'), false);
  assert.equal(f.requests[0].request.conversationId, f.activity.conversation.id);
  assert.equal(f.posts[0].url, `v3/conversations/${encodeURIComponent(f.activity.conversation.id)}/activities?isTargetedActivity=true`);
  assert.equal(f.posts[0].body.text, 'Native **output**');
  assert.equal(f.posts[0].body.textFormat, 'markdown');
  assert.equal(f.posts[0].body.recipient.id, '29:owner');
  assert.equal(f.posts[0].body.recipient.isTargeted, true);
  assert.deepEqual(f.posts[0].body.entities, [{ type: 'targetedMessageInfo', messageId: f.activity.id }]);
  assert.equal(f.posts[0].options.maxRedirects, 0);
  assert.deepEqual(f.personal, []);
});
test('diagnose image metadata and short-lived token use the capable command transport once', async () => {
  const attachments = [
    { contentType: 'image/png', contentUrl: 'https://smba.trafficmanager.net/v3/attachments/image/views/original', name: 'failure.png' },
    { contentType: 'application/octet-stream', contentUrl: 'https://example.test/ignored-file' },
  ];
  const f = fixture({ text: '/diagnose Explain this screenshot', attachments });
  getBotState(BOT).caps.push('teams-command-images');
  let enrichments = 0;
  f.deps.enrich = async () => { enrichments++; return { attachmentToken: { token: 'synthetic-token' } }; };
  assert.equal(await handleTeamsCommand(f.activity, true, f.deps), true);
  assert.equal(f.requests.length, 1);
  assert.deepEqual(f.requests[0].request.attachments, [attachments[0]]);
  assert.deepEqual(f.requests[0].request.attachmentToken, { token: 'synthetic-token' });
  assert.equal(f.posts[0].body.text.includes('synthetic-token'), false);
  assert.equal(enrichments, 1);
  await handleTeamsCommand(f.activity, true, f.deps);
  assert.equal(f.requests.length, 1);
  assert.equal(enrichments, 1);
});

test('image commands require a capable owner client; text-only commands and unrelated attachments keep their old envelope', async () => {
  for (const condition of ['old-client', 'other', 'offline', 'text-only', 'unrelated']) {
    const f = fixture({ text: condition === 'unrelated' ? '/status' : '/diagnose Inspect',
      ...(condition === 'text-only' ? {} : { attachments: [
        { contentType: 'image/png', contentUrl: 'https://smba.trafficmanager.net/v3/attachments/image/views/original' },
      ] }),
      ...(condition === 'other' ? { from: { id: '29:other', aadObjectId: OTHER } } : {}),
    });
    if (condition === 'offline') f.socket.connected = false;
    f.deps.enrich = async () => { assert.fail('No enrichment for rejected, image-free or unrelated commands'); };
    await handleTeamsCommand(f.activity, true, f.deps);
    assert.equal(f.requests.length, ['text-only', 'unrelated'].includes(condition) ? 1 : 0, condition);
    if (f.requests.length) {
      assert.equal(Object.hasOwn(f.requests[0].request, 'attachments'), false);
      assert.equal(Object.hasOwn(f.requests[0].request, 'attachmentToken'), false);
    }
    if (condition === 'old-client') assert.match(f.posts[0].body.text, /Update the Twin client/);
  }
});

test('owner settings use the native 1:1, targeted, or @mentioned channel command routes', async () => {
  const text = '/setting set suggested-actions true --scope 19:test@thread.tacv2';
  for (const variant of ['personal', 'targeted', 'mention']) {
    const f = variant === 'personal' ? fixture({
      conversation: { id: 'a:owner', tenantId: TENANT, conversationType: 'personal' }, text,
    }) : variant === 'mention' ? fixture({
      text: `<at>Twin</at> ${text}`, entities: [{ type: 'mention', text: '<at>Twin</at>', mentioned: { id: `28:${BOT}` } }],
    }) : fixture({ text });
    assert.equal(await handleTeamsCommand(f.activity, variant === 'targeted', f.deps), true);
    assert.equal(f.requests.length, 1);
    assert.equal(f.requests[0].request.command, text);
    assert.equal(f.requests[0].request.ownerManualSetting, true);
    if (variant === 'personal') {
      assert.equal(f.personal.length, 1);
      assert.deepEqual(f.posts, []);
    } else {
      assert.deepEqual(f.personal, []);
      assert.equal(f.posts[0].body.recipient.isTargeted, true);
      assert.match(f.posts[0].url, /\?isTargetedActivity=true$/);
    }
  }
  const unaddressed = fixture({ text });
  assert.equal(await handleTeamsCommand(unaddressed.activity, false, unaddressed.deps), false);
  assert.deepEqual(unaddressed.requests, []);
});

test('native side-question menu uses the same private command transport as fork', async () => {
  for (const command of ['btw Explain this', 'ask Explain this', 'fork Investigation | Follow up']) {
    const f = fixture({ text: command });
    assert.equal(await handleTeamsCommand(f.activity, true, f.deps), true);
    assert.equal(f.requests[0].request.command, command);
    assert.equal(f.requests[0].request.conversationId, f.activity.conversation.id);
    assert.equal(f.posts[0].body.recipient.id, '29:owner');
    assert.equal(f.posts[0].body.recipient.isTargeted, true);
    assert.deepEqual(f.posts[0].body.entities, [{ type: 'targetedMessageInfo', messageId: f.activity.id }]);
    assert.deepEqual(f.personal, []);
  }
});

test('ordinary channel and group mention-slash commands reuse the private transport with untouched arguments', async () => {
  for (const kind of ['channel', 'groupChat']) {
    for (const command of ['/help', '/status', '/btw Explain this &amp; that', '/ask Explain this',
      '/model gpt-6.1-sol effort=high', '/fork Title | Body\nNext line', '/future-command --new']) {
      const id = kind === 'channel' ? '19:side@thread.tacv2;messageid=222' : '19:side@thread.v2';
      const f = fixture({
        conversation: { id, tenantId: TENANT, conversationType: kind },
        text: `<p><at>Twin</at>&nbsp;${command}</p>`,
        entities: [{ type: 'mention', text: '<at>Twin</at>', mentioned: { id: `28:${BOT}` } }],
      });
      const original = f.activity.toJsonString();
      assert.equal(await handleTeamsCommand(f.activity, false, f.deps), true);
      assert.equal(f.requests.length, 1);
      assert.equal(f.requests[0].request.command, command);
      assert.equal(f.requests[0].request.conversationId, id);
      assert.equal(Object.hasOwn(f.requests[0].request, 'ownerManualSetting'), false);
      assert.equal(f.posts[0].body.recipient.id, '29:owner');
      assert.equal(f.posts[0].body.recipient.isTargeted, true);
      assert.equal(f.posts[0].body.entities, undefined, 'Public inputs do not claim a private source message');
      assert.deepEqual(f.personal, []);
      assert.equal(f.activity.toJsonString(), original);
      await handleTeamsCommand(f.activity, false, f.deps);
      assert.equal(f.requests.length, 1, 'Recorded delivery is not executed twice');
    }
  }
});

test('mention-slash admission requires a leading real recipient mention, whitespace and unquoted text', async () => {
  const mention = '<at>Twin</at>';
  for (const patch of [
    { text: `${mention}/help` },
    { text: `${mention}\u2060/context` },
    { text: `Please ${mention} /help` },
    { text: `/help ${mention}` },
    { text: `${mention} help` },
    { text: `${mention}` },
    { text: '@Twin /help' },
    { text: `${mention} /help`, entities: [] },
    { text: `${mention} /help`, entities: [{ type: 'mention', text: mention, mentioned: { id: `28:${OTHER}` } }] },
    { text: `<at>Other</at> ${mention} /help`, entities: [
      { type: 'mention', text: '<at>Other</at>', mentioned: { id: `28:${OTHER}` } },
      { type: 'mention', text: mention, mentioned: { id: `28:${BOT}` } },
    ] },
    { text: `<blockquote>${mention} /help</blockquote>` },
    { text: `${mention} <code>/help</code>` },
    { text: `<pre>${mention} /help</pre>` },
    { text: `<div itemtype="http://schema.skype.com/Reply">${mention} /help</div>` },
    { text: `${mention} /help`, value: { command: '/help' } },
  ]) {
    const f = fixture({ entities: [{ type: 'mention', text: mention, mentioned: { id: `28:${BOT}` } }], ...patch });
    assert.equal(await handleTeamsCommand(f.activity, false, f.deps), false, JSON.stringify(patch));
    assert.deepEqual(f.requests, []);
    assert.deepEqual(f.posts, []);
  }
});

test('mention-slash admission accepts Teams compose mention IDs, invisible spacing and whitespace', async () => {
  for (const [text, mention, expected] of [
    ['<p><at id="1204237712">Twin &amp; Dev</at> /usage</p>', '<at id="1204237712">Twin &amp; Dev</at>', '/usage'],
    ['<p><at>Twin</at>&#160;/usage</p>', '<at>Twin</at>', '/usage'],
    ['<p><at>Twin</at>\t/usage</p>', '<at>Twin</at>', '/usage'],
    ['\u2060<at>Twin Dev</at>\u2060\u2060&nbsp;/context', '<at>Twin Dev</at>', '/context'],
    ['<p>\u2060<at id="1204237712">Twin &amp; Dev</at>\u2060&nbsp;\u2060/context</p>', '<at id="1204237712">Twin &amp; Dev</at>', '/context'],
    ['<p>\u200b<at>Twin</at>\u200b /context</p>', '<at>Twin</at>', '/context'],
    ['<at>Twin</at>\u2060 /context', '<at>Twin</at>', '/context'],
    ['<at>Twin</at> \u2060/context', '<at>Twin</at>', '/context'],
  ]) {
    const f = fixture({ text,
      entities: [{ type: 'mention', text: mention, mentioned: { id: `28:${BOT}` } }],
    });
    const original = f.activity.toJsonString();
    assert.equal(await handleTeamsCommand(f.activity, undefined, f.deps), true, text);
    assert.equal(f.requests[0].request.command, expected);
    assert.equal(f.requests[0].request.conversationId, f.activity.conversation.id);
    assert.equal(f.posts[0].body.recipient.isTargeted, true);
    assert.equal(f.activity.toJsonString(), original);
  }
});

test('mention-slash commands retain owner, envelope, availability and capability guards', async () => {
  for (const condition of ['other', 'bot', 'tenant', 'recipient', 'disabled', 'offline', 'old-client']) {
    const f = fixture({
      text: '<at>Twin</at> /new-session confirm',
      entities: [{ type: 'mention', text: '<at>Twin</at>', mentioned: { id: `28:${BOT}` } }],
    });
    if (condition === 'other') f.activity.from.aadObjectId = OTHER;
    if (condition === 'bot') f.activity.from.id = `28:${OTHER}`;
    if (condition === 'tenant') f.activity.channelData.tenant.id = OTHER;
    if (condition === 'recipient') f.activity.recipient.id = `28:${OTHER}`;
    if (condition === 'disabled') f.deps.bot.status = 'disabled';
    if (condition === 'offline') f.socket.connected = false;
    if (condition === 'old-client') getBotState(BOT).caps = [];
    assert.equal(await handleTeamsCommand(f.activity, false, f.deps), condition !== 'recipient', condition);
    assert.deepEqual(f.requests, []);
    assert.deepEqual(f.personal, []);
    if (['bot', 'tenant', 'recipient'].includes(condition)) {
      assert.deepEqual(f.posts, []);
    } else {
      assert.equal(f.posts.length, 1);
      assert.equal(f.posts[0].body.recipient.isTargeted, true);
    }
  }
});

test('group @mention settings forward only the owner and send a targeted reply in the group', async () => {
  const id = '19:console-settings-group@thread.v2';
  const conversation = { id, tenantId: TENANT, conversationType: 'groupChat' };
  const command = '/setting set suggested-actions true';
  const mention = '<at>Twin</at>';
  for (const actor of [OWNER, OTHER]) {
    const from = { id: `29:${actor}`, aadObjectId: actor };
    const f = fixture({ conversation, from, text: `${mention} ${command}`,
      entities: [{ type: 'mention', text: mention, mentioned: { id: `28:${BOT}` } }],
    });
    const repo = new BotsRepo({ describe: () => 'group-settings-test', loadBots: async () => [f.deps.bot] });
    await repo.init();
    await inboundCommand(f, repo, false)();

    if (actor === OWNER) {
      assert.equal(f.requests.length, 1);
      assert.equal(f.requests[0].event, 'teamsCommand');
      const request = f.requests[0].request;
      assert.equal(request.command, command);
      assert.equal(request.ownerManualSetting, true);
      assert.equal(request.conversationId, id);
      assert.equal(request.actorOid, OWNER);
    } else {
      assert.deepEqual(f.requests, []);
    }
    assert.equal(f.posts.length, 1);
    assert.equal(f.posts[0].url, `v3/conversations/${encodeURIComponent(id)}/activities?isTargetedActivity=true`);
    assert.deepEqual(f.posts[0].body.recipient, { id: from.id, isTargeted: true });
    assert.equal(f.posts[0].body.text, actor === OWNER ? 'Native **output**' : 'Commands are available only to this bot owner.');
    assert.deepEqual(f.personal, []);
  }

  const unaddressed = fixture({ conversation, text: command });
  assert.equal(await handleTeamsCommand(unaddressed.activity, false, unaddressed.deps), false);
  assert.deepEqual(unaddressed.requests, []);
  assert.deepEqual(unaddressed.posts, []);
});

test('Relay does not admit settings from non-owners, bots, cards, or quoted or formatted code', async () => {
  const text = '/setting set suggested-actions true';
  for (const patch of [
    { from: { id: '29:other', aadObjectId: OTHER } },
    { from: { id: `28:${BOT}`, aadObjectId: OWNER } },
    { channelData: { tenant: { id: OTHER } } },
    { value: { setting: true } },
    { attachments: [{ contentType: 'application/vnd.microsoft.card.adaptive', content: {} }] },
    { text: `<blockquote>${text}</blockquote>` },
    { text: `<div itemtype="http://schema.skype.com/Reply">${text}</div>` },
    { text: `<pre>${text}</pre>` },
  ]) {
    const f = fixture({ text, ...patch });
    assert.equal(await handleTeamsCommand(f.activity, true, f.deps), true);
    assert.deepEqual(f.requests, []);
    assert.deepEqual(f.personal, []);
  }
});

test('settings accept inline Teams HTML bodies through each private command route', async () => {
  const command = `/setting confirm ${randomUUID()} workiq-default true`;
  for (const variant of ['personal', 'groupChat', 'channel', 'targeted']) {
    const shared = variant === 'groupChat' || variant === 'channel';
    const text = shared ? `<at>Twin</at> ${command}` : command;
    const f = fixture({
      conversation: { id: '19:settings@thread.tacv2;messageid=111', tenantId: TENANT,
        conversationType: variant === 'targeted' ? 'channel' : variant },
      text,
      entities: shared ? [{ type: 'mention', text: '<at>Twin</at>', mentioned: { id: `28:${BOT}` } }] : [],
      attachments: [{ contentType: 'text/html',
        content: `<p>${shared ? '<span itemtype="http://schema.skype.com/Mention" itemscope="" itemid="0">Twin</span>&nbsp;' : ''}<span>${command}</span></p>` }],
    });
    const original = f.activity.toJsonString();
    await inboundCommand(f, { reload: async () => {}, getByBotAppId: () => f.deps.bot }, variant === 'targeted')();
    assert.equal(f.requests.length, 1, variant);
    assert.equal(f.requests[0].request.command, command);
    assert.equal(f.requests[0].request.ownerManualSetting, true);
    assert.equal(Object.hasOwn(f.requests[0].request, 'attachments'), false);
    assert.equal(f.activity.toJsonString(), original);
    if (variant === 'personal') {
      assert.equal(f.personal.length, 1);
      assert.deepEqual(f.posts, []);
    } else {
      assert.deepEqual(f.personal, []);
      assert.equal(f.posts.length, 1);
      assert.equal(f.posts[0].body.recipient.isTargeted, true);
      assert.deepEqual(f.posts[0].body.entities, variant === 'targeted'
        ? [{ type: 'targetedMessageInfo', messageId: f.activity.id }] : undefined);
    }
  }
});

test('settings reject files, URLs, malformed bodies and quotes even with a valid HTML body', async () => {
  const text = '/setting set workiq-default true';
  const body = { contentType: 'text/html', content: `<p>${text}</p>` };
  for (const attachment of [
    { contentType: 'application/vnd.microsoft.teams.file.download.info', content: { downloadUrl: 'https://example.test/file' } },
    { contentType: 'application/vnd.microsoft.card.adaptive', content: {} },
    { contentType: 'image/png', contentUrl: 'https://example.test/image.png' },
    { ...body, contentUrl: 'https://example.test/file.html' },
    { ...body, thumbnailUrl: 'https://example.test/preview.png' },
    { ...body, content: {} },
    { ...body, content: null },
    { ...body, content: undefined },
    { ...body, content: '' },
    { ...body, content: ' \n ' },
    { ...body, content: '<p>\u200b&#x2060;&nbsp;</p>' },
    { ...body, content: '<p></p>' },
    { ...body, content: `<p title="${text}` },
    { ...body, content: `<blockquote>${text}</blockquote>` },
    { ...body, content: `<div itemtype="http://schema.skype.com/Reply">${text}</div>` },
    { ...body, content: `<div itemtype="http://schema.skype.com/Repl&#121;">${text}</div>` },
    { ...body, content: `<PRE>${text}</PRE>` },
    { ...body, content: `<code>${text}</code>` },
    { ...body, content: `<attachment id="file">${text}</attachment>` },
    { ...body, content: `<blockquote>${text}` },
    { ...body, content: `<pre title="${text}` },
  ]) {
    const f = fixture({ text, attachments: [body, attachment] });
    await inboundCommand(f, { reload: async () => {}, getByBotAppId: () => f.deps.bot })();
    assert.deepEqual(f.requests, [], JSON.stringify(attachment));
    assert.deepEqual(f.posts, []);
    assert.deepEqual(f.personal, []);
  }
});

test('HTML settings retain owner, tenant, addressing, card and raw-text guards', async () => {
  const text = '/setting set workiq-default true';
  for (const patch of [
    { from: { id: '29:other', aadObjectId: OTHER } },
    { from: { id: `28:${BOT}`, aadObjectId: OWNER } },
    { channelData: { tenant: { id: OTHER } } },
    { recipient: { id: `28:${OTHER}` } },
    { value: { setting: true } },
    { text: `<blockquote>${text}</blockquote>` },
    { text: `<pre>${text}</pre>` },
    { text: `<code>${text}</code>` },
  ]) {
    const f = fixture({ text, attachments: [{ contentType: 'text/html', content: `<p>${text}</p>` }], ...patch });
    assert.equal(await handleTeamsCommand(f.activity, true, f.deps), true);
    assert.deepEqual(f.requests, []);
    assert.deepEqual(f.personal, []);
    assert.ok(f.posts.every(post => post.body.recipient.isTargeted === true));
  }
  const f = fixture({ text, attachments: [{ contentType: 'text/html', content: `<p>${text}</p>` }] });
  assert.equal(await handleTeamsCommand(f.activity, false, f.deps), false);
  assert.deepEqual(f.requests, []);
});

test('targeted Connector replies count as Teams sends only after a message id is returned', async () => {
  const count = () => messageStats.snapshot().bots.find(row => row.botAppId === BOT)?.cumulative.teams.sent ?? 0;
  const before = count();
  const success = fixture();
  await handleTeamsCommand(success.activity, true, success.deps);
  assert.equal(count(), before + 1);
  const empty = fixture();
  empty.deps.connector.axiosInstance.post = async () => ({ data: {} });
  await handleTeamsCommand(empty.activity, true, empty.deps);
  const failed = fixture();
  failed.deps.connector.axiosInstance.post = async () => { throw new Error('send failed'); };
  await handleTeamsCommand(failed.activity, true, failed.deps);
  assert.equal(count(), before + 1);
});
test('native normalization preserves original activity and other bot mentions', async () => {
  const mention = '<at>Bot</at>', text = `/${mention} context\u2060`;
  const f = fixture({ text, entities: [{ type: 'mention', text: mention, mentioned: { id: `28:${BOT}` } }] });
  await handleTeamsCommand(f.activity, true, f.deps);
  assert.equal(f.requests[0].request.command, '/ context');
  assert.equal(f.activity.text, text);
  const other = fixture({ text, entities: [{ type: 'mention', text: mention, mentioned: { id: `28:${OTHER}` } }] });
  await handleTeamsCommand(other.activity, true, other.deps);
  assert.notEqual(other.requests[0].request.command, '/ context');
});
test('empty targeted bot messages are forwarded without interpreting them or changing public messages', async () => {
  const mention = '<at>Bot</at>';
  for (const [text, forwarded] of [
    ['', ''], [' \u2060 ', ''], ['/', '/'], [`/${mention}\u2060`, '/'], [`/${mention} &nbsp;\u200b`, '/'],
  ]) {
    const f = fixture({ text, entities: [{ type: 'mention', text: mention, mentioned: { id: `28:${BOT}` } }] });
    assert.equal(await handleTeamsCommand(f.activity, true, f.deps), true);
    assert.equal(f.requests[0].request.command, forwarded);
    assert.equal(f.activity.text, text);
    assert.equal(f.posts[0].body.recipient.isTargeted, true);
    assert.equal(f.personal.length, 0);
  }
  for (const text of ['', '/', `/${mention}`]) {
    const f = fixture({ text });
    assert.equal(await handleTeamsCommand(f.activity, false, f.deps), false);
    assert.equal(f.requests.length, 0);
  }
  const personal = fixture({ text: '/', conversation: { id: 'a:owner', tenantId: TENANT, conversationType: 'personal' } });
  assert.equal(await handleTeamsCommand(personal.activity, undefined, personal.deps), true);
  assert.equal(personal.requests[0].request.command, '/');
});
test('bare-target forwarding retains owner and capability checks', async () => {
  for (const condition of ['nonowner', 'old-client']) {
    const f = fixture({ text: '/' });
    if (condition === 'nonowner') f.activity.from.aadObjectId = OTHER;
    else getBotState(BOT).caps = [];
    assert.equal(await handleTeamsCommand(f.activity, true, f.deps), true);
    assert.equal(f.requests.length, 0);
    assert.equal(f.posts[0].body.recipient.isTargeted, true);
  }
});
test('ordinary public text and channel slash text remain on normal path; personal explicit commands do not', async () => {
  for (const kind of ['personal', 'groupChat', 'channel']) {
    for (const text of ['usage', 'context', 'normal message']) {
      const f = fixture({ text, conversation: { id: 'known', tenantId: TENANT, conversationType: kind } });
      assert.equal(await handleTeamsCommand(f.activity, false, f.deps), false);
    }
  }
  const publicSlash = fixture({ text: '/usage' });
  assert.equal(await handleTeamsCommand(publicSlash.activity, false, publicSlash.deps), false);
  const personal = fixture({ text: '/context', conversation: { id: 'a:owner', tenantId: TENANT, conversationType: 'personal' } });
  assert.equal(await handleTeamsCommand(personal.activity, undefined, personal.deps), true);
  assert.equal(personal.posts.length, 0);
  assert.deepEqual(personal.personal, [{ text: 'Native **output**', markdown: true }]);
  assert.equal(personal.requests[0].request.command, '/context');
});
test('bot addressing selects the transport without interpreting command names or legacy aliases', async () => {
  const prefix = `/twin-${BOT.slice(0, 8)}:`;
  for (const text of [`${prefix}usage`, `${prefix}unknown`, prefix]) {
    const f = fixture({ text });
    assert.equal(await handleTeamsCommand(f.activity, false, f.deps), true);
    assert.equal(f.requests[0].request.command, text);
    assert.equal(f.posts[0].body.recipient.isTargeted, true);
  }
  for (const text of ['/usage', '/unknown', `/twin-${OTHER.slice(0, 8)}:usage`, 'usage']) {
    const f = fixture({ text });
    assert.equal(await handleTeamsCommand(f.activity, false, f.deps), false);
    assert.equal(f.requests.length, 0);
  }
  for (const text of ['/help', '/restart-copilot confirm', '/future-command --new', 'usage extra']) {
    const f = fixture({ text });
    assert.equal(await handleTeamsCommand(f.activity, true, f.deps), true);
    assert.equal(f.requests[0].request.command, text);
  }
});
test('relay enforces a transport size limit but does not provide command guidance', async () => {
  const accepted = fixture({ text: 'x'.repeat(2048) });
  await handleTeamsCommand(accepted.activity, true, accepted.deps);
  assert.equal(accepted.requests[0].request.command.length, 2048);
  const rejected = fixture({ text: 'x'.repeat(2049) });
  await handleTeamsCommand(rejected.activity, true, rejected.deps);
  assert.equal(rejected.requests.length, 0);
  assert.equal(rejected.posts[0].body.recipient.isTargeted, true);
  assert.match(rejected.posts[0].body.text, /transport limit/);
  assert.doesNotMatch(rejected.posts[0].body.text, /\/help/);
  const source = readFileSync(new URL('../src/relay/commands.ts', import.meta.url), 'utf8');
  assert.doesNotMatch(source, /['"]help['"]|:usage|parseTeamsCommand|TEAMS_COMMANDS|Invalid command/);
});
test('unsupported private content is only forwarded on the control RPC, never buffered', async () => {
  const f = fixture({ text: 'private unsupported prompt' });
  f.socket.emitWithAck = async (event, request) => {
    f.requests.push({ event, request }); return { ok: false, text: 'Unsupported command.' };
  };
  assert.equal(await handleTeamsCommand(f.activity, true, f.deps), true);
  assert.equal(f.requests[0].event, 'teamsCommand');
  assert.equal(f.posts[0].body.text, 'Unsupported command.');
  assert.equal(state.buffer.size, 0);
});
test('nonowner, wrong bot/tenant and malformed targeted fields cannot fetch data', async () => {
  for (const [overrides, targeted] of [
    [{ from: { id: '29:other', aadObjectId: OTHER } }, true],
    [{ recipient: { id: `28:${OTHER}` } }, true],
    [{ channelData: { tenant: { id: OTHER } } }, true],
    [{}, 'true'],
  ]) {
    const f = fixture(overrides);
    assert.equal(await handleTeamsCommand(f.activity, targeted, f.deps), true);
    assert.deepEqual(f.requests, []); assert.deepEqual(f.personal, []);
    for (const post of f.posts) assert.equal(post.body.recipient.isTargeted, true);
  }
});
test('old client, offline client and disabled bot fail closed privately', async () => {
  for (const condition of ['old', 'offline', 'disabled']) {
    const f = fixture();
    if (condition === 'old') getBotState(BOT).caps = ['teams-usage-command'];
    if (condition === 'offline') f.socket.connected = false;
    if (condition === 'disabled') f.deps.bot.status = 'disabled';
    await handleTeamsCommand(f.activity, true, f.deps);
    assert.equal(f.requests.length, 0);
    assert.equal(f.posts[0].body.recipient.isTargeted, true);
    assert.deepEqual(f.personal, []);
  }
});
test('response errors are private; stale socket and changed owner discard results', async () => {
  for (const condition of ['timeout', 'malformed', 'stale', 'owner-changed', 'disabled']) {
    const f = fixture();
    f.socket.emitWithAck = async () => {
      if (condition === 'timeout') throw new Error('simulated timeout');
      if (condition === 'malformed') return { ok: true, text: 12 };
      if (condition === 'stale') getBotState(BOT).socket = {};
      if (condition === 'owner-changed') f.deps.currentBot = async () => ({ ...f.deps.bot, ownerOid: OTHER });
      if (condition === 'disabled') f.deps.currentBot = async () => ({ ...f.deps.bot, status: 'disabled' });
      return { ok: true, text: 'Result' };
    };
    await handleTeamsCommand(f.activity, true, f.deps);
    assert.equal(f.posts.length, ['timeout', 'malformed'].includes(condition) ? 1 : 0);
    assert.deepEqual(f.personal, []);
  }
});
test('duplicate activity executes and delivers once; failed private send has no public fallback', async () => {
  const f = fixture();
  await Promise.all([handleTeamsCommand(f.activity, true, f.deps), handleTeamsCommand(f.activity, true, f.deps)]);
  await handleTeamsCommand(f.activity, true, f.deps);
  assert.equal(f.requests.length, 1); assert.equal(f.posts.length, 1);
  const failed = fixture();
  failed.deps.connector.axiosInstance.post = async () => { throw new Error('simulated send failure'); };
  assert.equal(await handleTeamsCommand(failed.activity, true, failed.deps), true);
  assert.deepEqual(failed.personal, []);
});
test('long output is lossless and every chunk is private', async () => {
  const text = ('line\u{1F600}\n'.repeat(8000));
  assert.equal(splitCommandOutput(text).join(''), text);
  assert.ok(splitCommandOutput(text).every(chunk => chunk.length <= 4001));
  const f = fixture(); f.socket.emitWithAck = async () => ({ ok: true, text });
  await handleTeamsCommand(f.activity, true, f.deps);
  assert.equal(f.posts.map(post => post.body.text).join(''), text);
  assert.ok(f.posts.every(post => post.body.recipient.isTargeted));
});
test('native terminal output is fenced per chunk without rewriting its content', async () => {
  const text = ('Context  中\n'.repeat(800)) + '```literal```';
  const f = fixture(); f.socket.emitWithAck = async () => ({ ok: true, text, preformatted: true });
  await handleTeamsCommand(f.activity, true, f.deps);
  const recovered = f.posts.map(post => {
    assert.equal(post.body.textFormat, 'markdown');
    const match = /^(`{3,})\n([\s\S]*)\n\1$/.exec(post.body.text);
    assert.ok(match);
    assert.ok(Buffer.byteLength(JSON.stringify(post.body)) < 28_000);
    return match[2];
  }).join('');
  assert.equal(recovered, text);
});
test('private command diagnostics contain metadata, not arbitrary message text', async () => {
  const f = fixture({ text: 'context private-marker' }), entries = [], original = log.info;
  log.info = (...args) => entries.push(args);
  try { await handleTeamsCommand(f.activity, true, f.deps); }
  finally { log.info = original; }
  assert.ok(!JSON.stringify(entries).includes('private-marker'));
});
test('mounted Owner-card views return a private invoke response without ordinary notices or forwarding', async () => {
  const f = fixture({ type: 'invoke', name: 'adaptiveCard/action', replyToId: 'owner-review-card',
    value: { action: { type: 'Action.Execute', verb: 'twinMessageCheckView', data: { noticeId: randomUUID() } } } });
  const repo = new BotsRepo({ describe: () => 'private-card-view-test', loadBots: async () => [f.deps.bot] });
  await repo.init();
  getBotState(BOT).caps.push('message-check-user-views');
  f.socket.timeout = ms => { assert.equal(ms, 4000); return f.socket; };
  f.socket.emit = () => assert.fail('Private views must not become ordinary forwarded activity.');
  f.socket.emitWithAck = async (event, request) => {
    f.requests.push({ event, request });
    return { status: 200, body: { statusCode: 200, type: 'application/vnd.microsoft.card.adaptive',
      value: { type: 'AdaptiveCard', body: [{ type: 'TextBlock', text: 'PRIVATE_WITHHELD_DRAFT' }] } } };
  };
  await inboundCommand(f, repo)();
  assert.equal(f.requests.length, 1);
  assert.equal(f.requests[0].event, 'feedbackView');
  assert.equal(f.requests[0].request.from.aadObjectId, OWNER);
  assert.match(JSON.stringify(f.invokes[0]), /PRIVATE_WITHHELD_DRAFT/);
  assert.deepEqual(f.posts, []);
  assert.deepEqual(f.personal, []);
});

test('privacy interception precedes notices, enrichment, persistence and forwarding', () => {
  const source = readFileSync(new URL('../src/relay/teams.ts', import.meta.url), 'utf8');
  const inbound = source.slice(source.indexOf('export async function handleInboundTurn('));
  assert.ok(source.includes('isTargeted: req.body?.recipient?.isTargeted'));
  const start = inbound.indexOf('if (await handleTeamsCommand(activity, options.isTargeted');
  assert.ok(start > 0);
  for (const marker of ['const disabledReply =', 'await captureRefAndOwner(activity, aud, repo', 'const delivery = forwardActivityToLaptop'])
    assert.ok(start < inbound.indexOf(marker));
});

test('nativePermissionDecision card submits forward only authenticated owner actions and reject/consume non-owner or invalid clicks', async (t) => {
  const observations = [];
  t.mock.method(log, 'info', (message, fields) => {
    if (message === '[native-permission-card] action evaluated') observations.push(fields);
  });
  const payload = {
    action: 'nativePermissionDecision',
    botAppId: BOT,
    conversationId: '19:chan@thread.tacv2;messageid=10',
    sessionId: 'sess-1',
    requestId: 'req-1',
    digest: '0123456789abcdef0123456789abcdef',
    decision: 'approve-once',
  };
  for (const condition of ['channel-owner', 'group-owner', 'personal-owner', 'non-owner', 'missing-reply', 'oversized']) {
    const convOverrides = condition === 'group-owner'
      ? { conversation: { id: '19:group-chat@thread.v2', conversationType: 'groupChat', tenantId: TENANT } }
      : condition === 'personal-owner'
        ? { conversation: { id: 'a:personal-chat', conversationType: 'personal', tenantId: TENANT },
            channelData: { tenant: { id: TENANT } } }
        : {};
    const f = fixture({
      replyToId: condition === 'missing-reply' ? undefined : 'perm-card-msg-1',
      value: condition === 'oversized' ? { ...payload, pad: 'x'.repeat(5_000) } : payload,
      ...convOverrides,
      ...(condition === 'non-owner' ? { from: { id: '29:other', aadObjectId: OTHER } } : {}),
    });
    const receipts = [];
    f.socket.emit = (event, data) => receipts.push([event, data]);
    await inboundCommand(f, { reload: async () => {}, getByBotAppId: () => f.deps.bot })();
    const allowed = condition === 'channel-owner' || condition === 'group-owner' || condition === 'personal-owner';
    assert.equal(receipts.length, allowed ? 1 : 0);
    if (allowed) {
      assert.equal(receipts[0][0], 'ownerTargetedCardAction');
      assert.equal(receipts[0][1].activity.replyToId, 'perm-card-msg-1');
    }
    assert.deepEqual([...f.posts, ...f.personal, ...f.requests, ...f.invokes], []);
    assert.equal(observations.at(-1).outcome, allowed ? 'forwarded' : 'rejected');
  }
});

test('nativeElicitationDecision card submits forward only authenticated owner actions up to 8 KB and reject/consume non-owner or invalid clicks', async (t) => {
  const observations = [];
  t.mock.method(log, 'info', (message, fields) => {
    if (message === '[native-elicitation-card] action evaluated') observations.push(fields);
  });
  const payload = {
    action: 'nativeElicitationDecision',
    botAppId: BOT,
    conversationId: '19:chan@thread.tacv2;messageid=10',
    sessionId: 'sess-1',
    requestId: 'elicit-1',
    digest: '0123456789abcdef0123456789abcdef',
    elicitationAction: 'accept',
    presetField: 'decision',
    presetValue: 'allow',
  };
  for (const condition of ['channel-owner', 'group-owner', 'personal-owner', 'non-owner', 'missing-reply', 'oversized']) {
    const convOverrides = condition === 'group-owner'
      ? { conversation: { id: '19:group-chat@thread.v2', conversationType: 'groupChat', tenantId: TENANT } }
      : condition === 'personal-owner'
        ? { conversation: { id: 'a:personal-chat', conversationType: 'personal', tenantId: TENANT },
            channelData: { tenant: { id: TENANT } } }
        : {};
    const f = fixture({
      replyToId: condition === 'missing-reply' ? undefined : 'elicit-card-msg-1',
      value: condition === 'oversized' ? { ...payload, f_0: 'x'.repeat(8_500) } : payload,
      ...convOverrides,
      ...(condition === 'non-owner' ? { from: { id: '29:other', aadObjectId: OTHER } } : {}),
    });
    const receipts = [];
    f.socket.emit = (event, data) => receipts.push([event, data]);
    await inboundCommand(f, { reload: async () => {}, getByBotAppId: () => f.deps.bot })();
    const allowed = condition === 'channel-owner' || condition === 'group-owner' || condition === 'personal-owner';
    assert.equal(receipts.length, allowed ? 1 : 0);
    if (allowed) {
      assert.equal(receipts[0][0], 'ownerTargetedCardAction');
      assert.equal(receipts[0][1].activity.replyToId, 'elicit-card-msg-1');
    }
    assert.deepEqual([...f.posts, ...f.personal, ...f.requests, ...f.invokes], []);
    assert.equal(observations.at(-1).outcome, allowed ? 'forwarded' : 'rejected');
  }
});

test('personal 1:1 chat_message_thread slash command replies post to replyChains instead of main chat', async () => {
  const count = () => messageStats.snapshot().bots.find(row => row.botAppId === BOT)?.cumulative.teams.sent ?? 0;
  const before = count();
  const chatId = '19:owner-personal@unq.gbl.spaces';
  const rootId = '1796700000000';
  const f = fixture({
    id: '1796707789846',
    text: '/context',
    conversation: { id: 'a:owner-personal', tenantId: TENANT, conversationType: 'personal' },
    channelData: { tenant: { id: TENANT }, chat: { id: chatId }, replyChain: { id: rootId } },
  });
  getBotState(BOT).caps.push('chat-threads-v1');
  const repo = new BotsRepo({ describe: () => 'personal-thread-command-test', loadBots: async () => [f.deps.bot] });
  await repo.init();
  await inboundCommand(f, repo, false)();

  assert.equal(f.requests.length, 1);
  assert.equal(f.requests[0].request.command, '/context');
  assert.equal(f.requests[0].request.chatId, chatId);
  assert.equal(f.requests[0].request.chatRootMessageId, rootId);
  assert.deepEqual(f.personal, []);
  assert.equal(f.posts.length, 1);
  assert.equal(f.posts[0].url, `v3/conversations/${encodeURIComponent(chatId)}/replyChains/${encodeURIComponent(rootId)}`);
  assert.deepEqual(f.posts[0].body, { type: 'message', text: 'Native **output**', textFormat: 'markdown' });
  assert.equal(f.posts[0].options.maxRedirects, 0);
  assert.equal(count(), before + 1);
});

test('personal 1:1 thread command fallback, targeted, groupChat and failure boundaries remain intact', async () => {
  const chatId = '19:owner-personal@unq.gbl.spaces';
  const rootId = '1796700000000';

  // Main chat (no replyChain or self-rooted) and invalid/missing chat/replyChain fall back to sendPersonal.
  for (const buildChannelData of [
    () => ({ tenant: { id: TENANT }, chat: { id: chatId } }),
    id => ({ tenant: { id: TENANT }, chat: { id: chatId }, replyChain: { id } }),
    () => ({ tenant: { id: TENANT }, replyChain: { id: rootId } }),
    () => ({ tenant: { id: TENANT }, chat: { id: 'bad chat' }, replyChain: { id: rootId } }),
    () => ({ tenant: { id: TENANT }, chat: { id: chatId }, replyChain: { id: '' } }),
    () => ({ tenant: { id: TENANT }, chat: { id: chatId }, replyChain: { id: 'bad root' } }),
    () => ({ tenant: { id: TENANT }, chat: { id: chatId }, replyChain: { id: '1'.repeat(513) } }),
  ]) {
    const id = randomUUID();
    const channelData = buildChannelData(id);
    const f = fixture({
      id,
      text: '/context',
      conversation: { id: 'a:owner-personal', tenantId: TENANT, conversationType: 'personal' },
      channelData,
    });
    assert.equal(await handleTeamsCommand(f.activity, false, f.deps), true);
    assert.equal(f.personal.length, 1, JSON.stringify(channelData));
    assert.deepEqual(f.posts, [], JSON.stringify(channelData));
  }

  // Targeted (privateMessage) in personal 1:1 still uses postTargeted.
  const privatePersonal = fixture({
    id: randomUUID(),
    text: '/context',
    conversation: { id: 'a:owner-personal', tenantId: TENANT, conversationType: 'personal' },
    channelData: { tenant: { id: TENANT }, chat: { id: chatId }, replyChain: { id: rootId } },
  });
  assert.equal(await handleTeamsCommand(privatePersonal.activity, true, privatePersonal.deps), true);
  assert.deepEqual(privatePersonal.personal, []);
  assert.equal(privatePersonal.posts.length, 1);
  assert.equal(privatePersonal.posts[0].url, `v3/conversations/${encodeURIComponent('a:owner-personal')}/activities?isTargetedActivity=true`);
  assert.equal(privatePersonal.posts[0].body.recipient.isTargeted, true);

  // Group chat message thread still uses postTargeted, never replyChains.
  const groupThread = fixture({
    id: randomUUID(),
    text: '<at>Twin</at> /context',
    entities: [{ type: 'mention', text: '<at>Twin</at>', mentioned: { id: `28:${BOT}` } }],
    conversation: { id: '19:group-chat@thread.v2', tenantId: TENANT, conversationType: 'groupChat' },
    channelData: { tenant: { id: TENANT }, chat: { id: '19:group-chat@thread.v2' }, replyChain: { id: rootId } },
  });
  assert.equal(await handleTeamsCommand(groupThread.activity, false, groupThread.deps), true);
  assert.deepEqual(groupThread.personal, []);
  assert.equal(groupThread.posts.length, 1);
  assert.equal(groupThread.posts[0].url, `v3/conversations/${encodeURIComponent('19:group-chat@thread.v2')}/activities?isTargetedActivity=true`);
  assert.equal(groupThread.posts[0].body.recipient.isTargeted, true);

  // Unconfirmed/failed replyChains delivery fails closed without falling back to main chat or counting as delivered.
  const count = () => messageStats.snapshot().bots.find(row => row.botAppId === BOT)?.cumulative.teams.sent ?? 0;
  for (const mode of ['http-500', 'empty-id', 'no-connector']) {
    const before = count();
    const f = fixture({
      id: randomUUID(),
      text: '/context',
      conversation: { id: 'a:owner-personal', tenantId: TENANT, conversationType: 'personal' },
      channelData: { tenant: { id: TENANT }, chat: { id: chatId }, replyChain: { id: rootId } },
    });
    if (mode === 'http-500') f.deps.connector.axiosInstance.post = async () => ({ status: 500, data: { id: 'ignored' } });
    if (mode === 'empty-id') f.deps.connector.axiosInstance.post = async () => ({ status: 201, data: {} });
    if (mode === 'no-connector') f.deps.connector = undefined;
    assert.equal(await handleTeamsCommand(f.activity, false, f.deps), true, mode);
    assert.deepEqual(f.personal, [], mode);
    assert.equal(count(), before, mode);
    // Retry succeeds once Connector recovers because the failed attempt was not marked delivered.
    f.deps.connector = {
      axiosInstance: {
        post: async (url, body, options) => {
          f.posts.push({ url, body, options });
          return { status: 201, data: { id: randomUUID() } };
        },
      },
    };
    assert.equal(await handleTeamsCommand(f.activity, false, f.deps), true, `${mode}-retry`);
    assert.equal(f.posts.length, 1, `${mode}-retry`);
    assert.equal(f.posts[0].url, `v3/conversations/${encodeURIComponent(chatId)}/replyChains/${encodeURIComponent(rootId)}`);
    assert.equal(count(), before + 1, `${mode}-retry`);
  }
});

test('targeted command replies deliver Adaptive Cards and follow-up actionCards privately', async () => {
  const card = {
    type: 'AdaptiveCard',
    version: '1.4',
    body: [{ type: 'TextBlock', text: 'Model: gemini-4-neon', wrap: true }],
  };
  const f = fixture({ text: '/model' });
  f.socket.emitWithAck = async (event, request) => {
    f.requests.push({ event, request });
    return { ok: true, text: 'Model: gemini-4-neon', markdown: true, card };
  };
  assert.equal(await handleTeamsCommand(f.activity, true, f.deps), true);
  assert.equal(f.posts.length, 1);
  assert.equal(f.posts[0].body.recipient.isTargeted, true);
  assert.deepEqual(f.posts[0].body.entities, [{ type: 'targetedMessageInfo', messageId: f.activity.id }]);
  assert.deepEqual(f.posts[0].body.attachments, [{
    contentType: 'application/vnd.microsoft.card.adaptive',
    content: card,
  }]);

  // Long output with follow-up actionCard delivers text chunks then one targeted card.
  const f2 = fixture({ text: '/btw explain' });
  f2.socket.emitWithAck = async (event, request) => {
    f2.requests.push({ event, request });
    return { ok: true, text: 'A'.repeat(4500), markdown: true, actionCard: card };
  };
  assert.equal(await handleTeamsCommand(f2.activity, true, f2.deps), true);
  assert.equal(f2.posts.length, 3);
  assert.equal(f2.posts[0].body.text.length, 4000);
  assert.equal(f2.posts[1].body.text.length, 500);
  assert.deepEqual(f2.posts[2].body.attachments, [{
    contentType: 'application/vnd.microsoft.card.adaptive',
    content: card,
  }]);
  assert.ok(f2.posts.every(p => p.body.recipient.isTargeted === true));
});

test('commandCard submits forward only authenticated owner actions and reject non-owner or invalid clicks', async (t) => {
  const observations = [];
  t.mock.method(log, 'info', (message, fields) => {
    if (message === '[command-card] action evaluated') observations.push(fields);
  });
  const payload = {
    action: 'commandCard',
    op: 'run',
    command: '/model gemini-4-neon',
    sourceCommandId: 'cmd-123',
  };
  for (const condition of ['channel-owner', 'group-owner', 'personal-owner', 'non-owner', 'missing-reply', 'oversized']) {
    const convOverrides = condition === 'group-owner'
      ? { conversation: { id: '19:group-chat@thread.v2', conversationType: 'groupChat', tenantId: TENANT } }
      : condition === 'personal-owner'
        ? { conversation: { id: 'a:personal-chat', conversationType: 'personal', tenantId: TENANT },
            channelData: { tenant: { id: TENANT } } }
        : {};
    const f = fixture({
      replyToId: condition === 'missing-reply' ? undefined : 'cmd-card-msg-1',
      value: condition === 'oversized' ? { ...payload, pad: 'x'.repeat(5_000) } : payload,
      ...convOverrides,
      ...(condition === 'non-owner' ? { from: { id: '29:other', aadObjectId: OTHER } } : {}),
    });
    const receipts = [];
    f.socket.emit = (event, data) => receipts.push([event, data]);
    await inboundCommand(f, { reload: async () => {}, getByBotAppId: () => f.deps.bot })();
    const allowed = condition === 'channel-owner' || condition === 'group-owner' || condition === 'personal-owner';
    assert.equal(receipts.length, allowed ? 1 : 0, condition);
    if (allowed) {
      assert.equal(receipts[0][0], 'ownerTargetedCardAction');
      assert.equal(receipts[0][1].activity.replyToId, 'cmd-card-msg-1');
    }
    assert.deepEqual([...f.posts, ...f.personal, ...f.requests, ...f.invokes], []);
    assert.equal(observations.at(-1).outcome, allowed ? 'forwarded' : 'rejected', condition);
  }
});

test('command replies forward Action.Compose suggestedActions on last chunk for targeted, personal, and replyChain routes', async () => {
  const suggestedActions = {
    to: [],
    actions: [
      { type: 'Action.Compose', title: '/compact', value: { type: 'Teams.chatMessage', data: { body: { contentType: 'html', content: '/compact' } } } },
    ],
  };

  // 1. Targeted channel multi-chunk reply attaches suggestedActions ONLY to the final chunk
  const channel = fixture({ text: '/context' });
  channel.socket.emitWithAck = async (event, request) => {
    channel.requests.push({ event, request });
    return { ok: true, text: 'X'.repeat(4500), markdown: true, suggestedActions };
  };
  assert.equal(await handleTeamsCommand(channel.activity, true, channel.deps), true);
  assert.equal(channel.posts.length, 2);
  assert.equal(channel.posts[0].body.suggestedActions, undefined);
  assert.deepEqual(channel.posts[1].body.suggestedActions, suggestedActions);

  // 2. Personal 1:1 main chat forwards suggestedActions via sendPersonal
  const personalMain = fixture({
    text: '/context',
    conversation: { id: 'a:owner-1on1', tenantId: TENANT, conversationType: 'personal' },
  });
  let personalSuggested;
  personalMain.deps.sendPersonal = async (text, markdown, sa) => {
    personalMain.personal.push({ text, markdown });
    personalSuggested = sa;
  };
  personalMain.socket.emitWithAck = async () => ({ ok: true, text: 'Context ok', markdown: true, suggestedActions });
  assert.equal(await handleTeamsCommand(personalMain.activity, false, personalMain.deps), true);
  assert.deepEqual(personalSuggested, suggestedActions);

  // 3. Personal 1:1 replyChain forwards suggestedActions in replyChains payload
  const personalThread = fixture({
    id: '1796707789846',
    text: '/context',
    conversation: { id: 'a:owner-1on1', tenantId: TENANT, conversationType: 'personal' },
    channelData: { tenant: { id: TENANT }, chat: { id: '19:owner@unq.gbl.spaces' }, replyChain: { id: '1796700000000' } },
  });
  personalThread.socket.emitWithAck = async () => ({ ok: true, text: 'Context ok', markdown: true, suggestedActions });
  assert.equal(await handleTeamsCommand(personalThread.activity, false, personalThread.deps), true);
  assert.deepEqual(personalThread.posts[0].body.suggestedActions, suggestedActions);

  // 4. Rejects >3 suggestedActions or non-Action.Compose actions
  for (const invalid of [
    { to: [], actions: Array.from({ length: 4 }, (_, i) => ({ type: 'Action.Compose', title: `c${i}` })) },
    { to: [], actions: [{ type: 'Action.Submit', title: 'bad' }] },
  ]) {
    const bad = fixture({ text: '/context' });
    bad.socket.emitWithAck = async () => ({ ok: true, text: 'Context ok', suggestedActions: invalid });
    assert.equal(await handleTeamsCommand(bad.activity, true, bad.deps), true);
    assert.match(bad.posts[0].body.text, /Command result unavailable/);
    assert.equal(bad.posts[0].body.suggestedActions, undefined);
  }
});
