// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { Activity } from '@microsoft/agents-activity';
import { TurnContext } from '@microsoft/agents-hosting';
import { BotMessageStats, messageStats } from '../dist/shared/message-stats.js';
import { buildTeamsLayer } from '../dist/relay/teams.js';
import { formatLogFields, log } from '../dist/shared/log.js';

const HOUR = 3_600_000;
const START = Date.parse('2026-10-20T10:45:00Z');
const ZERO = { teams: { sent: 0, received: 0 }, peer: { sent: 0, received: 0 } };

test('UTC hourly windows and cumulative counts increment independently per bot/transport without message IDs', () => {
  let now = START;
  const stats = new BotMessageStats(() => now);
  assert.deepEqual(stats.snapshot().bots, []);
  stats.record('a', 'teams', 'sent');
  stats.record('a', 'peer', 'sent');
  stats.record('a', 'peer', 'received');
  stats.record('b', 'teams', 'sent');
  now = Date.parse('2026-10-20T10:59:59.999Z');
  stats.record('a', 'teams', 'received');
  now++;
  stats.record('a', 'teams', 'sent');
  stats.record('a', 'teams', 'sent');
  const snapshot = stats.snapshot();
  assert.equal(snapshot.startedAt, '2026-10-20T10:45:00.000Z');
  assert.equal(snapshot.currentHour.start, '2026-10-20T11:00:00.000Z');
  assert.equal(snapshot.currentHour.end, '2026-10-20T12:00:00.000Z');
  const a = snapshot.bots[0];
  assert.equal(a.botAppId, 'a');
  assert.deepEqual(a.cumulative, { teams: { sent: 3, received: 1 }, peer: { sent: 1, received: 1 } });
  assert.deepEqual(a.currentHour, { ...ZERO, teams: { sent: 2, received: 0 } });
  assert.equal(a.hourly.length, 2);
  assert.equal(a.hourly[0].end, a.hourly[1].start);
  assert.deepEqual(snapshot.bots[1].currentHour, ZERO);
  a.cumulative.teams.sent = 999;
  a.hourly[0].peer.sent = 999;
  assert.equal(stats.snapshot().bots[0].cumulative.teams.sent, 3);
  assert.equal(stats.snapshot().bots[0].hourly[0].peer.sent, 1);
  assert.deepEqual(new BotMessageStats(() => now).snapshot().bots, [], 'new process state starts empty');
});

test('hourly logging emits one compact line per active bot/window, never quiet bots or duplicate flushes', t => {
  let now = START;
  const stats = new BotMessageStats(() => now);
  const logs = [];
  t.mock.method(log, 'info', (message, fields) => logs.push({ message, fields }));
  stats.record('a', 'teams', 'sent');
  stats.record('a', 'teams', 'received');
  stats.record('b', 'peer', 'sent');
  stats.logCompletedHours();
  assert.equal(logs.length, 0);
  now = Date.parse('2026-10-20T11:05:00Z');
  stats.record('a', 'peer', 'received');
  stats.logCompletedHours();
  stats.logCompletedHours();
  assert.equal(logs.length, 2);
  assert.deepEqual(logs[0].fields, {
    event: 'relay.messages.hourly', botAppId: 'a', hourStart: '2026-10-20T10:00:00.000Z',
    teamsSent: 1, teamsReceived: 1, peerSent: 0, peerReceived: 0,
  });
  now += 3 * HOUR;
  stats.logCompletedHours();
  assert.equal(logs.length, 3, 'late timer flushes populated hours only');
  assert.equal(logs[2].fields.botAppId, 'a');
  assert.equal(logs[2].fields.hourStart, '2026-10-20T11:00:00.000Z');
  assert.doesNotMatch(JSON.stringify(logs), /messageKey|cumulative/);
});

test('timer aligns to the next wall-clock hour, starts once and stops cleanly', t => {
  t.mock.timers.enable({ apis: ['setTimeout', 'Date'], now: START });
  const stats = new BotMessageStats();
  const logs = [];
  t.mock.method(log, 'info', (_message, fields) => logs.push(fields));
  t.after(() => stats.stop());
  stats.record('a', 'peer', 'sent');
  stats.start();
  stats.start();
  t.mock.timers.tick(15 * 60_000 - 1);
  assert.equal(logs.length, 0);
  t.mock.timers.tick(1);
  assert.equal(logs.length, 1);
  stats.record('a', 'teams', 'received');
  t.mock.timers.tick(HOUR);
  assert.equal(logs.length, 2);
  stats.stop();
  stats.record('a', 'teams', 'sent');
  t.mock.timers.tick(HOUR);
  assert.equal(logs.length, 2);
});

const tenant = 'aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa';
const bot = '99999999-9999-4999-8999-999999999999';
const totals = id => messageStats.snapshot().bots.find(row => row.botAppId === id)?.cumulative ?? structuredClone(ZERO);
function context(adapter, type, id, send) {
  const turn = new TurnContext(adapter, Activity.fromObject({
    type, id, channelId: 'msteams',
    serviceUrl: 'https://smba.trafficmanager.net/amer/',
    conversation: { id: '19:stats-test@thread.v2' },
    recipient: { id: `28:${bot}` }, from: { id: '29:test-user' },
  }));
  turn.turnState.set(adapter.ConnectorClientKey, { sendToConversation: send, replyToActivity: send });
  return turn;
}

test('real adapter middleware counts message traffic, not typing/update/delete or failed/empty sends', async t => {
  const adapter = buildTeamsLayer([{ botAppId: bot }], tenant).adapters.get(bot);
  const before = totals(bot);
  const received = [];
  t.mock.method(log, 'info', (message, fields) => {
    if (message === '[inbound] message received') received.push(fields);
  });
  let nextId = 0;
  const turn = context(adapter, 'message', 'inbound-1', async () => ({ id: `out-${++nextId}` }));
  const senderOid = '11111111-1111-4111-8111-111111111111';
  turn.activity.from.aadObjectId = senderOid;
  await adapter.runMiddleware(turn, async ctx => {
    await ctx.sendActivity('ordinary reply');
    await ctx.sendActivity({ type: 'typing' });
  });
  await adapter.runMiddleware(context(adapter, 'message', 'inbound-1', async () => ({ id: '' })), async ctx => {
    await ctx.sendActivity('empty response is not success');
  });
  t.mock.method(log, 'error', () => {});
  await adapter.runMiddleware(context(adapter, 'event', 'proactive', async () => { throw new Error('send failed'); }),
    async ctx => { await ctx.sendActivity('failed response'); });
  for (const type of ['typing', 'messageUpdate', 'messageDelete']) {
    await adapter.runMiddleware(context(adapter, type, `activity-${type}`, async () => ({ id: '' })), async () => {});
  }
  const after = totals(bot);
  assert.equal(after.teams.received - before.teams.received, 2);
  assert.equal(after.teams.sent - before.teams.sent, 1);
  assert.deepEqual(after.peer, before.peer);
  const rebuilt = buildTeamsLayer([{ botAppId: bot }], tenant).adapters.get(bot);
  await rebuilt.runMiddleware(context(rebuilt, 'event', 'new-adapter', async () => ({ id: 'new-adapter-send' })),
    async ctx => { await ctx.sendActivity('proactive message'); });
  assert.equal(totals(bot).teams.sent - before.teams.sent, 2, 'registry rebuild does not reset counters');
  assert.deepEqual(received, [
    {
      botAppId: bot, activityId: 'inbound-1',
      conversationId: '19:stats-test@thread.v2',
    },
    {
      botAppId: bot, activityId: 'inbound-1',
      conversationId: '19:stats-test@thread.v2',
    },
  ], 'inbound message log omits senderOid');
});

test('stdout logger masks user OIDs, bot IDs, chat/conversation IDs, and message IDs to 8 chars + *** while stripping email/upn', t => {
  const lines = [];
  t.mock.method(console, 'log', value => lines.push(String(value)));
  log.info('[inbound] message received', {
    botAppId: '99999999-9999-4999-8999-999999999999',
    activityId: '1000000000001',
    conversationId: 'a:example-chat-id',
    senderOid: '11111111-1111-4111-8111-111111111111',
    ownerOid: '11111111',
    sessionOid: '22222222-2222-4222-8222-222222222222',
    callerOid: '33333333-3333-4333-8333-333333333333',
    by: '11111111',
    upn: 'user@example.test',
    email: 'user@example.test',
    hasOid: true,
    convType: 'personal',
    activityType: 'message',
  });
  assert.equal(lines.length, 1);
  assert.match(
    lines[0],
    /INFO \[inbound\] message received botAppId=99999999\*\*\* activityId=10000000\*\*\* conversationId=a:exampl\*\*\* senderOid=11111111\*\*\* ownerOid=11111111\*\*\* sessionOid=22222222\*\*\* callerOid=33333333\*\*\* by=11111111\*\*\* hasOid=true convType=personal activityType=message$/,
  );
  for (const secret of [
    '99999999-9999', '1000000000001', 'example-chat-id', '11111111-1111', '22222222-2222', '33333333-3333',
    'user@example.test', 'upn=', 'email=',
  ]) {
    assert.doesNotMatch(lines[0], new RegExp(secret, 'i'));
  }
  assert.equal(
    formatLogFields({
      event: 'relay.messages.hourly',
      botAppId: '99999999-9999-4999-8999-999999999999',
      bot: '99999999',
      targetBotIds: ['88888888-8888-4888-8888-888888888888'],
      acceptedTargetBotIds: ['88888888-8888-4888-8888-888888888888'],
      conv: '19:example-chat@thread.v2',
      chatId: '19:example-chat@thread.v2',
      channelId: '19:example-channel@thread.tacv2',
      scopeId: '19:example-channel@thread.tacv2',
      teamsMessageId: '1000000000002',
      peerMessageId: 'peer-msg-001',
      clientMessageId: 'client-msg-001',
      replyTo: 'peer-msg-000',
      msg: '100000000000…',
      channel: 'stable',
      hourStart: '2026-10-20T06:00:00.000Z',
      teamsSent: 2,
      teamsReceived: 3,
      peerSent: 0,
      peerReceived: 0,
    }),
    'event=relay.messages.hourly botAppId=99999999*** bot=99999999*** targetBotIds=["88888888***"] acceptedTargetBotIds=["88888888***"] conv=19:examp*** chatId=19:examp*** channelId=19:examp*** scopeId=19:examp*** teamsMessageId=10000000*** peerMessageId=peer-msg*** clientMessageId=client-m*** replyTo=peer-msg*** msg=10000000*** channel=stable hourStart=2026-10-20T06:00:00.000Z teamsSent=2 teamsReceived=3 peerSent=0 peerReceived=0',
  );
});
