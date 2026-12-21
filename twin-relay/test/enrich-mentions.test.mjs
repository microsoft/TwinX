// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { test } from 'node:test';
import { enrichInboundActivity } from '../dist/relay/enrich.js';
import { log } from '../dist/shared/log.js';

const botId = '28:aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa';
const peerId = '28:bbbbbbbb-bbbb-4bbb-8bbb-bbbbbbbbbbbb';
const humanOid = '11111111-1111-4111-8111-111111111111';
const otherOid = '22222222-2222-4222-8222-222222222222';
const convId = '19:mention-test@thread.v2';
const mention = (id, name, aadObjectId) => ({
  type: 'mention', text: `<at>${name}</at>`,
  mentioned: { id, name, ...(aadObjectId ? { aadObjectId } : {}) },
});
const message = entities => ({
  type: 'message', conversation: { id: convId },
  recipient: { id: botId }, from: { id: '29:sender' },
  text: entities.map(e => e.text ?? '').join(' '), entities,
});

test('self and peer bot mentions remain unchanged and never issue member GETs', async () => {
  const calls = [];
  const activity = message([mention(botId, 'This bot'), mention(peerId, 'Peer bot'), mention(botId, 'This bot')]);
  const original = structuredClone(activity);
  const result = await enrichInboundActivity(activity, {
    getConversationMember: async (...args) => { calls.push(args); return { aadObjectId: humanOid }; },
  }, {});
  assert.deepEqual(calls, []);
  assert.deepEqual(activity, original);
  assert.deepEqual(result, {});
});

test('mixed mentions retain human enrichment, deduplication and already-resolved identities', async () => {
  const bot = mention(botId, 'This bot');
  const peer = mention(peerId, 'Peer bot');
  const first = mention('29:person', 'Person');
  const duplicate = mention('29:person', 'Person');
  const orgId = mention(`8:orgid:${otherOid}`, 'Other person');
  const resolved = mention('29:known', 'Known person', otherOid);
  const entities = [bot, first, peer, duplicate, orgId, resolved];
  const activity = message(entities);
  const original = structuredClone(activity);
  const calls = [];
  await enrichInboundActivity(activity, {
    getConversationMember: async (id, conversationId) => {
      calls.push([id, conversationId]);
      return { aadObjectId: id === '29:person' ? humanOid : otherOid };
    },
  }, {});
  assert.deepEqual(calls, [['29:person', convId], [`8:orgid:${otherOid}`, convId]]);
  assert.equal(first.mentioned.aadObjectId, humanOid);
  assert.equal(duplicate.mentioned.aadObjectId, humanOid);
  assert.equal(orgId.mentioned.aadObjectId, otherOid);
  assert.deepEqual(bot, original.entities[0]);
  assert.deepEqual(peer, original.entities[2]);
  assert.deepEqual(resolved, original.entities[5]);
  assert.equal(activity.entities, entities);
  assert.equal(activity.text, original.text);
  assert.deepEqual(activity.from, original.from);
});

test('a failed human lookup still logs and does not prevent later human enrichment', async t => {
  const warnings = [];
  t.mock.method(log, 'warn', (message, fields) => warnings.push({ message, fields }));
  const bot = mention(botId, 'This bot');
  const missing = mention('29:missing', 'Unavailable person');
  const valid = mention('29:valid', 'Available person');
  const activity = message([bot, missing, valid]);
  const calls = [];
  const result = await enrichInboundActivity(activity, {
    getConversationMember: async (id, conversationId) => {
      calls.push([id, conversationId]);
      if (id === '29:missing') throw new Error('Controlled member lookup failure');
      return { aadObjectId: humanOid };
    },
  }, {});
  assert.deepEqual(calls, [['29:missing', convId], ['29:valid', convId]]);
  assert.equal(bot.mentioned.aadObjectId, undefined);
  assert.equal(missing.mentioned.aadObjectId, undefined);
  assert.equal(valid.mentioned.aadObjectId, humanOid);
  assert.deepEqual(result, {});
  assert.equal(warnings.length, 1);
  assert.equal(warnings[0].message, '[enrich] getConversationMember failed');
});
