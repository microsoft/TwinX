// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { test } from 'node:test';
import { Orchestrator } from '../dist/agent/orchestrator.js';
import { maybeAckInboundPeerMessage, TokenBucket } from '../dist/agent/reaction-ack.js';

const BOT_A = '11111111-1111-4111-8111-111111111111';
const BOT_B = '22222222-2222-4222-8222-222222222222';
const OWNER = '33333333-3333-4333-8333-333333333333';

function peerMessage(overrides = {}) {
  return {
    type: 'peerMessage',
    messageId: 'peer-msg-1',
    contextId: 'peer-ctx-1',
    conversationId: '19:approved@thread.v2',
    senderBotId: BOT_A,
    targetBotId: BOT_B,
    text: 'Please review the draft.',
    message: { messageId: 'peer-msg-1', contextId: 'peer-ctx-1', role: 'ROLE_USER', parts: [] },
    ...overrides,
  };
}

test('maybeAckInboundPeerMessage: reacts with exact teamsMessageId, respects mode/rate-limit, skips invalid/missing IDs, and isolates errors', async () => {
  const calls = [];
  await maybeAckInboundPeerMessage({
    target: {
      conversationId: '19:group@thread.v2',
      teamsMessageId: '1798039197508',
      serviceUrl: '',
      tenantId: 'tenant-1',
      isChannel: false,
    },
    config: { mode: 'chat', emoji: '1f440_eyes' },
    limiter: new TokenBucket(2, 2, 0),
    now: () => 0,
    send: async (instr) => { calls.push(instr); return {}; },
  });
  assert.deepEqual(calls, [{
    conversationId: '19:group@thread.v2',
    serviceUrl: '',
    tenantId: 'tenant-1',
    conversationName: undefined,
    activityId: '1798039197508',
    reactionType: '1f440_eyes',
    op: 'add',
  }]);

  // Mode gating: chat-only skips channels; off skips all.
  const skipped = [];
  await maybeAckInboundPeerMessage({
    target: { conversationId: '19:chan@thread.tacv2;messageid=1', teamsMessageId: '1798039197509', isChannel: true },
    config: { mode: 'chat', emoji: 'like' },
    limiter: new TokenBucket(2, 2, 0),
    send: async (instr) => { skipped.push(instr); },
  });
  await maybeAckInboundPeerMessage({
    target: { conversationId: '19:group@thread.v2', teamsMessageId: '1798039197509', isChannel: false },
    config: { mode: 'off', emoji: 'like' },
    limiter: new TokenBucket(2, 2, 0),
    send: async (instr) => { skipped.push(instr); },
  });
  // Missing, malformed, or synthetic f:... teamsMessageId is silently skipped.
  for (const badId of [undefined, '', 'has space', 'f:1798039197509', 'x'.repeat(513)]) {
    await maybeAckInboundPeerMessage({
      target: { conversationId: '19:group@thread.v2', teamsMessageId: badId, isChannel: false },
      config: { mode: 'always', emoji: 'like' },
      limiter: new TokenBucket(2, 2, 0),
      send: async (instr) => { skipped.push(instr); },
    });
  }
  assert.equal(skipped.length, 0);

  // Thrown send errors are swallowed without rejecting.
  await assert.doesNotReject(() => maybeAckInboundPeerMessage({
    target: { conversationId: '19:group@thread.v2', teamsMessageId: '1798039197510', isChannel: false },
    config: { mode: 'always', emoji: 'like' },
    limiter: new TokenBucket(2, 2, 0),
    send: async () => { throw new Error('connector down'); },
  }));
});

test('handlePeerMessage triggers reactionAck with exact teamsMessageId, skips absent/duplicate/suppressed, and isolates failures', async () => {
  const reactions = [];
  const admitted = [];
  const storedEvents = new Map();
  let failReaction = false;
  const orchestrator = new Orchestrator({
    botAppId: BOT_B,
    ownerAadId: OWNER,
    tenantId: 'tenant',
    twinPeerNetworkEnabled: true,
    reactionAckMode: 'always',
    reactionAckEmoji: 'like',
    reactionSender: async (instr) => {
      reactions.push(instr);
      if (failReaction) throw new Error('relay offline');
      return {};
    },
    schedules: {},
    conversations: {
      get: () => ({
        id: '19:approved@thread.v2',
        kind: 'groupChat',
        serviceUrl: 'https://smba.trafficmanager.net/amer/',
        tenantId: 'tenant',
        displayName: 'Group Chat',
      }),
    },
    events: { get: (id) => storedEvents.get(id) },
  });
  orchestrator.handle = async (event) => {
    admitted.push(event);
    return true;
  };

  // 1. Valid teamsMessageId triggers reactionAck targeting teamsMessageId (not Peer messageId).
  const msg1 = peerMessage({ messageId: 'peer-msg-rx-1', teamsMessageId: '1798039197508' });
  await orchestrator.handlePeerMessage(msg1);
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(admitted.length, 1);
  assert.equal(reactions.length, 1);
  assert.equal(reactions[0].conversationId, '19:approved@thread.v2');
  assert.equal(reactions[0].activityId, '1798039197508');
  assert.equal(reactions[0].reactionType, 'like');

  // 2. Duplicate redelivery does not react a second time.
  storedEvents.set(msg1.messageId, { id: msg1.messageId, rawJson: JSON.stringify({ peer: msg1 }) });
  await orchestrator.handlePeerMessage(msg1);
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(reactions.length, 1);

  // 3. Missing teamsMessageId skips reaction without blocking Peer message admission.
  await orchestrator.handlePeerMessage(peerMessage({ messageId: 'peer-msg-rx-2' }));
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(admitted.length, 2);
  assert.equal(reactions.length, 1);

  // 4. Reaction sender failure does not break Peer message admission.
  failReaction = true;
  await orchestrator.handlePeerMessage(peerMessage({ messageId: 'peer-msg-rx-3', teamsMessageId: '1798039197509' }));
  await new Promise((resolve) => setImmediate(resolve));
  assert.equal(admitted.length, 3);
  assert.equal(reactions.length, 2);
  assert.equal(reactions[1].activityId, '1798039197509');
});
