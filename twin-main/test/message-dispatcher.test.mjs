// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import {
  ConversationMessageDispatcher,
  classifyLlmMessage,
} from '../dist/agent/message-dispatcher.js';
import { canGuardedSteer } from '../dist/agent/guarded-steering.js';

const item = (id, classification = 'normal', overrides = {}) => ({
  text: id,
  eventId: id,
  meta: { id },
  admission: { mode: 'sequential', classification, steeringProfile: 'open' },
  ...overrides,
});

const CHANNEL_THREAD = '19:abc123@thread.tacv2;messageid=1111';

test('externalBusy Guarded admission checks the incoming Owner without creating a synthetic opener', () => {
  const immediate = [], reasons = [], opened = [];
  const dispatcher = new ConversationMessageDispatcher(CHANNEL_THREAD, {
    openTurn(message) { opened.push(message.eventId); },
    sendImmediate(message, generation) {
      assert.equal(generation, undefined, 'externalBusy steering has no dispatcher turn generation');
      immediate.push(message.eventId);
    },
  }, {
    canGuardedSteer: (opener, incoming) => {
      assert.equal(opener, undefined);
      return canGuardedSteer({
        ownerAadId: 'owner', opener: opener?.meta ?? {}, incoming: incoming.meta,
      });
    },
  });
  dispatcher.log.info = (message, fields) => {
    if (message === '[msg-flow] queue enqueue') reasons.push(fields.reason);
  };
  dispatcher.setExternalBusy(true);
  assert.equal(dispatcher.isActive(), false);
  assert.equal(dispatcher.currentItem(), undefined);
  for (const [source, aadId, expected] of [
    ['teams', 'OWNER', 'immediate'],
    ['web-ui', 'owner', 'immediate'],
    ['teams', 'other', 'queued'],
    ['bot', 'owner', 'queued'],
  ]) assert.equal(dispatcher.admit(item(`${source}-${aadId}`, 'normal', {
    meta: { source, aadId },
    admission: { mode: 'steering', classification: 'normal', steeringProfile: 'guarded' },
  })), expected);
  assert.deepEqual(immediate, ['teams-OWNER', 'web-ui-owner']);
  assert.equal(dispatcher.isActive(), false);
  assert.equal(dispatcher.currentItem(), undefined);
  assert.deepEqual(opened, []);
  assert.deepEqual(reasons, ['guarded-participant', 'guarded-participant']);
  dispatcher.setExternalBusy(false);
  assert.deepEqual(opened, ['teams-other']);
});

test('queue diagnostics report the rejecting gate from one policy evaluation', () => {
  const reasons = [];
  let blocked, evaluations = 0;
  const dispatcher = new ConversationMessageDispatcher(CHANNEL_THREAD, {
    openTurn() {}, sendImmediate() {},
  }, {
    steeringBlockReason: () => { evaluations++; return blocked; },
    canGuardedSteer: () => false,
  });
  dispatcher.log.info = (message, fields) => {
    if (message === '[msg-flow] queue enqueue') reasons.push(fields.reason);
  };
  dispatcher.admit(item('opener'));
  const steer = (id, overrides = {}) => item(id, 'normal', {
    admission: { mode: 'steering', classification: 'normal', steeringProfile: 'open', ...overrides },
  });
  dispatcher.admit(steer('starting'));
  assert.equal(evaluations, 1);
  blocked = 'terminal-event-pending';
  dispatcher.admit(steer('terminal'));
  assert.equal(evaluations, 2);
  blocked = 'turn-sharing-policy';
  dispatcher.admit(steer('sharing'));
  dispatcher.admit(steer('guarded', { steeringProfile: 'guarded' }));
  blocked = undefined;
  dispatcher.admit(steer('participant', { steeringProfile: 'guarded' }));
  dispatcher.admit(steer('deferred', { classification: 'deferred' }));
  dispatcher.admit(steer('sequential', { mode: 'sequential' }));
  dispatcher.beginFinalization();
  dispatcher.admit(steer('finishing'));
  assert.deepEqual(reasons, [
    'session-starting', 'terminal-event-pending', 'turn-sharing-policy', 'turn-sharing-policy',
    'guarded-participant', 'deferred-never-steers', 'sequential-mode', 'boundary-finalizing',
  ]);
});

test('sequential dispatcher opens one FIFO item per completed turn', () => {
  const opened = [];
  const completed = [];
  const dispatcher = new ConversationMessageDispatcher('conv-sequential', {
    openTurn(message, generation) {
      opened.push({ id: message.eventId, generation });
    },
    onTurnComplete(ids) {
      completed.push(ids);
    },
  });

  assert.equal(dispatcher.admit(item('A')), 'opened');
  assert.equal(dispatcher.admit(item('B')), 'queued');
  assert.equal(dispatcher.admit(item('C', 'deferred')), 'queued');
  assert.deepEqual(opened.map((entry) => entry.id), ['A']);
  assert.equal(dispatcher.queueDepth(), 2);

  const first = dispatcher.beginFinalization();
  assert.equal(first.opener.eventId, 'A');
  assert.deepEqual(first.consumedEventIds, ['A']);
  assert.equal(dispatcher.completeFinalization(first.generation), true);
  assert.deepEqual(opened.map((entry) => entry.id), ['A', 'B']);

  const second = dispatcher.beginFinalization();
  dispatcher.completeFinalization(second.generation);
  const third = dispatcher.beginFinalization();
  dispatcher.completeFinalization(third.generation);

  assert.deepEqual(opened.map((entry) => entry.id), ['A', 'B', 'C']);
  assert.deepEqual(completed, [['A'], ['B'], ['C']]);
  assert.equal(dispatcher.isActive(), false);
  assert.equal(dispatcher.queueDepth(), 0);
});

test('dispatcher marks finalization before local work and queues new arrivals', () => {
  const opened = [];
  const dispatcher = new ConversationMessageDispatcher('conv-finalizing', {
    openTurn(message) {
      opened.push(message.eventId);
    },
  });
  dispatcher.admit(item('A'));
  const active = dispatcher.beginFinalization();
  assert.equal(dispatcher.isFinishing(), true);
  assert.equal(dispatcher.admit(item('B')), 'queued');
  assert.deepEqual(opened, ['A']);
  dispatcher.completeFinalization(active.generation);
  assert.deepEqual(opened, ['A', 'B']);
});

test('dispatcher clearQueued preserves the active turn and FIFO ids', () => {
  const dispatcher = new ConversationMessageDispatcher('conv-clear', {
    openTurn() {},
  });
  dispatcher.admit(item('A'));
  dispatcher.admit(item('B'));
  dispatcher.admit(item('C'));
  assert.deepEqual(dispatcher.clearQueued(), ['B', 'C']);
  assert.equal(dispatcher.isActive(), true);
  assert.equal(dispatcher.queueDepth(), 0);
});

test('LLM ingress classification keeps user sources normal and synthetic sources deferred', () => {
  assert.equal(classifyLlmMessage('teams'), 'normal');
  assert.equal(classifyLlmMessage('web-ui'), 'normal');
  assert.equal(classifyLlmMessage('test-chat'), 'normal');
  assert.equal(classifyLlmMessage('schedule'), 'deferred');
  assert.equal(classifyLlmMessage('subagent'), 'deferred');
  assert.equal(classifyLlmMessage('unknown-future-source'), 'deferred');
});

test('guarded steering identity uses owner AAD, requester AAD, then exact MRI fallback', () => {
  const base = {
    conversationId: CHANNEL_THREAD,
    ownerAadId: 'AAAAAAAA-BBBB-CCCC-DDDD-EEEEEEEEEEEE',
    opener: { source: 'teams', aadId: 'requester-aad', mri: '29:requester' },
  };

  assert.equal(canGuardedSteer({
    ...base,
    incoming: { source: 'teams', aadId: 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee', mri: '29:owner' },
  }), true, 'configured owner comparison is case-insensitive');
  assert.equal(canGuardedSteer({
    ...base,
    incoming: { source: 'teams', aadId: 'REQUESTER-AAD', mri: '29:different' },
  }), true, 'requester AAD comparison is case-insensitive');
  assert.equal(canGuardedSteer({
    ...base,
    incoming: { source: 'teams', aadId: 'different-aad', mri: '29:requester' },
  }), false, 'unequal non-null AAD IDs never fall back to MRI');
  assert.equal(canGuardedSteer({
    ...base,
    opener: { source: 'teams', mri: '29:requester' },
    incoming: { source: 'teams', mri: '29:requester' },
  }), true, 'exact MRI is used when requester AAD comparison is unavailable');
  assert.equal(canGuardedSteer({
    ...base,
    opener: { source: 'teams', mri: '29:requester' },
    incoming: { source: 'teams', mri: '29:REQUESTER' },
  }), false, 'MRI fallback is exact and case-sensitive');
  assert.equal(canGuardedSteer({
    ...base,
    opener: { source: 'teams', name: 'Same Name' },
    incoming: { source: 'teams', name: 'Same Name' },
  }), false, 'display names and two missing IDs never authorize');
  assert.equal(canGuardedSteer({
    ...base,
    incoming: { source: 'teams', aadId: 'requester-aad', mri: '29:requester' },
  }), true, 'guarded steering is decided by identity, not conversation type');
  assert.equal(canGuardedSteer({
    ...base,
    incoming: { source: 'web-ui', aadId: 'requester-aad', mri: '29:requester' },
  }), true, 'the same AAD identity may steer from Teams or Web UI');
  assert.equal(canGuardedSteer({
    ...base,
    incoming: { source: 'web-ui', aadId: 'different-aad', mri: '29:requester' },
  }), false, 'Web UI cannot bypass a mismatched AAD identity');
  assert.equal(canGuardedSteer({
    ...base,
    incoming: { source: 'web-ui', mri: '29:requester' },
  }), false, 'MRI fallback does not authorize Web UI without AAD identity');
});

test('guarded dispatcher keeps unauthorized messages FIFO while Open steering remains unchanged', () => {
  const opened = [];
  const immediate = [];
  const policy = {
    canGuardedSteer(opener, incoming) {
      return canGuardedSteer({
        ownerAadId: 'owner-aad',
        opener: opener.meta,
        incoming: incoming.meta,
      });
    },
  };
  const dispatcher = new ConversationMessageDispatcher(CHANNEL_THREAD, {
    openTurn(message) {
      opened.push(message.eventId);
    },
    sendImmediate(message) {
      immediate.push(message.eventId);
    },
  }, policy);

  const opener = item('A', 'normal', {
    meta: { source: 'teams', aadId: 'requester-aad', mri: '29:requester' },
    admission: { mode: 'steering', classification: 'normal', steeringProfile: 'guarded' },
  });
  assert.equal(dispatcher.admit(opener), 'opened');
  dispatcher.markOpenerReady(dispatcher.currentGeneration());

  assert.equal(dispatcher.admit(item('B', 'normal', {
    meta: { source: 'teams', aadId: 'other-aad', mri: '29:other' },
    admission: { mode: 'steering', classification: 'normal', steeringProfile: 'guarded' },
  })), 'queued');
  assert.equal(dispatcher.admit(item('C', 'normal', {
    meta: { source: 'teams', aadId: 'REQUESTER-AAD', mri: '29:different' },
    admission: { mode: 'steering', classification: 'normal', steeringProfile: 'guarded' },
  })), 'immediate');
  assert.equal(dispatcher.admit(item('D', 'normal', {
    meta: { source: 'web-ui' },
    admission: { mode: 'steering', classification: 'normal', steeringProfile: 'open' },
  })), 'immediate');
  assert.deepEqual(immediate, ['C', 'D']);

  const active = dispatcher.beginFinalization();
  dispatcher.completeFinalization(active.generation);
  assert.deepEqual(opened, ['A', 'B'], 'unauthorized guarded message opens the next FIFO turn');
});

test('queued guarded candidate extraction removes only authorized guarded items in FIFO order', () => {
  const opened = [];
  const immediate = [];
  const dispatcher = new ConversationMessageDispatcher(CHANNEL_THREAD, {
    openTurn(message) {
      opened.push(message.eventId);
    },
    sendImmediate(message) {
      immediate.push(message.eventId);
    },
  }, {
    canGuardedSteer(opener, incoming) {
      return opener.meta.aadId.toLowerCase() === incoming.meta.aadId?.toLowerCase();
    },
  });
  const guarded = (id, aadId) => item(id, 'normal', {
    meta: { source: 'teams', aadId },
    admission: { mode: 'steering', classification: 'normal', steeringProfile: 'guarded' },
  });

  dispatcher.admit(guarded('A', 'requester-aad'));
  dispatcher.admit(item('B'));
  dispatcher.admit(guarded('C', 'REQUESTER-AAD'));
  dispatcher.admit(item('D', 'normal', {
    admission: { mode: 'steering', classification: 'normal', steeringProfile: 'open' },
  }));
  dispatcher.admit(guarded('E', 'other-aad'));
  dispatcher.admit(guarded('F', 'requester-aad'));

  assert.deepEqual(
    dispatcher.takeQueuedGuardedCandidates().map((candidate) => candidate.eventId),
    ['C', 'F'],
  );
  assert.equal(dispatcher.queueDepth(), 3);

  dispatcher.markOpenerReady(dispatcher.currentGeneration());
  assert.deepEqual(immediate, ['D'], 'Open steering remains in the ordinary startup flush');
  const active = dispatcher.beginFinalization();
  dispatcher.completeFinalization(active.generation);
  assert.deepEqual(opened, ['A', 'B'], 'sequential and unauthorized guarded entries keep FIFO order');
});
