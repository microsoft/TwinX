// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { test } from 'node:test';
import { ConversationWorker } from '../dist/agent/worker.js';
import { MessageReviewer } from '../dist/agent/message-review.js';
import { ReviewFault, publicReviewFailureText, reviewPublicFailure } from '../dist/agent/review-errors.js';

test('review source guard throws use ReviewFault so public failures keep specific codes and unknown errors still fall back safely', async () => {
  const effective = { content: 'EFFECTIVE_SYSTEM_SENTINEL',
    contentBlocks: [{ content: 'EFFECTIVE_SYSTEM_SENTINEL', isStatic: true }] };
  const makeReviewWorker = ({ readPrefix, forkResult } = {}) => {
    const worker = Object.create(ConversationWorker.prototype);
    worker.opts = {};
    worker.dispatcher = { currentGeneration: () => undefined };
    worker.session = { sessionId: 'business',
      rpc: { eventLog: { async read() {
        if (readPrefix) return readPrefix(worker);
        return { events: [{ type: 'system.message', id: 'system-prefix', data: { role: 'system', ...effective } }] };
      } } } };
    worker.sourceConfig = { systemMessage: { mode: 'append', content: 'SOURCE_SYSTEM_SENTINEL' }, tools: [] };
    worker.sourceClient = {
      rpc: { sessions: { async fork() { return forkResult ? forkResult() : { sessionId: 'owned-review' }; } } },
      async getAuthStatus() { return { isAuthenticated: true, host: 'github.com', login: 'synthetic-owner' }; },
      async deleteSession() {},
    };
    return worker;
  };
  const expectReviewFault = async (promise, expectedCode, stage) => {
    let caught;
    try { await promise; } catch (error) { caught = error; }
    assert.ok(caught instanceof ReviewFault, `expected ReviewFault(${expectedCode}), got ${caught}`);
    assert.equal(caught.code, expectedCode);
    const pub = reviewPublicFailure(caught, { stage, model: 'synthetic-model' });
    assert.equal(pub.code, expectedCode);
    assert.match(publicReviewFailureText(pub), new RegExp(`Error code: ${expectedCode}`));
  };

  // 1. Pre-read / fork / deleteFork guards throw typed ReviewFaults.
  const replaced = makeReviewWorker();
  const replacedSource = replaced.reviewSource();
  await expectReviewFault(replacedSource.fork(() => false), 'REVIEW_SOURCE_SESSION_CHANGED', 'source_fork');
  await expectReviewFault(replacedSource.deleteFork('business'), 'REVIEW_FORK_NOT_OWNED', 'review_validation');
  await expectReviewFault(replacedSource.deleteFork('unowned-fork'), 'REVIEW_FORK_NOT_OWNED', 'review_validation');
  replaced.session = { sessionId: 'successor-business' };
  await expectReviewFault(replacedSource.systemMessage(), 'REVIEW_SOURCE_SESSION_CHANGED', 'source_prefix');
  await expectReviewFault(replacedSource.fork(), 'REVIEW_SOURCE_SESSION_CHANGED', 'source_fork');

  // 2. Mid-read session replacement during eventLog.read() throws ReviewFault('REVIEW_SOURCE_SESSION_CHANGED').
  const midRead = makeReviewWorker({
    readPrefix: w => {
      w.session = { sessionId: 'successor-business' };
      return { events: [{ type: 'system.message', id: 'system-prefix', data: { role: 'system', ...effective } }] };
    },
  });
  await expectReviewFault(midRead.reviewSource().systemMessage(), 'REVIEW_SOURCE_SESSION_CHANGED', 'source_prefix_verify');

  // 3. Aliased / empty fork ID throws ReviewFault('REVIEW_FORK_NOT_ISOLATED').
  for (const badFork of [{ sessionId: 'business' }, { sessionId: '   ' }]) {
    const aliased = makeReviewWorker({ forkResult: () => badFork });
    await expectReviewFault(aliased.reviewSource().fork(), 'REVIEW_FORK_NOT_ISOLATED', 'source_fork');
  }

  // 4. End-to-end MessageReviewer check: source session changes right before source_prefix_verify
  // keeps fail-closed withholding and surfaces REVIEW_SOURCE_SESSION_CHANGED instead of REVIEW_RUNTIME_FAILURE.
  const liveWorker = makeReviewWorker();
  const liveSource = liveWorker.reviewSource();
  let modelResponded = false;
  const reviewer = new MessageReviewer(() => ({
    start: async () => {},
    getAuthStatus: async () => ({ isAuthenticated: true, host: 'github.com', login: 'synthetic-owner' }),
    listModels: async () => [{ id: 'synthetic-model', policy: { state: 'enabled' } }],
    deleteSession: async id => { await liveSource.deleteFork(id); },
    forkSession: async (_sourceId, _config, src) => {
      const forkId = await src.fork();
      return {
        sessionId: forkId,
        on: () => () => {},
        rpc: {
          mode: { set: async () => ({ modeApplied: true }), get: async () => 'interactive' },
          model: { getCurrent: async () => ({ modelId: 'synthetic-model' }), switchTo: async () => ({ modelId: 'synthetic-model', status: 'applied' }) },
          tools: { getCurrentMetadata: async () => ({ tools: [] }), initializeAndValidate: async () => {} },
        },
        sendAndWait: async () => {
          modelResponded = true;
          liveWorker.session = { sessionId: 'restarted-business' };
          return { data: { content: JSON.stringify({ verdict: 'pass', reason: 'safe' }), model: 'synthetic-model' } };
        },
        abort: async () => {},
        disconnect: async () => {},
      };
    },
    stop: async () => [],
    forceStop: async () => {},
  }));
  try {
    const result = await reviewer.check(
      { direction: 'outbound', text: 'Draft reply.', context: 'Group chat.', authorizationRecords: [] },
      { model: 'synthetic-model', businessModel: 'synthetic-model', businessSessionId: 'business', source: liveSource },
    );
    assert.equal(modelResponded, true);
    assert.equal(result.verdict, 'check_unknown');
    assert.equal(result.code, 'provider_error');
    assert.notEqual(result.technicalFailure, true);
    assert.equal(result.publicFailure?.code, 'REVIEW_SOURCE_SESSION_CHANGED');
    assert.equal(result.publicFailure?.stage, 'source_prefix_verify');
    const notice = publicReviewFailureText(result.publicFailure);
    assert.match(notice, /Error code: REVIEW_SOURCE_SESSION_CHANGED/);
    assert.match(notice, /The business session or publication scope changed\./);
    assert.doesNotMatch(notice, /REVIEW_RUNTIME_FAILURE/);
  } finally {
    await reviewer.shutdown();
  }

  // 5. Unknown runtime errors from the source client still fall back to REVIEW_RUNTIME_FAILURE without leaking details.
  const failingWorker = makeReviewWorker({
    readPrefix: () => { throw new Error('INTERNAL_SECRET_SQLITE_DETAIL'); },
  });
  let unknownError;
  try { await failingWorker.reviewSource().systemMessage(); } catch (error) { unknownError = error; }
  assert.equal(unknownError instanceof ReviewFault, false);
  const fallback = reviewPublicFailure(unknownError, { stage: 'source_prefix', model: 'synthetic-model' });
  assert.equal(fallback.code, 'REVIEW_RUNTIME_FAILURE');
  const fallbackText = publicReviewFailureText(fallback);
  assert.match(fallbackText, /Error code: REVIEW_RUNTIME_FAILURE/);
  assert.doesNotMatch(fallbackText, /INTERNAL_SECRET_SQLITE_DETAIL/);
});
