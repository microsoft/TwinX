// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { test } from 'node:test';
import {
  ConversationWorker,
  HIGH_CONTEXT_ERROR_TOKENS,
  NON_OWNER_UNAVAILABLE_REPLY,
  isCopilotUnauthenticatedError,
  sessionErrorRecoveryHint,
} from '../dist/agent/worker.js';

const NO_RESPONSE_ERROR = 'No response was returned. Send your message again to retry.';

function createWorker(t, opts = {}) {
  let emit;
  const replies = [];
  const setModelCalls = [];
  const session = {
    sessionId: opts.sessionId ?? 'sess-recovery-hint',
    on: cb => { emit = cb; return () => {}; },
    getEvents: async () => [],
    send: async () => {},
    abort: async () => {},
    disconnect: async () => {},
    setModel: async (...args) => { setModelCalls.push(args); },
    rpc: opts.rpc ?? {},
  };
  const worker = new ConversationWorker({
    conversationId: 'conv-recovery-hint',
    systemPrompt: 'system',
    workspaceDir: process.cwd(),
    sessionFactory: async () => session,
    onSessionId() {},
    onReply: async text => { replies.push(text); },
    ...opts.workerOpts,
  });
  t.after(() => worker.shutdownAndWait());
  return {
    worker,
    session,
    replies,
    setModelCalls,
    emit: async event => {
      emit(event);
      await worker.managedEventTail;
      await new Promise(resolve => setImmediate(resolve));
    },
  };
}

test('Entra credential authority failures suggest an idle Copilot restart before sign-in', async t => {
  const error = 'GitHub credential authority error: Sign in to Microsoft Entra again to link this account.';
  const f = createWorker(t);
  await f.worker.warmUp();
  const message = `Execution failed: content exclusion token resolution failed: ${error}`;
  await f.emit({ type: 'session.error', data: { message } });

  assert.equal(f.replies.length, 1);
  assert.ok(f.replies[0].includes(message));
  assert.match(f.replies[0], /idle.*Restart Copilot.*interrupts.*\/login/);
  assert.match(sessionErrorRecoveryHint(`Execution failed: ${error}`, null), /Restart Copilot/);
  assert.equal(sessionErrorRecoveryHint('GitHub credential authority error: access denied', null), '');
  assert.equal(sessionErrorRecoveryHint('Sign in to Microsoft Entra again', null), '');
  assert.doesNotMatch(sessionErrorRecoveryHint(error, null, 'no_account'), /Restart Copilot/);
});

test('Copilot 401 token auth failures suggest Restart Copilot before sign-in without matching generic 401s or custom providers', async t => {
  const tokenError = 'Execution failed: Failed to get response from the AI model (Request-ID 0000:00000:000000:000000:00000000) Last error: 401 unauthorized: token authentication failed';
  const f = createWorker(t);
  await f.worker.warmUp();
  await f.emit({ type: 'session.error', data: { message: tokenError, errorType: 'authentication', statusCode: 401 } });

  assert.equal(f.replies.length, 1);
  assert.ok(f.replies[0].startsWith(`Sorry — Copilot hit an error: ${tokenError}\n\nRecovery hint:`));
  assert.match(f.replies[0], /idle.*Restart Copilot.*interrupts.*\/login/);

  // Works when statusCode is omitted (e.g. wrapped runtime text) or 401, not non-401 status codes.
  assert.match(sessionErrorRecoveryHint('unauthorized: token authentication failed', null), /Restart Copilot/);
  assert.match(sessionErrorRecoveryHint('401 unauthorized: token authentication failed', null, undefined, 401), /Restart Copilot/);
  assert.equal(sessionErrorRecoveryHint('unauthorized: token authentication failed', null, undefined, 403), '');
  assert.equal(sessionErrorRecoveryHint('unauthorized: token authentication failed', null, undefined, 500), '');

  // Preserves generic / API-key 401s verbatim and respects no_account precedence.
  assert.equal(sessionErrorRecoveryHint('HTTP 401 authentication_failed: You do not have access to the organization tied to the API key.', null, undefined, 401), '');
  assert.equal(sessionErrorRecoveryHint('Upstream 401 error', null, undefined, 401), '');
  assert.doesNotMatch(sessionErrorRecoveryHint(tokenError, null, 'no_account', 401), /Restart Copilot/);
  assert.match(sessionErrorRecoveryHint(tokenError, null, 'no_account', 401), /\/login/);

  // Custom providers do not receive Copilot Restart/login hints.
  assert.equal(sessionErrorRecoveryHint(tokenError, null, undefined, 401, { usesCustomProvider: true }), '');
});

test('Model capability discovery failures suggest /model, Restart Copilot, and /login on session.error and opener failure', async t => {
  const discoveryError = "Execution failed: Unable to discover model capabilities for 'example-model'";
  const f = createWorker(t);
  await f.worker.warmUp();
  await f.emit({ type: 'session.error', data: { message: discoveryError, errorType: 'query' } });

  assert.equal(f.replies.length, 1);
  assert.ok(f.replies[0].startsWith(`Sorry — Copilot hit an error: ${discoveryError}\n\nRecovery hint:`));
  assert.match(f.replies[0], /\/model.*Restart Copilot.*interrupts.*\/login/);

  // Precedence and negative cases.
  assert.doesNotMatch(sessionErrorRecoveryHint(discoveryError, null, 'no_account'), /Restart Copilot/);
  assert.match(sessionErrorRecoveryHint(discoveryError, null, 'no_account'), /\/login/);
  assert.match(sessionErrorRecoveryHint(discoveryError, null, undefined, 413), /HTTP 413/);
  assert.equal(sessionErrorRecoveryHint(discoveryError, null, undefined, undefined, { usesCustomProvider: true }), '');
  assert.equal(sessionErrorRecoveryHint('Model catalog refresh skipped', null), '');

  // Opener send/session-open failure path also appends recovery hints while keeping unrelated errors verbatim.
  let nextSendError = new Error(discoveryError);
  const openerReplies = [];
  let onNextReply;
  const waitNextReply = () => new Promise(resolve => { onNextReply = resolve; });
  const openerSession = {
    sessionId: 'sess-opener-discovery',
    on: () => () => {},
    getEvents: async () => [],
    send: async () => { throw nextSendError; },
    abort: async () => {},
    disconnect: async () => {},
    setModel: async () => {},
    rpc: {},
  };
  const openerWorker = new ConversationWorker({
    conversationId: 'conv-opener-discovery',
    systemPrompt: 'system',
    workspaceDir: process.cwd(),
    sessionFactory: async () => openerSession,
    onSessionId() {},
    onReply: async text => {
      openerReplies.push(text);
      onNextReply?.();
      onNextReply = undefined;
    },
  });
  t.after(() => openerWorker.shutdownAndWait());

  let replied = waitNextReply();
  openerWorker.pushUserTurn('hello', { source: 'teams' });
  await replied;
  assert.equal(openerReplies.length, 1);
  assert.ok(openerReplies[0].startsWith(`Sorry — Copilot couldn't take this turn. ${discoveryError}\n\nRecovery hint:`));
  assert.match(openerReplies[0], /\/model.*Restart Copilot.*interrupts.*\/login/);

  nextSendError = Object.assign(new Error('Account required'), { data: { errorCode: 'no_account' } });
  replied = waitNextReply();
  openerWorker.pushUserTurn('check account', { source: 'teams' });
  await replied;
  assert.equal(openerReplies.length, 2);
  assert.match(openerReplies[1], /Sorry — Copilot couldn't take this turn\. Account required\n\nRecovery hint:.*\/login/);

  nextSendError = new Error('transient socket error');
  replied = waitNextReply();
  openerWorker.pushUserTurn('retry', { source: 'teams' });
  await replied;
  assert.equal(openerReplies.length, 3);
  assert.equal(openerReplies[2], "Sorry — Copilot couldn't take this turn. transient socket error");
});

test('sessionErrorRecoveryHint appends /compact and /model guidance only for high-token finishReason error', () => {
  const hint = sessionErrorRecoveryHint(NO_RESPONSE_ERROR, {
    finishReason: 'error',
    inputTokens: 517_622,
    model: 'example-model',
  });
  assert.match(hint, /on `example-model`/);
  assert.match(hint, /~518K input tokens/);
  assert.match(hint, /\/compact/);
  assert.match(hint, /\/model/);

  const noModelHint = sessionErrorRecoveryHint(NO_RESPONSE_ERROR, {
    finishReason: 'error',
    inputTokens: HIGH_CONTEXT_ERROR_TOKENS,
  });
  assert.match(noModelHint, /~300K input tokens/);
  assert.doesNotMatch(noModelHint, /on `/);

  const unsafeModelHint = sessionErrorRecoveryHint(NO_RESPONSE_ERROR, {
    finishReason: 'error',
    inputTokens: HIGH_CONTEXT_ERROR_TOKENS,
    model: 'bad `model`\nname',
  });
  assert.doesNotMatch(unsafeModelHint, /bad/);

  assert.equal(sessionErrorRecoveryHint(NO_RESPONSE_ERROR, {
    finishReason: 'error',
    inputTokens: HIGH_CONTEXT_ERROR_TOKENS - 1,
    model: 'example-model',
  }), '');
  assert.equal(sessionErrorRecoveryHint(NO_RESPONSE_ERROR, {
    finishReason: 'stop',
    inputTokens: 517_622,
    model: 'example-model',
  }), '');
  assert.equal(sessionErrorRecoveryHint('HTTP 401 authentication_failed', {
    finishReason: 'error',
    inputTokens: 517_622,
    model: 'example-model',
  }), '');
  assert.equal(sessionErrorRecoveryHint(NO_RESPONSE_ERROR, null), '');
});

test('ConversationWorker appends recovery hint on high-token finishReason=error followed by empty-response session.error', async t => {
  const f = createWorker(t);
  await f.worker.warmUp();

  await f.emit({ type: 'assistant.turn_start', data: { turnId: '0' } });
  await f.emit({
    type: 'assistant.usage',
    data: {
      model: 'example-model',
      inputTokens: 517_622,
      outputTokens: 3_713,
      finishReason: 'error',
    },
  });
  await f.emit({
    type: 'session.error',
    data: { message: NO_RESPONSE_ERROR, errorType: 'query' },
  });

  assert.equal(f.replies.length, 1);
  assert.ok(f.replies[0].startsWith(`Sorry — Copilot hit an error: ${NO_RESPONSE_ERROR}`));
  assert.match(f.replies[0], /`example-model`/);
  assert.match(f.replies[0], /~518K input tokens/);
  assert.match(f.replies[0], /\/compact/);
  assert.match(f.replies[0], /\/model/);
});

test('ConversationWorker preserves verbatim session.error when context is small, recovered, stale, or sub-agent', async t => {
  const f = createWorker(t);
  await f.worker.warmUp();

  // 1. Below high-token threshold
  await f.emit({
    type: 'assistant.usage',
    data: { model: 'example-model', inputTokens: 120_000, finishReason: 'error' },
  });
  await f.emit({ type: 'session.error', data: { message: NO_RESPONSE_ERROR } });
  assert.equal(f.replies.at(-1), `Sorry — Copilot hit an error: ${NO_RESPONSE_ERROR}`);

  // 2. Subsequent healthy call in the same turn clears prior finishReason='error'
  await f.emit({
    type: 'assistant.usage',
    data: { model: 'example-model', inputTokens: 520_000, finishReason: 'error' },
  });
  await f.emit({
    type: 'assistant.usage',
    data: { model: 'example-model', inputTokens: 521_000, finishReason: 'stop' },
  });
  await f.emit({ type: 'session.error', data: { message: NO_RESPONSE_ERROR } });
  assert.equal(f.replies.at(-1), `Sorry — Copilot hit an error: ${NO_RESPONSE_ERROR}`);

  // 3. Previous turn finishReason='error' does not leak across turn boundary
  await f.emit({ type: 'assistant.turn_start', data: { turnId: '0' } });
  await f.emit({
    type: 'assistant.usage',
    data: { model: 'example-model', inputTokens: 520_000, finishReason: 'error' },
  });
  await f.emit({ type: 'session.idle', data: {} });
  await f.emit({ type: 'session.error', data: { message: NO_RESPONSE_ERROR } });
  assert.equal(f.replies.at(-1), `Sorry — Copilot hit an error: ${NO_RESPONSE_ERROR}`);

  // 4. Starting a new API round-trip clears prior finishReason='error'
  await f.emit({ type: 'assistant.turn_start', data: { turnId: '0' } });
  await f.emit({
    type: 'assistant.usage',
    data: { model: 'example-model', inputTokens: 520_000, finishReason: 'error' },
  });
  await f.emit({ type: 'assistant.turn_start', data: { turnId: '1' } });
  await f.emit({ type: 'session.error', data: { message: NO_RESPONSE_ERROR } });
  assert.equal(f.replies.at(-1), `Sorry — Copilot hit an error: ${NO_RESPONSE_ERROR}`);

  // 5. Sub-agent or background usage does not trigger main-turn hint
  await f.emit({
    type: 'assistant.usage',
    agentId: 'sub-1',
    data: { model: 'example-model', inputTokens: 520_000, finishReason: 'error' },
  });
  await f.emit({
    type: 'assistant.usage',
    data: {
      model: 'example-model',
      inputTokens: 520_000,
      finishReason: 'error',
      interactionType: 'conversation-compaction',
    },
  });
  await f.emit({ type: 'session.error', data: { message: NO_RESPONSE_ERROR } });
  assert.equal(f.replies.at(-1), `Sorry — Copilot hit an error: ${NO_RESPONSE_ERROR}`);
});

const REQUEST_TOO_LARGE_ERROR = 'Execution failed: Failed to get response from the AI model; retried 5 times (total retry wait time: 5.00 seconds) (Request-ID 0000:0000:0000:0000:00000000) Last error: 413 Request Entity Too Large';

test('sessionErrorRecoveryHint appends /restart, /compact, and attachment guidance for HTTP 413 errors', () => {
  const byStatus = sessionErrorRecoveryHint('Upstream request failed', null, undefined, 413);
  assert.match(byStatus, /HTTP 413/);
  assert.match(byStatus, /\/restart/);
  assert.match(byStatus, /\/compact/);
  assert.match(byStatus, /attachments/i);

  for (const msg of [
    REQUEST_TOO_LARGE_ERROR,
    '413 Payload Too Large',
    '413 Content Too Large',
    'HTTP 413',
    'Request Entity Too Large',
    'Payload Too Large',
    'Content Too Large',
  ]) {
    const byMessage = sessionErrorRecoveryHint(msg, null);
    assert.match(byMessage, /\/restart/, `expected 413 hint for: ${msg}`);
    assert.match(byMessage, /\/compact/, `expected 413 hint for: ${msg}`);
  }

  // Explicit non-413 status codes do not trigger a false HTTP 413 hint.
  assert.equal(sessionErrorRecoveryHint('Request Entity Too Large', null, undefined, 500), '');
  assert.equal(sessionErrorRecoveryHint('HTTP 429 rate_limited', null, undefined, 429), '');

  // Unrelated occurrences of "413" do not trigger the hint.
  for (const msg of [
    'Request-ID 413:abc failed',
    'Error at line 413',
    'HTTP 4130 proxy error',
  ]) {
    assert.equal(sessionErrorRecoveryHint(msg, null), '', `unexpected hint for: ${msg}`);
  }

  // Authentication failure still takes precedence over 413.
  const noAccount = sessionErrorRecoveryHint(REQUEST_TOO_LARGE_ERROR, null, 'no_account', 413);
  assert.match(noAccount, /\/login/);
  assert.doesNotMatch(noAccount, /\/restart/);
});

test('ConversationWorker appends HTTP 413 recovery hint on session.error via statusCode or message', async t => {
  const f = createWorker(t);
  await f.worker.warmUp();

  await f.emit({
    type: 'session.error',
    data: {
      message: REQUEST_TOO_LARGE_ERROR,
      errorType: 'query',
      statusCode: 413,
    },
  });
  assert.equal(f.replies.length, 1);
  assert.ok(f.replies[0].startsWith(`Sorry — Copilot hit an error: ${REQUEST_TOO_LARGE_ERROR}`));
  assert.match(f.replies[0], /\/restart/);
  assert.match(f.replies[0], /\/compact/);
  assert.match(f.replies[0], /attachments/i);

  await f.emit({
    type: 'session.error',
    data: {
      message: 'Upstream error: 413 Request Entity Too Large',
      errorType: 'query',
    },
  });
  assert.equal(f.replies.length, 2);
  assert.ok(f.replies[1].startsWith('Sorry — Copilot hit an error: Upstream error: 413 Request Entity Too Large'));
  assert.match(f.replies[1], /\/restart/);

  await f.emit({
    type: 'session.error',
    data: {
      message: 'Internal server error',
      errorType: 'query',
      statusCode: 500,
    },
  });
  assert.equal(f.replies.at(-1), 'Sorry — Copilot hit an error: Internal server error');
});

const MODEL_NOT_SUPPORTED_400_ERROR = 'Execution failed: 400 The requested model is not supported. (Request ID: 5E3A:39E1DD:3313E:3A429:6B1ADE2A)';

test('sessionErrorRecoveryHint appends tier=default guidance only for HTTP 400 model-not-supported on long_context', () => {
  // Reported API 400 message without explicit statusCode
  const byMessage = sessionErrorRecoveryHint(MODEL_NOT_SUPPORTED_400_ERROR, null, undefined, undefined, {
    model: 'gemini-4-neon',
    contextTier: 'long_context',
  });
  assert.match(byMessage, /contextTier: long_context/);
  assert.match(byMessage, /on `gemini-4-neon`/);
  assert.match(byMessage, /`\/model gemini-4-neon tier=default`/);
  assert.match(byMessage, /Console Settings/);

  // Explicit statusCode 400 with message omitting the number 400
  const byStatus = sessionErrorRecoveryHint('The requested model is not supported.', null, undefined, 400, {
    model: 'gemini-4-neon',
    contextTier: 'long_context',
  });
  assert.match(byStatus, /`\/model gemini-4-neon tier=default`/);

  // Explicit statusCode 400 with structured providerErrorCode
  const byProviderCode = sessionErrorRecoveryHint('Upstream request rejected', null, undefined, 400, {
    model: 'gemini-4-neon',
    contextTier: 'long_context',
    providerErrorCode: 'model_not_supported',
  });
  assert.match(byProviderCode, /`\/model gemini-4-neon tier=default`/);

  // Explicit statusCode 400 with errorCode
  const byErrorCode = sessionErrorRecoveryHint('Upstream request rejected', null, 'model_not_supported', 400, {
    model: 'gemini-4-neon',
    contextTier: 'long_context',
  });
  assert.match(byErrorCode, /`\/model gemini-4-neon tier=default`/);

  // Missing or unsafe model id falls back cleanly to /model tier=default
  const noModel = sessionErrorRecoveryHint(MODEL_NOT_SUPPORTED_400_ERROR, null, undefined, 400, {
    contextTier: 'long_context',
  });
  assert.match(noModel, /`\/model tier=default`/);
  assert.doesNotMatch(noModel, /on `/);

  const unsafeModel = sessionErrorRecoveryHint(MODEL_NOT_SUPPORTED_400_ERROR, null, undefined, 400, {
    model: 'bad `model`\nname',
    contextTier: 'long_context',
  });
  assert.match(unsafeModel, /`\/model tier=default`/);
  assert.doesNotMatch(unsafeModel, /bad/);

  // Negative cases: non-long_context tiers must never trigger
  for (const tier of ['default', null, undefined]) {
    assert.equal(sessionErrorRecoveryHint(MODEL_NOT_SUPPORTED_400_ERROR, null, undefined, 400, {
      model: 'gemini-4-neon',
      contextTier: tier,
    }), '', `unexpected hint for tier=${String(tier)}`);
  }
  assert.equal(sessionErrorRecoveryHint(MODEL_NOT_SUPPORTED_400_ERROR, null, undefined, 400), '');

  // Negative cases: explicit non-400 statusCode must never trigger
  for (const code of [404, 429, 500, 503]) {
    assert.equal(sessionErrorRecoveryHint(MODEL_NOT_SUPPORTED_400_ERROR, null, undefined, code, {
      model: 'gemini-4-neon',
      contextTier: 'long_context',
    }), '', `unexpected hint for statusCode=${code}`);
  }

  // Negative cases: missing 400 signal or unrelated 400 errors must never trigger
  for (const [msg, code] of [
    ['The requested model is not supported.', undefined],
    ['400 Bad Request: invalid JSON payload', 400],
    ['Execution failed: 400 invalid_request_error', undefined],
    ['Error 4000 The requested model is not supported.', undefined],
    ['Request ID 400:abc failed', undefined],
  ]) {
    assert.equal(sessionErrorRecoveryHint(msg, null, undefined, code, {
      model: 'gemini-4-neon',
      contextTier: 'long_context',
    }), '', `unexpected hint for message=${msg} statusCode=${String(code)}`);
  }

  // Authentication failure still takes precedence over 400 model-not-supported.
  const noAccount = sessionErrorRecoveryHint(MODEL_NOT_SUPPORTED_400_ERROR, null, 'no_account', 400, {
    model: 'gemini-4-neon',
    contextTier: 'long_context',
  });
  assert.match(noAccount, /\/login/);
  assert.doesNotMatch(noAccount, /tier=default/);
});

test('ConversationWorker appends tier=default recovery hint on 400 model-not-supported only when live tier is long_context', async t => {
  const f = createWorker(t, {
    workerOpts: { model: 'gemini-4-neon', contextTier: 'long_context' },
    rpc: {
      model: {
        getCurrent: async () => ({ modelId: 'gemini-4-neon', contextTier: 'long_context' }),
      },
    },
  });
  await f.worker.warmUp();

  // 1. Active long_context session -> preserves verbatim error, appends hint, and does not mutate tier
  await f.emit({
    type: 'session.error',
    data: { message: MODEL_NOT_SUPPORTED_400_ERROR, errorType: 'query', statusCode: 400 },
  });
  assert.equal(f.replies.length, 1);
  assert.ok(f.replies[0].startsWith(`Sorry — Copilot hit an error: ${MODEL_NOT_SUPPORTED_400_ERROR}`));
  assert.match(f.replies[0], /`\/model gemini-4-neon tier=default`/);
  assert.match(f.replies[0], /Console Settings/);
  assert.equal(f.setModelCalls.length, 0);

  // 2. Switching live session to tier=default clears the hint
  assert.equal(await f.worker.applySessionSettings({ contextTier: 'default' }), true);
  await f.emit({
    type: 'session.error',
    data: { message: MODEL_NOT_SUPPORTED_400_ERROR, errorType: 'query', statusCode: 400 },
  });
  assert.equal(f.replies.at(-1), `Sorry — Copilot hit an error: ${MODEL_NOT_SUPPORTED_400_ERROR}`);

  // 3. SDK session.model_change updates live model and tier
  await f.emit({
    type: 'session.model_change',
    data: { newModel: 'gemini-4-pro', contextTier: 'long_context' },
  });
  await f.emit({
    type: 'session.error',
    data: { message: MODEL_NOT_SUPPORTED_400_ERROR, errorType: 'query' },
  });
  assert.match(f.replies.at(-1), /`\/model gemini-4-pro tier=default`/);

  await f.emit({
    type: 'session.model_change',
    data: { newModel: 'gemini-4-pro', contextTier: null },
  });
  await f.emit({
    type: 'session.error',
    data: { message: MODEL_NOT_SUPPORTED_400_ERROR, errorType: 'query', statusCode: 400 },
  });
  assert.equal(f.replies.at(-1), `Sorry — Copilot hit an error: ${MODEL_NOT_SUPPORTED_400_ERROR}`);
});

test('ConversationWorker tracks effective tier on default config, session.start, and preserveSdkModel resume', async t => {
  // 1. Worker configured with tier=default never appends hint
  const defWorker = createWorker(t, {
    workerOpts: { model: 'gemini-4-neon', contextTier: 'default' },
  });
  await defWorker.worker.warmUp();
  await defWorker.emit({
    type: 'session.error',
    data: { message: MODEL_NOT_SUPPORTED_400_ERROR, errorType: 'query', statusCode: 400 },
  });
  assert.equal(defWorker.replies.at(-1), `Sorry — Copilot hit an error: ${MODEL_NOT_SUPPORTED_400_ERROR}`);

  // 2. Resumed preserveSdkModel session with live tier=default does not inherit opts.contextTier='long_context'
  const resumedDefault = createWorker(t, {
    workerOpts: {
      model: 'gemini-4-neon',
      contextTier: 'long_context',
      resumeSessionId: 'sess-resumed-default',
      preserveSdkModel: true,
    },
    rpc: {
      model: {
        getCurrent: async () => ({ modelId: 'gemini-4-neon', contextTier: 'default' }),
      },
    },
  });
  await resumedDefault.worker.warmUp();
  await resumedDefault.emit({
    type: 'session.error',
    data: { message: MODEL_NOT_SUPPORTED_400_ERROR, errorType: 'query', statusCode: 400 },
  });
  assert.equal(resumedDefault.replies.at(-1), `Sorry — Copilot hit an error: ${MODEL_NOT_SUPPORTED_400_ERROR}`);

  // 3. Resumed preserveSdkModel session with live tier=long_context appends hint
  const resumedLong = createWorker(t, {
    workerOpts: {
      model: 'gpt-6.1-sol',
      contextTier: 'default',
      resumeSessionId: 'sess-resumed-long',
      preserveSdkModel: true,
    },
    rpc: {
      model: {
        getCurrent: async () => ({ modelId: 'gemini-4-neon', contextTier: 'long_context' }),
      },
    },
  });
  await resumedLong.worker.warmUp();
  await resumedLong.emit({
    type: 'session.error',
    data: { message: MODEL_NOT_SUPPORTED_400_ERROR, errorType: 'query', statusCode: 400 },
  });
  assert.match(resumedLong.replies.at(-1), /`\/model gemini-4-neon tier=default`/);

  // 4. session.start with contextTier: null clears configured long_context
  const clearedByStart = createWorker(t, {
    workerOpts: { model: 'gemini-4-neon', contextTier: 'long_context' },
  });
  await clearedByStart.worker.warmUp();
  await clearedByStart.emit({
    type: 'session.start',
    data: { sessionId: 'sess-recovery-hint', selectedModel: 'gemini-4-neon', contextTier: null },
  });
  await clearedByStart.emit({
    type: 'session.error',
    data: { message: MODEL_NOT_SUPPORTED_400_ERROR, errorType: 'query', statusCode: 400 },
  });
  assert.equal(clearedByStart.replies.at(-1), `Sorry — Copilot hit an error: ${MODEL_NOT_SUPPORTED_400_ERROR}`);
});
const STREAM_TIMEOUT_ERROR = 'Execution failed: Failed to get response from the AI model; retried 5 times (total retry wait time: 5.00 seconds) Last error: Native model HTTP stream timed out';

test('sessionErrorRecoveryHint appends /restart guidance after a request_too_large turn retry ending in non-413 error', () => {
  const hint = sessionErrorRecoveryHint(STREAM_TIMEOUT_ERROR, null, undefined, undefined, {
    sawRequestTooLargeRetry: true,
  });
  assert.match(hint, /request_too_large/);
  assert.match(hint, /\/restart/);
  assert.match(hint, /\/compact/);
  assert.match(hint, /attachments/i);
  assert.doesNotMatch(hint, /HTTP 413/);

  // 5xx terminal errors after request_too_large retry also receive the non-413 hint.
  const gatewayTimeout = sessionErrorRecoveryHint('Upstream 504 gateway timeout', null, undefined, 504, {
    sawRequestTooLargeRetry: true,
  });
  assert.match(gatewayTimeout, /\/restart/);
  assert.doesNotMatch(gatewayTimeout, /HTTP 413/);

  // Explicit HTTP 413 keeps the HTTP 413 hint.
  const explicit413 = sessionErrorRecoveryHint('Upstream request failed', null, undefined, 413, {
    sawRequestTooLargeRetry: true,
  });
  assert.match(explicit413, /HTTP 413/);

  // Without retry evidence, generic stream timeouts remain verbatim.
  assert.equal(sessionErrorRecoveryHint(STREAM_TIMEOUT_ERROR, null), '');

  // Explicit 4xx non-413 status codes (e.g. 400/401/403/429) do not get misclassified.
  for (const code of [400, 401, 403, 429]) {
    assert.equal(sessionErrorRecoveryHint(`Upstream ${code} error`, null, undefined, code, {
      sawRequestTooLargeRetry: true,
    }), '');
  }

  // Auth errors still take precedence over sawRequestTooLargeRetry.
  const noAccount = sessionErrorRecoveryHint(STREAM_TIMEOUT_ERROR, null, 'no_account', undefined, {
    sawRequestTooLargeRetry: true,
  });
  assert.match(noAccount, /\/login/);
  assert.doesNotMatch(noAccount, /\/restart/);
});

test('ConversationWorker tracks request_too_large turn retries per turn and clears on boundaries and healthy usage', async t => {
  const f = createWorker(t);
  await f.worker.warmUp();

  // 1. Main-agent request_too_large retry followed by stream-timeout session.error
  await f.emit({ type: 'assistant.turn_start', data: { turnId: '0' } });
  await f.emit({ type: 'assistant.turn_retry', data: { turnId: '0', model: 'example-model', reason: 'request_too_large' } });
  await f.emit({ type: 'assistant.turn_retry', data: { turnId: '0', model: 'example-model', reason: 'streaming_error' } });
  await f.emit({ type: 'session.error', data: { message: STREAM_TIMEOUT_ERROR, errorType: 'query' } });

  assert.equal(f.replies.length, 1);
  assert.ok(f.replies[0].startsWith(`Sorry — Copilot hit an error: ${STREAM_TIMEOUT_ERROR}`));
  assert.match(f.replies[0], /\/restart/);
  assert.match(f.replies[0], /\/compact/);
  assert.doesNotMatch(f.replies[0], /HTTP 413/);

  // 2. Retry flag does not leak into the next turn after session.error
  await f.emit({ type: 'session.error', data: { message: STREAM_TIMEOUT_ERROR, errorType: 'query' } });
  assert.equal(f.replies.at(-1), `Sorry — Copilot hit an error: ${STREAM_TIMEOUT_ERROR}`);

  // 3. Turn transition (assistant.turn_start) clears an unconsumed retry flag
  await f.emit({ type: 'assistant.turn_start', data: { turnId: '1' } });
  await f.emit({ type: 'assistant.turn_retry', data: { turnId: '1', model: 'example-model', reason: 'request_too_large' } });
  await f.emit({ type: 'assistant.turn_start', data: { turnId: '2' } });
  await f.emit({ type: 'session.error', data: { message: STREAM_TIMEOUT_ERROR, errorType: 'query' } });
  assert.equal(f.replies.at(-1), `Sorry — Copilot hit an error: ${STREAM_TIMEOUT_ERROR}`);

  // 4. Subsequent healthy main-agent assistant.usage clears the flag
  await f.emit({ type: 'assistant.turn_start', data: { turnId: '3' } });
  await f.emit({ type: 'assistant.turn_retry', data: { turnId: '3', model: 'example-model', reason: 'request_too_large' } });
  await f.emit({ type: 'assistant.usage', data: { model: 'example-model', inputTokens: 100_000, finishReason: 'stop' } });
  await f.emit({ type: 'session.error', data: { message: STREAM_TIMEOUT_ERROR, errorType: 'query' } });
  assert.equal(f.replies.at(-1), `Sorry — Copilot hit an error: ${STREAM_TIMEOUT_ERROR}`);

  // 5. Error-finish usage and non-main compaction usage do not clear the flag
  await f.emit({ type: 'assistant.turn_start', data: { turnId: '4' } });
  await f.emit({ type: 'assistant.turn_retry', data: { turnId: '4', model: 'example-model', reason: 'request_too_large' } });
  await f.emit({ type: 'assistant.usage', data: { model: 'example-model', inputTokens: 100_000, finishReason: 'error' } });
  await f.emit({ type: 'assistant.usage', data: { model: 'example-model', inputTokens: 50_000, finishReason: 'stop', interactionType: 'conversation-compaction' } });
  await f.emit({ type: 'session.error', data: { message: STREAM_TIMEOUT_ERROR, errorType: 'query' } });
  assert.match(f.replies.at(-1), /\/restart/);

  // 6. Sub-agent request_too_large retries (agentId or parentToolCallId) do not trigger main-turn hint
  await f.emit({ type: 'assistant.turn_start', data: { turnId: '5' } });
  await f.emit({ type: 'assistant.turn_retry', agentId: 'sub-1', data: { turnId: '5', reason: 'request_too_large' } });
  await f.emit({ type: 'assistant.turn_retry', data: { turnId: '5', parentToolCallId: 'call-sub-1', reason: 'request_too_large' } });
  await f.emit({ type: 'session.error', data: { message: STREAM_TIMEOUT_ERROR, errorType: 'query' } });
  assert.equal(f.replies.at(-1), `Sorry — Copilot hit an error: ${STREAM_TIMEOUT_ERROR}`);
});

test('sessionErrorRecoveryHint requires repeated streaming retries and a terminal native stream timeout', () => {
  const retries = { streamingErrorRetries: 2 };
  const hint = sessionErrorRecoveryHint('Native model HTTP stream timed out', null, undefined, undefined, retries);
  assert.match(hint, /\/restart.*\/compact.*\/model/);
  assert.doesNotMatch(hint, /413|request_too_large|too large/i);
  assert.equal(sessionErrorRecoveryHint(STREAM_TIMEOUT_ERROR, null, undefined, undefined, { streamingErrorRetries: 1 }), '');
  assert.equal(sessionErrorRecoveryHint('Gateway timeout', null, undefined, 504, retries), '');
  assert.equal(sessionErrorRecoveryHint(`${STREAM_TIMEOUT_ERROR}; Last error: service unavailable`, null, undefined, undefined, retries), '');
  assert.equal(sessionErrorRecoveryHint(STREAM_TIMEOUT_ERROR, null, undefined, 429, retries), '');
  assert.match(sessionErrorRecoveryHint(STREAM_TIMEOUT_ERROR, null, 'no_account', undefined, retries), /\/login/);
  assert.match(sessionErrorRecoveryHint(STREAM_TIMEOUT_ERROR, null, undefined, 413, retries), /HTTP 413/);
  assert.match(sessionErrorRecoveryHint(STREAM_TIMEOUT_ERROR, null, undefined, undefined, {
    ...retries, sawRequestTooLargeRetry: true,
  }), /request_too_large/);
});

test('ConversationWorker appends one hint to the original stream timeout only for repeated main-turn retries', async t => {
  const f = createWorker(t);
  await f.worker.warmUp();
  const retry = { type: 'assistant.turn_retry', data: { turnId: '0', reason: 'streaming_error' } };
  const timeout = { type: 'session.error', data: { message: STREAM_TIMEOUT_ERROR, errorType: 'query' } };
  const original = `Sorry — Copilot hit an error: ${STREAM_TIMEOUT_ERROR}`;
  await f.emit({ type: 'assistant.turn_start', data: { turnId: '0' } });
  await f.emit(retry);
  await f.emit({ type: 'assistant.usage', data: { finishReason: 'error' } });
  await f.emit({ type: 'assistant.turn_start', data: { turnId: 'sub', parentToolCallId: 'call-sub-1' } });
  await f.emit({ type: 'assistant.usage', agentId: 'sub-1', data: { finishReason: 'stop' } });
  await f.emit({ type: 'assistant.usage', data: { interactionType: 'conversation-compaction', finishReason: 'stop' } });
  await f.emit(retry);
  await f.emit({ ...timeout, agentId: 'sub-1' });
  await f.emit(timeout);
  assert.equal(f.replies.length, 1);
  assert.ok(f.replies[0].startsWith(`${original}\n\nRecovery hint:`));
  assert.match(f.replies[0], /\/restart.*\/compact.*\/model/);
  assert.doesNotMatch(f.replies[0], /413|request_too_large/);

  await f.emit(retry);
  await f.emit({ ...retry, agentId: 'sub-1' });
  await f.emit({ ...retry, data: { ...retry.data, parentToolCallId: 'call-sub-1' } });
  await f.emit({ ...retry, data: { ...retry.data, turnId: '1' } });
  await f.emit({ ...retry, data: { ...retry.data, reason: 'rate_limit' } });
  await f.emit(timeout);
  assert.equal(f.replies.at(-1), original);

  await f.emit(retry);
  await f.emit(retry);
  await f.emit({ ...timeout, data: { ...timeout.data, turnId: '1' } });
  assert.equal(f.replies.at(-1), original);
});

test('ConversationWorker clears streaming retries at healthy usage, turn and session boundaries', async t => {
  const f = createWorker(t);
  await f.worker.warmUp();
  const retry = { type: 'assistant.turn_retry', data: { turnId: '0', reason: 'streaming_error' } };
  for (const boundary of [
    { type: 'assistant.usage', data: { finishReason: 'stop' } },
    { type: 'assistant.turn_start', data: { turnId: '1' } },
    { type: 'user.message', data: { messageId: 'next' } },
    { type: 'user.message', data: { messageId: 'next-idle', delivery: 'idle' } },
    { type: 'user.message', data: { messageId: 'next-queued', delivery: 'queued' } },
    { type: 'session.idle', data: {} },
    { type: 'session.resume', data: { sessionId: f.session.sessionId } },
    { type: 'session.start', data: { sessionId: 'new' } },
  ]) {
    await f.emit({ type: 'assistant.turn_start', data: { turnId: '0' } });
    await f.emit(retry);
    await f.emit(retry);
    await f.emit(boundary);
    await f.emit({ type: 'session.error', data: { message: STREAM_TIMEOUT_ERROR } });
    assert.equal(f.replies.at(-1), `Sorry — Copilot hit an error: ${STREAM_TIMEOUT_ERROR}`, boundary.type);
  }
});

test('ConversationWorker preserves turnRecovery hints across mid-turn steering user.message deliveries', async t => {
  const f = createWorker(t);
  await f.worker.warmUp();

  // 1. Repeated streaming_error retries followed by a mid-turn steered user.message before terminal stream timeout
  await f.emit({ type: 'assistant.turn_start', data: { turnId: '0' } });
  await f.emit({ type: 'assistant.turn_retry', data: { turnId: '0', model: 'example-model', reason: 'streaming_error' } });
  await f.emit({ type: 'assistant.turn_retry', data: { turnId: '0', model: 'example-model', reason: 'streaming_error' } });
  await f.emit({ type: 'user.message', data: { messageId: 'steered-1', delivery: 'steering', turnId: '0' } });
  await f.emit({ type: 'session.error', data: { message: STREAM_TIMEOUT_ERROR, errorType: 'query', turnId: '0' } });
  assert.match(f.replies.at(-1), /\/restart.*\/compact.*\/model/);
  assert.doesNotMatch(f.replies.at(-1), /413|request_too_large/);

  // 2. request_too_large retry followed by mid-turn steered user.message before terminal stream timeout
  await f.emit({ type: 'assistant.turn_start', data: { turnId: '1' } });
  await f.emit({ type: 'assistant.turn_retry', data: { turnId: '1', model: 'example-model', reason: 'request_too_large' } });
  await f.emit({ type: 'user.message', data: { messageId: 'steered-2', delivery: 'steering', turnId: '1' } });
  await f.emit({ type: 'session.error', data: { message: STREAM_TIMEOUT_ERROR, errorType: 'query', turnId: '1' } });
  assert.match(f.replies.at(-1), /request_too_large/);
  assert.match(f.replies.at(-1), /\/restart/);

  // 3. High-context finishReason='error' usage followed by mid-turn steered user.message before NO_RESPONSE_ERROR
  await f.emit({ type: 'assistant.turn_start', data: { turnId: '2' } });
  await f.emit({
    type: 'assistant.usage',
    data: { model: 'example-model', inputTokens: 520_000, finishReason: 'error' },
  });
  await f.emit({ type: 'user.message', data: { messageId: 'steered-3', delivery: 'steering', turnId: '2' } });
  await f.emit({ type: 'session.error', data: { message: NO_RESPONSE_ERROR, errorType: 'query', turnId: '2' } });
  assert.match(f.replies.at(-1), /\/compact/);
  assert.match(f.replies.at(-1), /\/model/);
});

test('Non-owner and shared conversations isolate Copilot auth failures to a neutral notice without Owner /login instructions', async t => {
  assert.equal(isCopilotUnauthenticatedError('This session is not signed in.'), true);
  assert.equal(isCopilotUnauthenticatedError('Request models.list failed with message: Not authenticated. Please authenticate first.'), true);
  assert.equal(isCopilotUnauthenticatedError('anything', 'no_account'), true);
  assert.equal(isCopilotUnauthenticatedError('This session is not signed in.', undefined, true), false);

  assert.match(sessionErrorRecoveryHint('This session is not signed in.', null, undefined, undefined, { ownerOnlyAudience: true }), /\/login/);
  assert.equal(sessionErrorRecoveryHint('This session is not signed in.', null, undefined, undefined, { ownerOnlyAudience: false }), '');
  assert.equal(sessionErrorRecoveryHint('Account required', null, 'no_account', undefined, { ownerOnlyAudience: false }), '');
  assert.equal(
    sessionErrorRecoveryHint('401 unauthorized: token authentication failed', null, undefined, 401, { ownerOnlyAudience: false }),
    '',
  );
  assert.equal(
    sessionErrorRecoveryHint("Unable to discover model capabilities for 'example-model'", null, undefined, undefined, { ownerOnlyAudience: false }),
    '',
  );

  // 1. session.error in a non-owner / shared conversation emits neutral notice & fires onCopilotAuthFailure.
  const authEvents = [];
  const shared = createWorker(t, {
    workerOpts: {
      isOwnerOnlyAudience: false,
      onCopilotAuthFailure: info => authEvents.push(info),
    },
  });
  await shared.worker.warmUp();
  await shared.emit({ type: 'session.error', data: { message: 'This session is not signed in.', errorCode: 'no_account' } });
  assert.equal(shared.replies.length, 1);
  assert.equal(shared.replies[0], NON_OWNER_UNAVAILABLE_REPLY);
  assert.doesNotMatch(shared.replies[0], /\/login|node dist\/index\.js login|Restart Copilot|not signed in/i);
  assert.equal(authEvents.length, 1);
  assert.equal(authEvents[0].kind, 'unauthenticated');
  assert.equal(authEvents[0].ownerOnlyAudience, false);

  // 2. Opener send failure in a non-owner conversation also isolates to neutral notice.
  const openerReplies = [];
  const openerAuthEvents = [];
  let resolveOpener;
  const openerDone = new Promise(resolve => { resolveOpener = resolve; });
  const openerWorker = new ConversationWorker({
    conversationId: 'conv-shared-auth-isolation',
    systemPrompt: 'system',
    workspaceDir: process.cwd(),
    isOwnerOnlyAudience: false,
    onCopilotAuthFailure: info => openerAuthEvents.push(info),
    sessionFactory: async () => ({
      sessionId: 'sess-shared-auth-isolation',
      on: () => () => {},
      getEvents: async () => [],
      send: async () => { throw new Error('This session is not signed in.'); },
      abort: async () => {},
      disconnect: async () => {},
      setModel: async () => {},
      rpc: {},
    }),
    onSessionId() {},
    onReply: async text => {
      openerReplies.push(text);
      resolveOpener?.();
    },
  });
  t.after(() => openerWorker.shutdownAndWait());
  openerWorker.pushUserTurn('hello from colleague', { source: 'teams', actorAadId: 'colleague-oid' });
  await openerDone;
  assert.equal(openerReplies.length, 1);
  assert.equal(openerReplies[0], NON_OWNER_UNAVAILABLE_REPLY);
  assert.doesNotMatch(openerReplies[0], /\/login|node dist\/index\.js login|Restart Copilot|not signed in/i);
  assert.equal(openerAuthEvents.length, 1);
  assert.equal(openerAuthEvents[0].kind, 'unauthenticated');

  // 3. Owner 1:1 conversation still receives full actionable /login instructions.
  const owner = createWorker(t, { workerOpts: { isOwnerOnlyAudience: true } });
  await owner.worker.warmUp();
  await owner.emit({ type: 'session.error', data: { message: 'This session is not signed in.', errorCode: 'no_account' } });
  assert.equal(owner.replies.length, 1);
  assert.match(owner.replies[0], /This session is not signed in\./);
  assert.match(owner.replies[0], /\/login/);

  // 4. source: 'web-ui' turns on a shared conversation (isOwnerOnlyAudience: false) still isolate
  // Copilot auth failures because replies post to Teams for all members of that conversation.
  const webUiReplies = [];
  const webUiAuthEvents = [];
  let resolveWebUi;
  const webUiDone = new Promise(resolve => { resolveWebUi = resolve; });
  const webUiSharedWorker = new ConversationWorker({
    conversationId: 'conv-shared-webui-auth-isolation',
    systemPrompt: 'system',
    workspaceDir: process.cwd(),
    isOwnerOnlyAudience: false,
    onCopilotAuthFailure: info => webUiAuthEvents.push(info),
    sessionFactory: async () => ({
      sessionId: 'sess-shared-webui-auth-isolation',
      on: () => () => {},
      getEvents: async () => [],
      send: async () => { throw new Error('This session is not signed in.'); },
      abort: async () => {},
      disconnect: async () => {},
      setModel: async () => {},
      rpc: {},
    }),
    onSessionId() {},
    onReply: async text => {
      webUiReplies.push(text);
      resolveWebUi?.();
    },
  });
  t.after(() => webUiSharedWorker.shutdownAndWait());
  webUiSharedWorker.pushUserTurn('diagnose shared thread', { source: 'web-ui' });
  await webUiDone;
  assert.equal(webUiReplies.length, 1);
  assert.equal(webUiReplies[0], NON_OWNER_UNAVAILABLE_REPLY);
  assert.doesNotMatch(webUiReplies[0], /\/login|node dist\/index\.js login|Restart Copilot|not signed in/i);
  assert.equal(webUiAuthEvents.length, 1);
  assert.equal(webUiAuthEvents[0].kind, 'unauthenticated');
  assert.equal(webUiAuthEvents[0].ownerOnlyAudience, false);
});

const CLI_125_TWO_ATTEMPT_CUTOFF_ERROR =
  'Execution failed: Failed to get response from the AI model; stopped after 2 attempts (1201 seconds elapsed) because two attempts both failed after about 600 seconds. Last error: Native model HTTP stream timed out';

test('sessionErrorRecoveryHint handles CLI 1.0.125 2-attempt slow-stream cutoff with 1 streaming_error retry', () => {
  // 1. CLI 1.0.125 2-attempt slow-stream cutoff with streamingErrorRetries: 1 gets /restart + /compact + /model hint.
  const hint = sessionErrorRecoveryHint(CLI_125_TWO_ATTEMPT_CUTOFF_ERROR, null, undefined, undefined, {
    streamingErrorRetries: 1,
  });
  assert.match(hint, /\/restart.*\/compact.*\/model/);
  assert.doesNotMatch(hint, /413|request_too_large|too large/i);

  // 2. Higher multi-attempt cutoffs (e.g. 3 or 10 attempts) and 5xx status codes also match.
  const threeAttempts = CLI_125_TWO_ATTEMPT_CUTOFF_ERROR.replace('2 attempts', '3 attempts');
  assert.match(
    sessionErrorRecoveryHint(threeAttempts, null, undefined, 504, { streamingErrorRetries: 1 }),
    /\/restart.*\/compact.*\/model/,
  );
  const tenAttempts = CLI_125_TWO_ATTEMPT_CUTOFF_ERROR.replace('2 attempts', '10 attempts');
  assert.match(
    sessionErrorRecoveryHint(tenAttempts, null, undefined, undefined, { streamingErrorRetries: 1 }),
    /\/restart.*\/compact.*\/model/,
  );

  // 3. Negative & boundary cases stay silent:
  //    - 0 retries (no same-turn main-agent streaming_error retry observed)
  assert.equal(sessionErrorRecoveryHint(CLI_125_TWO_ATTEMPT_CUTOFF_ERROR, null, undefined, undefined, { streamingErrorRetries: 0 }), '');
  assert.equal(sessionErrorRecoveryHint(CLI_125_TWO_ATTEMPT_CUTOFF_ERROR, null), '');
  //    - single attempt ("stopped after 1 attempt")
  assert.equal(
    sessionErrorRecoveryHint(
      CLI_125_TWO_ATTEMPT_CUTOFF_ERROR.replace('2 attempts', '1 attempt'),
      null,
      undefined,
      undefined,
      { streamingErrorRetries: 1 },
    ),
    '',
  );
  //    - generic single retry without multi-attempt cutoff text
  assert.equal(sessionErrorRecoveryHint(STREAM_TIMEOUT_ERROR, null, undefined, undefined, { streamingErrorRetries: 1 }), '');
  assert.equal(sessionErrorRecoveryHint('Native model HTTP stream timed out', null, undefined, undefined, { streamingErrorRetries: 1 }), '');
  //    - multi-attempt cutoff with a non-timeout Last error
  assert.equal(
    sessionErrorRecoveryHint(
      'Execution failed: Failed to get response from the AI model; stopped after 2 attempts (120 seconds elapsed). Last error: service unavailable',
      null,
      undefined,
      undefined,
      { streamingErrorRetries: 1 },
    ),
    '',
  );
  //    - 4xx non-413 status code (e.g. 429)
  assert.equal(
    sessionErrorRecoveryHint(CLI_125_TWO_ATTEMPT_CUTOFF_ERROR, null, undefined, 429, { streamingErrorRetries: 1 }),
    '',
  );

  // 4. Precedence preserved: auth > 413 > request_too_large > streamingErrorRetries.
  assert.match(
    sessionErrorRecoveryHint(CLI_125_TWO_ATTEMPT_CUTOFF_ERROR, null, 'no_account', undefined, { streamingErrorRetries: 1 }),
    /\/login/,
  );
  assert.match(
    sessionErrorRecoveryHint(CLI_125_TWO_ATTEMPT_CUTOFF_ERROR, null, undefined, 413, { streamingErrorRetries: 1 }),
    /HTTP 413/,
  );
  assert.match(
    sessionErrorRecoveryHint(CLI_125_TWO_ATTEMPT_CUTOFF_ERROR, null, undefined, undefined, {
      streamingErrorRetries: 1,
      sawRequestTooLargeRetry: true,
    }),
    /request_too_large/,
  );
});

test('ConversationWorker appends /restart recovery hint for CLI 1.0.125 2-attempt slow-stream cutoff sequence', async t => {
  const f = createWorker(t);
  await f.worker.warmUp();

  // 1. Exact CLI 1.0.125 2-attempt slow-stream cutoff sequence: 1 main-turn streaming_error retry -> session.error
  await f.emit({ type: 'assistant.turn_start', data: { turnId: '30' } });
  await f.emit({
    type: 'model.call_failure',
    data: { source: 'top_level', retryAttempt: 0, durationMs: 600_016, errorMessage: 'Native model HTTP stream timed out' },
  });
  await f.emit({ type: 'assistant.turn_retry', data: { turnId: '30', model: 'claude-sonnet-4', reason: 'streaming_error' } });
  await f.emit({
    type: 'model.call_failure',
    data: { source: 'top_level', retryAttempt: 1, durationMs: 600_004, errorMessage: 'Native model HTTP stream timed out' },
  });
  await f.emit({ type: 'assistant.turn_end', data: { turnId: '30' } });
  await f.emit({
    type: 'session.error',
    data: { turnId: '30', message: CLI_125_TWO_ATTEMPT_CUTOFF_ERROR, errorType: 'query' },
  });

  assert.equal(f.replies.length, 1);
  assert.ok(f.replies[0].startsWith(`Sorry — Copilot hit an error: ${CLI_125_TWO_ATTEMPT_CUTOFF_ERROR}\n\nRecovery hint:`));
  assert.match(f.replies[0], /\/restart.*\/compact.*\/model/);
  assert.doesNotMatch(f.replies[0], /413|request_too_large/);

  // 2. Sub-agent streaming_error retry must not trigger main-turn cutoff hint.
  await f.emit({ type: 'assistant.turn_start', data: { turnId: '31' } });
  await f.emit({ type: 'assistant.turn_retry', agentId: 'sub-1', data: { turnId: '31', reason: 'streaming_error' } });
  await f.emit({ type: 'assistant.turn_retry', data: { turnId: '31', parentToolCallId: 'call-sub-1', reason: 'streaming_error' } });
  await f.emit({
    type: 'session.error',
    data: { turnId: '31', message: CLI_125_TWO_ATTEMPT_CUTOFF_ERROR, errorType: 'query' },
  });
  assert.equal(f.replies.at(-1), `Sorry — Copilot hit an error: ${CLI_125_TWO_ATTEMPT_CUTOFF_ERROR}`);
});
