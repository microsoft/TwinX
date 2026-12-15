import assert from 'node:assert/strict';
import { test } from 'node:test';
import {
  ConversationWorker,
  HIGH_CONTEXT_ERROR_TOKENS,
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
