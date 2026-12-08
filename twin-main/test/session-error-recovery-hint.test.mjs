import assert from 'node:assert/strict';
import { test } from 'node:test';
import {
  ConversationWorker,
  HIGH_CONTEXT_ERROR_TOKENS,
  sessionErrorRecoveryHint,
} from '../dist/agent/worker.js';

const NO_RESPONSE_ERROR = 'No response was returned. Send your message again to retry.';

function createWorker(t) {
  let emit;
  const replies = [];
  const session = {
    sessionId: 'sess-recovery-hint',
    on: cb => { emit = cb; return () => {}; },
    getEvents: async () => [],
    send: async () => {},
    abort: async () => {},
    disconnect: async () => {},
    rpc: {},
  };
  const worker = new ConversationWorker({
    conversationId: 'conv-recovery-hint',
    systemPrompt: 'system',
    workspaceDir: process.cwd(),
    sessionFactory: async () => session,
    onSessionId() {},
    onReply: async text => { replies.push(text); },
  });
  t.after(() => worker.shutdownAndWait());
  return {
    worker,
    replies,
    emit: async event => {
      emit(event);
      await worker.managedEventTail;
      await new Promise(resolve => setImmediate(resolve));
    },
  };
}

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
