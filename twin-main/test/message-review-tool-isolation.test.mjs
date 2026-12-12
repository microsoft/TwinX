import assert from 'node:assert/strict';
import test from 'node:test';
import { openDb, migrate } from '../dist/db.js';
import { EventsRepo } from '../dist/repo/events.js';
import { MessageReviewer, REVIEW_LIMITS, reviewSessionConfig } from '../dist/agent/message-review.js';
import { ReviewFault, publicReviewFailureText, reviewPublicFailure } from '../dist/agent/review-errors.js';

const MODEL = 'gpt-test-review';
const resolvedSystem = { content: 'BUSINESS_SYSTEM_PREFIX', contentBlocks: [{ content: 'BUSINESS_SYSTEM_PREFIX', isStatic: true }] };
const candidate = {
  direction: 'outbound',
  text: 'Draft reply text.',
  context: 'Conversation context',
  authorizationRecords: [],
};

function makeFixture({ send, acquire, compact } = {}) {
  const calls = [];
  const sessions = [];
  const auth = { isAuthenticated: true, host: 'github.com', login: 'owner' };
  const reviewer = new MessageReviewer(async () => {
    const forkId = `review-fork-${sessions.length + 1}`;
    return {
      async start() { calls.push(['start', forkId]); },
      async getAuthStatus() { return auth; },
      async listModels() { return [{ id: MODEL }]; },
      async forkSession(businessSessionId, config, source) {
        calls.push(['fork', forkId, config]);
        const listeners = [];
        const session = {
          sessionId: forkId,
          on(fn) {
            listeners.push(fn);
            return () => { const i = listeners.indexOf(fn); if (i >= 0) listeners.splice(i, 1); };
          },
          emitEvent(event) { for (const fn of [...listeners]) fn(event); },
          emit(usage) {
            for (const fn of [...listeners]) {
              fn({ id: `u-${Math.random()}`, type: 'assistant.usage', data: { ...usage, accounting: { sourceSessionId: forkId } } });
            }
          },
          rpc: {
            model: {
              async getCurrent() { return { modelId: MODEL }; },
              async switchTo() { return { modelId: MODEL, status: 'applied' }; },
            },
            history: {
              async compact() {
                if (compact) return compact(session);
                return { success: true, tokensRemoved: 10, messagesRemoved: 1 };
              },
            },
            mode: {
              async get() { return 'interactive'; },
              async set() { return { modeApplied: true, modelChanged: false }; },
            },
            tools: {
              async initializeAndValidate() {},
              async getCurrentMetadata() { return { tools: [] }; },
            },
          },
          async sendAndWait({ prompt }) {
            calls.push(['send', forkId, prompt]);
            return send(session, prompt);
          },
          async abort() { calls.push(['abort', forkId]); },
          async disconnect() { calls.push(['disconnect', forkId]); },
        };
        sessions.push(session);
        if (acquire) await acquire(session, source, config);
        return session;
      },
      async deleteSession(id) { calls.push(['delete', id]); },
      async stop() { calls.push(['stop', forkId]); return []; },
    };
  }, 5_000, async () => auth, 1_000);

  const options = {
    model: MODEL,
    businessModel: MODEL,
    businessSessionId: 'biz-session-1',
    source: {
      config: {
        sessionId: 'biz-session-1',
        model: MODEL,
        tools: { definitions: [{ name: 'inspect_file', handler() { throw new Error('blocked'); } }] },
        hooks: { handlers: {} },
        permissions: {},
      },
      auth: async () => auth,
      systemMessage: async () => resolvedSystem,
      fork: async () => 'source-fork-1',
      turn: null,
    },
  };
  return { reviewer, calls, sessions, options };
}

test('REVIEW_TOOL_ATTEMPTED isolates later drafts up to the non-resettable per-turn cap and preserves causeCode on closure', async () => {
  const controller = new AbortController();
  const seenPrompts = [];
  let sends = 0;
  let f;
  f = makeFixture({
    send: async (session, prompt) => {
      seenPrompts.push({ sessionId: session.sessionId, prompt });
      sends++;
      const forkConfig = f.calls.filter(([kind]) => kind === 'fork').at(-1)[2];
      if (sends === 2) {
        await forkConfig.hooks.handlers.onPreToolUse({ toolName: 'inspect_file', toolArgs: { path: 'SECRET_PRE_TOOL_ARG' } }, {});
        return { data: { content: '{"verdict":"pass","reason":"Model ignored denial #1."}' } };
      }
      if (sends === 4) {
        session.emitEvent({ type: 'tool.execution_start', data: { toolName: 'grep', arguments: { pattern: 'SECRET_GREP_ARG' } } });
        return { data: { content: '{"verdict":"pass","reason":"Model ignored denial #2."}' } };
      }
      if (sends === 6) {
        await forkConfig.permissions.onRequest({ kind: 'mcp', serverName: 'docs', toolName: 'read_page', url: 'https://secret.example/?k=1' }, {});
        return { data: { content: '{"verdict":"pass","reason":"Model ignored denial #3."}' } };
      }
      return { data: { content: '{"verdict":"pass","reason":"Clean pass."}' } };
    },
  });
  const scoped = {
    ...f.options,
    source: { ...f.options.source, turn: { id: 'tool-attempt-cap', signal: controller.signal } },
  };
  try {
    assert.equal(REVIEW_LIMITS.maxToolAttemptRecoveries, 2);
    assert.equal((await f.reviewer.check({ ...candidate, text: 'Draft 1.' }, scoped)).verdict, 'pass');

    const attempt1 = await f.reviewer.check({ ...candidate, text: 'Draft 2.' }, scoped);
    assert.equal(attempt1.verdict, 'check_unknown');
    assert.equal(attempt1.code, 'provider_error');
    assert.equal(attempt1.publicFailure.code, 'REVIEW_TOOL_ATTEMPTED');
    assert.equal(attempt1.technicalFailure, undefined);
    assert.deepEqual(attempt1.attemptedTools, ['inspect_file']);
    assert.match(attempt1.reason, /attempted tools: inspect_file/);
    assert.doesNotMatch(attempt1.reason, /SECRET_PRE_TOOL_ARG/);
    assert.doesNotMatch(publicReviewFailureText(attempt1.publicFailure), /inspect_file|SECRET_PRE_TOOL_ARG/);

    const draft3 = await f.reviewer.check({ ...candidate, text: 'Draft 3.' }, scoped);
    assert.equal(draft3.verdict, 'pass');
    assert.equal(f.sessions.length, 2);
    assert.notEqual(seenPrompts[2].sessionId, seenPrompts[1].sessionId);

    const attempt2 = await f.reviewer.check({ ...candidate, text: 'Draft 4.' }, scoped);
    assert.equal(attempt2.verdict, 'check_unknown');
    assert.equal(attempt2.publicFailure.code, 'REVIEW_TOOL_ATTEMPTED');
    assert.equal(attempt2.technicalFailure, undefined);
    assert.deepEqual(attempt2.attemptedTools, ['grep']);
    assert.doesNotMatch(attempt2.reason, /SECRET_GREP_ARG/);

    const draft5 = await f.reviewer.check({ ...candidate, text: 'Draft 5.' }, scoped);
    assert.equal(draft5.verdict, 'pass');
    assert.equal(f.sessions.length, 3);

    const attempt3 = await f.reviewer.check({ ...candidate, text: 'Draft 6.' }, scoped);
    assert.equal(attempt3.verdict, 'check_unknown');
    assert.equal(attempt3.publicFailure.code, 'REVIEW_TOOL_ATTEMPTED');
    assert.equal(attempt3.technicalFailure, undefined);
    assert.deepEqual(attempt3.attemptedTools, ['docs/read_page']);
    assert.doesNotMatch(attempt3.reason, /secret\.example/);

    const blocked = await f.reviewer.check({ ...candidate, text: 'Draft 7.' }, scoped);
    assert.equal(blocked.verdict, 'check_unknown');
    assert.equal(blocked.code, 'provider_error');
    assert.equal(blocked.technicalFailure, undefined);
    assert.equal(blocked.attemptedTools, undefined);
    assert.equal(blocked.publicFailure.code, 'REVIEW_TURN_CLOSED');
    assert.equal(blocked.publicFailure.causeCode, 'REVIEW_TOOL_ATTEMPTED');
    const publicText = publicReviewFailureText(blocked.publicFailure);
    assert.match(publicText, /Error code: REVIEW_TURN_CLOSED/);
    assert.match(publicText, /Originating error code: REVIEW_TOOL_ATTEMPTED/);
    assert.doesNotMatch(publicText, /docs\/read_page|secret\.example/);
    assert.match(blocked.reason, /REVIEW_TOOL_ATTEMPTED/);
    assert.match(blocked.reason, new RegExp(attempt3.attemptId));
    assert.match(blocked.reason, /attempted tools: docs\/read_page/);
    assert.equal(f.sessions.length, 3);
    assert.equal(sends, 6);

    await f.reviewer.drainCleanup();
    for (const session of f.sessions) {
      assert.ok(f.calls.some(([kind, id]) => kind === 'delete' && id === session.sessionId));
    }
  } finally {
    controller.abort();
    await f.reviewer.shutdown();
  }
});

test('pre-send, model-mismatch, and compaction tool attempts close the turn immediately with 0 recoveries', async () => {
  // 1. Pre-send tool attempt during fork/isolation
  {
    const controller = new AbortController();
    const f = makeFixture({
      acquire: async (_session, _source, config) => {
        await config.hooks.handlers.onPreToolUse({ toolName: 'powershell' }, {});
      },
      send: async () => ({ data: { content: '{"verdict":"pass","reason":"never"}' } }),
    });
    const scoped = { ...f.options, source: { ...f.options.source, turn: { id: 'pre-send', signal: controller.signal } } };
    try {
      const first = await f.reviewer.check(candidate, scoped);
      assert.equal(first.publicFailure.code, 'REVIEW_TURN_CONTEXT_CHANGED');
      assert.equal(first.technicalFailure, undefined);
      const second = await f.reviewer.check({ ...candidate, text: 'Later.' }, scoped);
      assert.equal(second.publicFailure.code, 'REVIEW_TURN_CLOSED');
      assert.equal(second.publicFailure.causeCode, 'REVIEW_TURN_CONTEXT_CHANGED');
      assert.equal(f.sessions.length, 1);
      assert.equal(f.calls.filter(([kind]) => kind === 'send').length, 0);
    } finally { controller.abort(); await f.reviewer.shutdown(); }
  }

  // 2. Combined tool + model mismatch during model_response
  {
    const controller = new AbortController();
    const f = makeFixture({
      send: async session => {
        session.emitEvent({ type: 'tool.execution_start', data: { toolName: 'view' } });
        session.emit({ model: 'unexpected-model' });
        return { data: { content: '{"verdict":"pass","reason":"ok"}' } };
      },
    });
    const scoped = { ...f.options, source: { ...f.options.source, turn: { id: 'tool-model', signal: controller.signal } } };
    try {
      const first = await f.reviewer.check(candidate, scoped);
      assert.equal(first.publicFailure.code, 'REVIEW_MODEL_SELECTION_CHANGED');
      const second = await f.reviewer.check({ ...candidate, text: 'Later.' }, scoped);
      assert.equal(second.publicFailure.code, 'REVIEW_TURN_CLOSED');
      assert.equal(second.publicFailure.causeCode, 'REVIEW_MODEL_SELECTION_CHANGED');
      assert.equal(f.sessions.length, 1);
    } finally { controller.abort(); await f.reviewer.shutdown(); }
  }

  // 3. Tool attempt during context_compaction + non-guard compaction RPC throw
  {
    const controller = new AbortController();
    const f = makeFixture({
      send: async () => {
        throw Object.assign(
          new Error("Request exceeds the model's prompt budget after reserving output (120000 tokens; limit 100000)"),
          { code: -32603 },
        );
      },
      compact: async session => {
        session.emitEvent({ type: 'tool.execution_start', data: { toolName: 'powershell' } });
        throw new Error('Synthetic compaction RPC failure.');
      },
    });
    const scoped = { ...f.options, source: { ...f.options.source, turn: { id: 'compact-tool', signal: controller.signal } } };
    try {
      const first = await f.reviewer.check(candidate, scoped);
      assert.equal(first.publicFailure.code, 'REVIEW_TURN_CONTEXT_CHANGED');
      assert.equal(first.technicalFailure, undefined);
      const second = await f.reviewer.check({ ...candidate, text: 'Later.' }, scoped);
      assert.equal(second.publicFailure.code, 'REVIEW_TURN_CLOSED');
      assert.equal(second.publicFailure.causeCode, 'REVIEW_TURN_CONTEXT_CHANGED');
      assert.equal(f.sessions.length, 1);
    } finally { controller.abort(); await f.reviewer.shutdown(); }
  }
});

test('review tool guards sanitize names, EventsRepo persists attemptedTools, and reviewPublicFailure validates causeCode', async () => {
  const attempts = [];
  const source = {
    sessionId: 'parent',
    systemMessage: { mode: 'append', content: 'SENTINEL' },
    tools: { definitions: [{ name: 'write_file', handler() { throw new Error('never'); } }] },
    hooks: { handlers: {} },
    permissions: {},
    interaction: { onUserInputRequest() { throw new Error('never'); } },
  };
  const config = reviewSessionConfig(source, MODEL, attempt => attempts.push(attempt), resolvedSystem);
  await config.tools.definitions[0].handler({ secret: 'DO_NOT_LOG' }, { toolName: 'write_file' });
  await config.hooks.handlers.onPreToolUse({ toolName: 'ghp_secretToken123456', toolArgs: { cmd: 'SECRET_CMD' } }, {});
  await config.permissions.onRequest({ kind: 'shell', fullCommandText: 'SECRET_SHELL_CMD' }, {});
  await config.permissions.onRequest({ kind: 'url', url: 'https://secret.example/token' }, {});
  await config.interaction.onUserInputRequest({ question: 'SECRET_QUESTION' }, {});
  assert.deepEqual(attempts, [
    { source: 'tool_handler', toolName: 'write_file' },
    { source: 'pre_tool_use', toolName: undefined },
    { source: 'permission_request', toolName: 'permission:shell' },
    { source: 'permission_request', toolName: 'permission:url' },
    { source: 'user_input_request', toolName: 'user_input_request' },
  ]);
  assert.doesNotMatch(JSON.stringify(attempts), /DO_NOT_LOG|ghp_|SECRET_/);

  const valid = reviewPublicFailure(new ReviewFault('REVIEW_TURN_CLOSED'), {
    stage: 'review_validation', causeCode: 'REVIEW_TOOL_ATTEMPTED',
  });
  assert.equal(valid.causeCode, 'REVIEW_TOOL_ATTEMPTED');
  assert.match(publicReviewFailureText(valid), /Originating error code: REVIEW_TOOL_ATTEMPTED/);
  assert.equal(reviewPublicFailure(new ReviewFault('REVIEW_TURN_CLOSED'), {
    stage: 'review_validation', causeCode: 'REVIEW_TURN_CLOSED',
  }).causeCode, undefined);
  assert.equal(reviewPublicFailure(new ReviewFault('REVIEW_TURN_CLOSED'), {
    stage: 'review_validation', causeCode: 'ARBITRARY_PROVIDER_SECRET',
  }).causeCode, undefined);

  const db = openDb(':memory:');
  migrate(db);
  try {
    const events = new EventsRepo(db);
    const row = events.append({
      conversationId: 'conv-check', source: 'system', actorKind: 'system', actorName: 'Review',
      kind: 'messageCheck', text: 'check', raw: { messageCheck: {} }, fedToModel: 0,
    });
    events.finishMessageCheck(row.id, {
      verdict: 'check_unknown', code: 'provider_error', reason: 'blocked',
      attemptedTools: ['inspect_file'],
    });
    const stored = JSON.parse(events.get(row.id).rawJson);
    assert.deepEqual(stored.messageCheck.attemptedTools, ['inspect_file']);
  } finally {
    db.close();
  }
});
