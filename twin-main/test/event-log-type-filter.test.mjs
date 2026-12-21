// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import { ConversationWorker } from '../dist/agent/worker.js';
import { buildNativeSessionMessageTool } from '../dist/agent/native-session-message.js';
import { SDK_SNAPSHOT_EVENT_TYPES } from '../dist/web/sdk-event-log.js';

const parentSid = '11111111-1111-4111-8111-111111111111';
const childSid = '22222222-2222-4222-8222-222222222222';
const botCaller = { source: 'bot', actorBotId: '33333333-3333-4333-8333-333333333333' };

test('backfillSnapshotFromSdk filters eventLog.read to primary snapshot event types', async (t) => {
  const history = [
    { id: 'ev-start', type: 'session.start', data: { sessionId: 'typed-backfill', selectedModel: 'gpt-6-sol' } },
    { id: 'ev-perm', type: 'permission.requested', data: { permissionRequest: { kind: 'write', newFileContents: 'x'.repeat(1024) } } },
    { id: 'ev-hook', type: 'hook.start', data: { hookType: 'postToolUse' } },
    { id: 'ev-sub-usage', type: 'assistant.usage', agentId: 'sub-1', data: { inputTokens: 999 } },
    { id: 'ev-usage', type: 'assistant.usage', data: { inputTokens: 123, outputTokens: 45 } },
  ];
  const readCalls = [];
  const backfilled = [];
  const session = {
    sessionId: 'typed-backfill',
    rpc: {
      mode: { get: async () => 'interactive', set: async () => ({ status: 'changed', modeApplied: true }) },
      permissions: { getMode: async () => ({ mode: 'manual' }) },
      eventLog: {
        async read(params) {
          readCalls.push(params);
          const typeSet = Array.isArray(params.types) ? new Set(params.types) : null;
          const filtered = history.filter((event) => {
            if (params.agentScope === 'primary' && event.agentId) return false;
            return !typeSet || typeSet.has(event.type);
          });
          return { events: filtered, cursorStatus: 'ok', hasMore: false };
        },
      },
    },
    on: () => () => {},
    getEvents: async () => { throw new Error('unpaged getEvents must not be called'); },
    send: async () => 'msg-1',
    abort: async () => {},
    disconnect: async () => {},
  };
  const worker = new ConversationWorker({
    conversationId: 'conv-typed-backfill',
    resumeSessionId: 'typed-backfill',
    systemPrompt: 'system',
    workspaceDir: process.cwd(),
    clientFactory: async () => ({ resumeSession: async () => session }),
    onSessionId() {},
    onSdkBackfill(batch) { backfilled.push(...batch); },
    onReply: async () => {},
    log() {},
  });
  t.after(() => worker.shutdownAndWait());

  await worker.warmUp('typed-backfill');
  const deadline = Date.now() + 2_000;
  while (Date.now() < deadline && backfilled.length < 2) {
    await new Promise((resolve) => setTimeout(resolve, 10));
  }

  assert.equal(readCalls.length, 1);
  assert.equal(readCalls[0].view, 'history');
  assert.equal(readCalls[0].direction, 'forward');
  assert.equal(readCalls[0].agentScope, 'primary');
  assert.equal(readCalls[0].includeEphemeral, false);
  assert.deepEqual(readCalls[0].types, [...SDK_SNAPSHOT_EVENT_TYPES]);
  assert.deepEqual(backfilled.map((event) => event.id), ['ev-start', 'ev-usage']);
});

test('session-name restoration pages eventLog.read by tool event types, fails closed on cursor expiry, and retries cleanly', async () => {
  const replacement = '55555555-5555-4555-8555-555555555555';
  const readCalls = [];
  let expireOnce = true;
  const rawHistory = [
    { type: 'permission.requested', data: { permissionRequest: { kind: 'write', newFileContents: 'x'.repeat(2048) } } },
    { type: 'tool.execution_start', data: { toolName: 'send_session_message', toolCallId: 'old',
      arguments: { session_id: 'Target', message: 'Data' } } },
    { type: 'hook.start', data: { hookType: 'postToolUse' } },
    { type: 'tool.execution_complete', data: { toolCallId: 'old', success: true,
      result: { content: JSON.stringify({ accepted: true, sessionId: parentSid }) } } },
  ];
  const session = {
    sessionId: childSid,
    getEvents: async () => { throw new Error('unpaged session.getEvents() must not be used when eventLog.read exists'); },
    rpc: {
      management: {
        configure: async () => ({ enabled: true, scope: 'in-process', message: true, list: true }),
        list: async () => ({ sessions: [{ sessionId: replacement, name: 'Target' }] }),
        message: async () => ({ accepted: true }),
      },
      eventLog: {
        read: async (params) => {
          readCalls.push(params);
          if (expireOnce) {
            expireOnce = false;
            return { events: [], cursorStatus: 'expired', hasMore: false };
          }
          const typeSet = new Set(params.types);
          const filtered = rawHistory.filter(event => typeSet.has(event.type));
          const offset = params.cursor ? Number(params.cursor) : 0;
          const page = filtered.slice(offset, offset + 1);
          const next = offset + page.length;
          return {
            events: page,
            cursorStatus: 'ok',
            hasMore: next < filtered.length,
            ...(next < filtered.length ? { cursor: String(next) } : {}),
          };
        },
      },
    },
  };
  const tool = buildNativeSessionMessageTool({
    session: () => session, caller: () => botCaller, enabled: () => true,
    unrestricted: () => false, allowed: () => true, isAllowedTarget: () => true,
    deliver: async () => ({ accepted: true }),
  });
  const invoke = () => tool.handler(
    { session_id: 'Target', message: 'Data' },
    { sessionId: childSid, toolCallId: crypto.randomUUID() },
  );

  await assert.rejects(invoke(), /cursor expired during session-name restoration/);
  await assert.rejects(invoke(), /different session/);
  assert.equal(readCalls.length, 3);
  for (const params of readCalls) {
    assert.equal(params.view, 'history');
    assert.equal(params.direction, 'forward');
    assert.equal(params.includeEphemeral, false);
    assert.deepEqual(params.types, ['tool.execution_start', 'tool.execution_complete']);
  }
});
