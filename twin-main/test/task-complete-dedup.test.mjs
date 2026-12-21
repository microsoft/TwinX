// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { ConversationWorker } from '../dist/agent/worker.js';

function fakeSession(id) {
  const listeners = new Set();
  const sendWaiters = [];
  let mode = 'interactive', permissionMode = 'manual';
  return {
    sessionId: id, sends: [], aborts: 0, disconnects: 0,
    send: async function(input) {
      this.sends.push(input);
      while (sendWaiters.length) sendWaiters.shift()();
      return `message-${this.sends.length}`;
    },
    waitForSend: function(count) {
      if (this.sends.length >= count) return Promise.resolve();
      return new Promise(resolve => {
        const check = () => {
          if (this.sends.length >= count) resolve();
          else sendWaiters.push(check);
        };
        sendWaiters.push(check);
      });
    },
    on: callback => { listeners.add(callback); return () => { listeners.delete(callback); }; },
    emit: event => { for (const callback of [...listeners]) callback(event); },
    getEvents: async () => [],
    abort: async function() { this.aborts++; },
    disconnect: async function() { this.disconnects++; },
    rpc: {
      mode: {
        set: async params => { mode = params.mode; return { status: 'changed', modeApplied: true, modelChanged: false }; },
        get: async () => mode,
      },
      permissions: {
        setMode: async params => { permissionMode = params.mode; return { success: true, mode: permissionMode }; },
        getMode: async () => ({ mode: permissionMode }),
      },
    },
  };
}

function waitForCount(arr, count) {
  return new Promise((resolve, reject) => {
    const deadline = Date.now() + 5000;
    const poll = () => {
      if (arr.length >= count) return resolve();
      if (Date.now() > deadline) return reject(new Error(`Timed out waiting for length ${count}, got ${arr.length}`));
      setTimeout(poll, 5);
    };
    poll();
  });
}

test('same-step explicit reply in task_complete summary after assistant reply is suppressed even when wording differs', async () => {
  const session = fakeSession('suppress-same-step-reply'), replies = [], completed = [];
  let stopHook;
  const worker = new ConversationWorker({
    conversationId: 'fixture', workspaceDir: process.cwd(), systemPrompt: 'fixture', agentMode: 'autopilot',
    clientFactory: async () => ({
      createSession: async cfg => {
        stopHook = cfg.hooks?.handlers?.onAgentStop;
        return session;
      },
    }),
    outboundRetry: {
      enabled: () => true,
      reset() {},
      cancel() {},
      stop: async () => ({}),
    },
    onSessionId() {}, onReply: async text => { replies.push(text); },
    onTurnComplete: ids => completed.push(ids), log() {},
  });
  try {
    worker.pushUserTurn('q1', { originEventId: 'q1' });
    await session.waitForSend(1);
    session.emit({ type: 'user.message', data: { messageId: 'm1', content: 'q1' } });
    const assistantContent = '<reply>Update deployed (result: "ok")</reply>\n<task_complete>Wait—put reply inside summary!</task_complete>';
    session.emit({
      type: 'assistant.message',
      data: {
        content: assistantContent,
        toolRequests: [{ toolCallId: 'tc-call-1', name: 'task_complete' }],
      },
    });
    session.emit({
      type: 'session.task_complete',
      id: 'tc-1',
      data: { summary: '<reply>Update deployed (result: "ok", active now)</reply>' },
    });
    const decision = await stopHook({}, { sessionId: session.sessionId });
    assert.deepEqual(decision, {});
    session.emit({ type: 'session.autopilot_stopped', data: { requestId: 'message-1', reason: 'task_complete' } });
    await waitForCount(completed, 1);
    assert.deepEqual(replies, [assistantContent]);
    assert.deepEqual(completed, [['q1']]);
  } finally { await worker.shutdownAndWait(); }
});

test('Autopilot delivers a standalone edit before idle and suppresses a duplicate same-step edit', async t => {
  const session = fakeSession('edit-completion'), replies = [], completed = [];
  const worker = new ConversationWorker({
    conversationId: 'fixture', workspaceDir: process.cwd(), systemPrompt: 'fixture', agentMode: 'autopilot',
    getMessageEditingEnabled: () => true,
    clientFactory: async () => ({ createSession: async () => session }),
    onSessionId() {}, onReply: async text => { replies.push(text); },
    onTurnComplete: ids => completed.push(ids), log() {},
  });
  t.after(() => worker.shutdownAndWait());
  const first = '<edit ref="status">Investigating</edit>';
  const second = '<edit ref="status">Resolved</edit>';
  worker.pushUserTurn('Update', { originEventId: 'q1' });
  await session.waitForSend(1);
  session.emit({ type: 'session.task_complete', id: 'tc-1', data: { summary: first } });
  await waitForCount(replies, 1);
  session.emit({ type: 'session.autopilot_stopped', data: { requestId: 'message-1', reason: 'task_complete' } });
  await waitForCount(completed, 1);
  worker.pushUserTurn('Resolve', { originEventId: 'q2' });
  await session.waitForSend(2);
  session.emit({ type: 'assistant.message', data: {
    content: second, toolRequests: [{ toolCallId: 'tc-call-2', name: 'task_complete' }],
  } });
  session.emit({ type: 'session.task_complete', id: 'tc-2', data: { summary: '<edit ref="status">Resolved!</edit>' } });
  session.emit({ type: 'session.autopilot_stopped', data: { requestId: 'message-2', reason: 'task_complete' } });
  await waitForCount(completed, 2);
  assert.deepEqual(replies, [first, second]);
});

test('multi-step progress reply with tool calls and same-step silent+reply still deliver task_complete reply', async () => {
  const session = fakeSession('preserve-legit-task-complete-reply'), replies = [], completed = [];
  const worker = new ConversationWorker({
    conversationId: 'fixture', workspaceDir: process.cwd(), systemPrompt: 'fixture', agentMode: 'autopilot',
    clientFactory: async () => ({ createSession: async () => session }),
    onSessionId() {}, onReply: async text => { replies.push(text); },
    onTurnComplete: ids => completed.push(ids), log() {},
  });
  try {
    // 1. Progress <reply> paired with a non-task_complete tool call, then later empty assistant.message + task_complete(<reply>).
    worker.pushUserTurn('q1', { originEventId: 'q1' });
    await session.waitForSend(1);
    session.emit({
      type: 'assistant.message',
      data: { content: '<reply>Checking status...</reply>', toolRequests: [{ toolCallId: 'sh-1', name: 'powershell' }] },
    });
    session.emit({
      type: 'assistant.message',
      data: { content: '', toolRequests: [{ toolCallId: 'tc-call-1', name: 'task_complete' }] },
    });
    session.emit({ type: 'session.task_complete', id: 'tc-1', data: { summary: '<reply>Check complete.</reply>' } });
    session.emit({ type: 'session.autopilot_stopped', data: { requestId: 'message-1', reason: 'task_complete' } });
    await waitForCount(completed, 1);
    assert.deepEqual(replies, ['<reply>Checking status...</reply>', '<reply>Check complete.</reply>']);

    // 2. Same-step <silent/> + task_complete(<reply>) must still deliver the explicit <reply>.
    worker.pushUserTurn('q2', { originEventId: 'q2' });
    await session.waitForSend(2);
    session.emit({
      type: 'assistant.message',
      data: { content: '<silent/>', toolRequests: [{ toolCallId: 'tc-call-2', name: 'task_complete' }] },
    });
    session.emit({ type: 'session.task_complete', id: 'tc-2', data: { summary: '<reply>Explicit final reply.</reply>' } });
    session.emit({ type: 'session.autopilot_stopped', data: { requestId: 'message-2', reason: 'task_complete' } });
    await waitForCount(completed, 2);
    assert.deepEqual(replies, ['<reply>Checking status...</reply>', '<reply>Check complete.</reply>', '<silent/>', '<reply>Explicit final reply.</reply>']);

    // 3. Rejected same-step task_complete followed by a fresh empty assistant.message + task_complete(<reply>) still delivers.
    worker.pushUserTurn('q3', { originEventId: 'q3' });
    await session.waitForSend(3);
    session.emit({
      type: 'assistant.message',
      data: { content: '<reply>Initial note.</reply>', toolRequests: [{ toolCallId: 'tc-call-3a', name: 'task_complete' }] },
    });
    session.emit({ type: 'session.task_complete', id: 'tc-3a', data: { success: false, summary: '<reply>Rejected</reply>' } });
    session.emit({
      type: 'assistant.message',
      data: { content: '', toolRequests: [{ toolCallId: 'tc-call-3b', name: 'task_complete' }] },
    });
    session.emit({ type: 'session.task_complete', id: 'tc-3b', data: { summary: '<reply>Final reply after retry.</reply>' } });
    session.emit({ type: 'session.autopilot_stopped', data: { requestId: 'message-3', reason: 'task_complete' } });
    await waitForCount(completed, 3);
    assert.deepEqual(replies, [
      '<reply>Checking status...</reply>', '<reply>Check complete.</reply>',
      '<silent/>', '<reply>Explicit final reply.</reply>',
      '<reply>Initial note.</reply>', '<reply>Final reply after retry.</reply>',
    ]);
  } finally { await worker.shutdownAndWait(); }
});
