// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { runInNewContext } from 'node:vm';
import {
  existsSync,
  mkdirSync,
  mkdtempSync,
  readdirSync,
  readFileSync,
  rmSync,
  statSync,
  utimesSync,
  writeFileSync,
} from 'node:fs';
import { dirname, join } from 'node:path';
import { tmpdir } from 'node:os';
import { configureRepoDataDir, REPO_DATA_DIR } from '../dist/config.js';
import { configureLogDir, flushLogs } from '../dist/log.js';
import { ConversationWorker } from '../dist/agent/worker.js';
import { applyEventToSnapshot, emptySnapshot, SdkEventLog, SDK_EVENT_LOG_LIMITS } from '../dist/web/sdk-event-log.js';
import { SseBroker } from '../dist/web/sse-broker.js';

test('Snapshot MCP status reducer updates diagnostic pairs across transitions', () => {
  const snapshot = emptySnapshot('conv-mcp');
  const update = (data) => applyEventToSnapshot(snapshot, {
    type: 'session.mcp_server_status_changed', data,
  });
  update({ serverName: 'new', status: 'failed', error: 'first', errorClassification: 'connection' });
  const server = snapshot.mcpServers[0];
  assert.equal(server.error, 'first');
  assert.equal(server.errorClassification, 'connection');
  update({ serverName: 'new', status: 'failed' });
  assert.equal(server.error, 'first');
  assert.equal(server.errorClassification, 'connection');
  // Non-string/empty fields are ignored safely without throwing or clearing retained diagnostics.
  update({ serverName: 'new', status: 'failed', error: null, errorClassification: '' });
  assert.equal(server.error, 'first');
  assert.equal(server.errorClassification, 'connection');
  // New error without classification clears stale classification.
  update({ serverName: 'new', status: 'failed', error: 'second' });
  assert.equal(server.error, 'second');
  assert.equal(server.errorClassification, undefined);
  // New classification without error clears stale error.
  update({ serverName: 'new', status: 'failed', errorClassification: 'timeout' });
  assert.equal(server.error, undefined);
  assert.equal(server.errorClassification, 'timeout');
  // Direct snapshot application redacts credentials in both error and errorClassification.
  update({
    serverName: 'new',
    status: 'failed',
    error: 'Auth failed: Bearer direct-secret-1',
    errorClassification: 'Bearer direct-secret-2',
  });
  assert.ok(server.error.includes('[redacted credential]'));
  assert.ok(!server.error.includes('direct-secret-1'));
  assert.ok(server.errorClassification.includes('[redacted credential]'));
  assert.ok(!server.errorClassification.includes('direct-secret-2'));
  // Recovery clears both fields even if stray failure fields are present.
  update({ serverName: 'new', status: 'connected', error: 'stale', errorClassification: 'timeout' });
  assert.equal(server.status, 'connected');
  assert.equal(server.error, undefined);
  assert.equal(server.errorClassification, undefined);
  // Newly discovered connected server ignores stray failure fields.
  update({ serverName: 'healthy', status: 'connected', error: 'ignored', errorClassification: 'ignored' });
  const healthy = snapshot.mcpServers.find((s) => s.name === 'healthy');
  assert.equal(healthy.status, 'connected');
  assert.equal(healthy.error, undefined);
  assert.equal(healthy.errorClassification, undefined);

  // Initial mcp_servers_loaded snapshots also redact credentials in failure diagnostics.
  applyEventToSnapshot(snapshot, {
    type: 'session.mcp_servers_loaded',
    data: {
      servers: [
        {
          name: 'loaded',
          status: 'failed',
          error: 'Auth failed: Bearer loaded-secret-1',
          errorClassification: 'Bearer loaded-secret-2',
        },
        { name: 'clean', status: 'connected', error: '', errorClassification: null },
      ],
    },
  });
  const loaded = snapshot.mcpServers.find((s) => s.name === 'loaded');
  assert.ok(loaded.error.includes('[redacted credential]'));
  assert.ok(!loaded.error.includes('loaded-secret-1'));
  assert.ok(loaded.errorClassification.includes('[redacted credential]'));
  assert.ok(!loaded.errorClassification.includes('loaded-secret-2'));
  const clean = snapshot.mcpServers.find((s) => s.name === 'clean');
  assert.equal(clean.error, undefined);
  assert.equal(clean.errorClassification, undefined);
});

test('Live MCP status reducer matches snapshot reducer across transitions', () => {
  const appJs = readFileSync(new URL('../src/web/static/app.js', import.meta.url), 'utf8');
  const start = appJs.indexOf('  function reduceSnapshot(msg) {');
  const end = appJs.indexOf('  function onSdkMessage(msg) {', start);
  assert.ok(start >= 0 && end > start, 'expected live reducer and following handler');
  const sdkSnapshot = { mcpServers: [] };
  const snapshot = emptySnapshot('conv-mcp-parity');
  const reduceSnapshot = runInNewContext(appJs.slice(start, end) + '\nreduceSnapshot;', { sdkSnapshot });
  const events = [
    {
      type: 'session.mcp_servers_loaded',
      data: {
        servers: [
          { name: 'init', status: 'failed', error: 'boot failed', errorClassification: 401 },
          { name: 'empty', status: 'connected', error: '', errorClassification: null },
        ],
      },
    },
    { type: 'session.mcp_server_status_changed', data: { serverName: 'new', status: 'failed', error: 'first', errorClassification: 'connection' } },
    { type: 'session.mcp_server_status_changed', data: { serverName: 'new', status: 'failed' } },
    { type: 'session.mcp_server_status_changed', data: { serverName: 'new', status: 'failed', error: null, errorClassification: '' } },
    { type: 'session.mcp_server_status_changed', data: { serverName: 'new', status: 'failed', error: 'second' } },
    { type: 'session.mcp_server_status_changed', data: { serverName: 'new', status: 'failed', errorClassification: 'timeout' } },
    { type: 'session.mcp_server_status_changed', data: { serverName: 'new', status: 'failed', error: 'third', errorClassification: 'authentication' } },
    { type: 'session.mcp_server_status_changed', data: { serverName: 'new', status: 'connected', error: 'stale', errorClassification: 'authentication' } },
    { type: 'session.mcp_server_status_changed', data: { serverName: 'healthy', status: 'connected', error: 'ignored', errorClassification: 'ignored' } },
  ];

  for (const event of events) {
    assert.equal(reduceSnapshot(event), true);
    applyEventToSnapshot(snapshot, event);
    assert.deepEqual(structuredClone(sdkSnapshot.mcpServers), snapshot.mcpServers);
  }
});
function utcDayOffset(daysAgo) {
  return new Date(Date.now() - daysAgo * 86_400_000).toISOString().slice(0, 10);
}

function withTempDataDir(t) {
  const previous = REPO_DATA_DIR;
  const dir = mkdtempSync(join(tmpdir(), 'twin-sdk-retention-'));
  configureRepoDataDir(dir);
  t.after(() => {
    configureRepoDataDir(previous);
    rmSync(dir, { recursive: true, force: true });
  });
  return dir;
}

function makeFakeSession() {
  const handlers = new Set();
  return {
    sessionId: 'sdk-shell-output-test',
    rpc: {
      mode: { get: async () => 'interactive', set: async () => ({ status: 'changed', modeApplied: true }) },
      permissions: { getMode: async () => ({ mode: 'manual' }) },
    },
    on(callback) {
      handlers.add(callback);
      return () => { handlers.delete(callback); };
    },
    send() { return Promise.resolve('sdk-msg-1'); },
    getEvents() { return Promise.resolve([]); },
    abort() { return Promise.resolve(); },
    disconnect() { return Promise.resolve(); },
    emit(event) {
      for (const handler of [...handlers]) handler(event);
    },
  };
}

test('worker filters tool.shell_output from structured sdk event logs while preserving live SSE forwarding', async t => {
  const logDir = mkdtempSync(join(tmpdir(), 'twin-2167-worker-'));
  configureLogDir(logDir);
  t.after(async () => {
    await flushLogs();
    configureLogDir(join(process.cwd(), 'data', 'logs'));
    rmSync(logDir, { recursive: true, force: true });
  });

  const session = makeFakeSession();
  const forwarded = [];
  const worker = new ConversationWorker({
    conversationId: 'conv-shell-output',
    workspaceDir: process.cwd(),
    systemPrompt: 'test prompt',
    model: 'test-model',
    sessionFactory: async () => session,
    onSessionId: () => {},
    onSdkMessage: (ev) => forwarded.push(ev.type),
    onReply: async () => {},
  });
  t.after(() => worker.shutdownAndWait());

  await worker.warmUp();
  session.emit({ type: 'tool.execution_start', data: { toolCallId: 'c1', toolName: 'powershell' } });
  for (let i = 0; i < 20; i++) {
    session.emit({ type: 'tool.shell_output', data: { toolCallId: 'c1', text: `chunk-${i}\n` } });
  }
  session.emit({ type: 'tool.execution_complete', data: { toolCallId: 'c1', success: true } });

  for (let i = 0; i < 6; i++) await new Promise(r => setTimeout(r, 0));
  await flushLogs();

  assert.equal(forwarded.filter(type => type === 'tool.shell_output').length, 20,
    'live SSE debug callback must still receive all tool.shell_output frames');

  const logFiles = readdirSync(logDir).filter(f => f.endsWith('.jsonl'));
  const rows = logFiles.flatMap(f =>
    readFileSync(join(logDir, f), 'utf8').trim().split('\n').filter(Boolean).map(line => JSON.parse(line)),
  );
  const sdkEventTypes = rows.filter(r => r.msg === 'sdk event').map(r => r.type);
  assert.ok(!sdkEventTypes.includes('tool.shell_output'),
    'tool.shell_output must not flood structured sdk event logs');
  assert.ok(sdkEventTypes.includes('tool.execution_start'),
    'normal tool lifecycle events must still be logged');
  assert.ok(sdkEventTypes.includes('tool.execution_complete'),
    'normal tool completion events must still be logged');
});

test('SdkEventLog skips raw tool.shell_output persistence while retaining lifecycle events and snapshots', async t => {
  const dir = withTempDataDir(t);
  const sdkLog = new SdkEventLog();
  t.after(() => sdkLog.close());

  for (let i = 0; i < 100; i++) {
    sdkLog.append('conv-a', { type: 'tool.shell_output', data: { text: 'noisy build output '.repeat(200) } });
  }
  await sdkLog.close();
  assert.equal(existsSync(join(dir, 'sdk-events', 'conv-a')), false,
    'tool.shell_output bursts alone must not create sdk-events files or directories');

  sdkLog.append('conv-a', {
    id: 'start-1',
    type: 'tool.execution_start',
    data: { toolCallId: 'call-1', toolName: 'powershell' },
  });
  sdkLog.append('conv-a', {
    id: 'done-1',
    type: 'tool.execution_complete',
    data: { toolCallId: 'call-1', success: true },
  });
  const page = await sdkLog.readEventPage('conv-a');
  assert.deepEqual(page.items.map(item => item.event.type), ['tool.execution_complete', 'tool.execution_start']);
  const snap = sdkLog.getSnapshot('conv-a');
  assert.equal(snap.recentTools.length, 1);
  assert.equal(snap.recentTools[0].toolCallId, 'call-1');
  assert.equal(snap.recentTools[0].success, true);
});

test('SdkEventLog retains MCP failure diagnostics, clears them on recovery, and redacts credentials', async t => {
  withTempDataDir(t);
  const sdkLog = new SdkEventLog();
  t.after(() => sdkLog.close());

  const conversationId = 'conv-mcp';

  sdkLog.append(conversationId, {
    type: 'session.mcp_server_status_changed',
    data: {
      serverName: 'github',
      status: 'failed',
      error: 'Authentication failed: Bearer abc123-secret',
      errorClassification: 'authentication',
    },
  });

  let snap = sdkLog.getSnapshot(conversationId);
  let server = snap.mcpServers.find(s => s.name === 'github');

  assert.equal(server.status, 'failed');
  assert.equal(server.errorClassification, 'authentication');
  assert.ok(server.error.includes('[redacted credential]'));
  assert.ok(!server.error.includes('abc123-secret'));

  // A subsequent failure without new diagnostics must retain existing details.
  sdkLog.append(conversationId, {
    type: 'session.mcp_server_status_changed',
    data: {
      serverName: 'github',
      status: 'failed',
    },
  });

  snap = sdkLog.getSnapshot(conversationId);
  server = snap.mcpServers.find(s => s.name === 'github');

  assert.equal(server.errorClassification, 'authentication');
  assert.ok(server.error.includes('[redacted credential]'));

  // Recovery must clear stale diagnostics.
  sdkLog.append(conversationId, {
    type: 'session.mcp_server_status_changed',
    data: {
      serverName: 'github',
      status: 'connected',
    },
  });

  snap = sdkLog.getSnapshot(conversationId);
  server = snap.mcpServers.find(s => s.name === 'github');

  assert.equal(server.status, 'connected');
  assert.equal(server.error, undefined);
  assert.equal(server.errorClassification, undefined);

  // Newly discovered servers must also retain failure diagnostics.
  sdkLog.append(conversationId, {
    type: 'session.mcp_server_status_changed',
    data: {
      serverName: 'new-server',
      status: 'failed',
      error: 'Connection refused',
      errorClassification: 'connection',
    },
  });

  snap = sdkLog.getSnapshot(conversationId);
  server = snap.mcpServers.find(s => s.name === 'new-server');

  assert.equal(server.status, 'failed');
  assert.equal(server.error, 'Connection refused');
  assert.equal(server.errorClassification, 'connection');
});

test('SdkEventLog enforces per-record and per-file byte limits with valid JSONL tail-trimming', async t => {
  withTempDataDir(t);
  const sdkLog = new SdkEventLog({
    recordBytes: 1024,
    fileBytes: 3072,
    conversationBytes: 8192,
    totalBytes: 16384,
  });
  t.after(() => sdkLog.close());

  const secret = 'ghp_' + '9'.repeat(36);
  sdkLog.append('conv-trim', {
    id: 'huge-1',
    type: 'tool.execution_complete',
    data: { output: `Bearer ${secret} ` + '🙂'.repeat(5000) },
  });
  for (let i = 0; i < 40; i++) {
    sdkLog.append('conv-trim', {
      id: `evt-${i}`,
      type: 'assistant.message',
      data: { content: `msg-${i}-` + 'a'.repeat(180) },
    });
  }
  await sdkLog.close();

  const today = utcDayOffset(0);
  const filePath = sdkLog.filePath('conv-trim', today);
  const size = statSync(filePath).size;
  assert.ok(size > 0 && size <= 3072, `expected active file <= 3072 bytes, got ${size}`);

  const raw = readFileSync(filePath, 'utf8');
  assert.ok(!raw.includes(secret), 'truncated record must remain redacted');
  assert.ok(raw.endsWith('\n'), 'trimmed file must end on a complete JSONL newline');
  const parsed = raw.trim().split('\n').map(line => JSON.parse(line));
  assert.ok(parsed.every(row => Buffer.byteLength(JSON.stringify(row) + '\n', 'utf8') <= 1024));
  assert.equal(parsed.at(-1).event.id, 'evt-39', 'newest events must be preserved after tail-trim');
});

test('SdkEventLog pruneNow enforces age, per-file, per-conversation and total budgets while protecting _snapshot.json', async t => {
  const dir = withTempDataDir(t);
  const sdkLog = new SdkEventLog({
    fileBytes: 2048,
    conversationBytes: 4096,
    totalBytes: 6144,
    retentionDays: 7,
  });
  t.after(() => sdkLog.close());

  const writeDay = (conv, day, lineCount, payloadChar, mtimeOffsetSec = 0) => {
    const file = sdkLog.filePath(conv, day);
    mkdirSync(dirname(file), { recursive: true });
    let content = '';
    for (let i = 0; i < lineCount; i++) {
      content += JSON.stringify({
        wallTime: `${day}T00:00:00.000Z`,
        event: { id: `${conv}-${day}-${i}`, type: 'assistant.message', data: { text: payloadChar.repeat(120) } },
      }) + '\n';
    }
    writeFileSync(file, content, 'utf8');
    const when = new Date(Date.now() - mtimeOffsetSec * 1000);
    utimesSync(file, when, when);
    return file;
  };

  // Conversation 1: expired file, oversized pre-existing file, recent files, _snapshot.json, and unrelated file.
  // Each 8-line day file is ~1.7 KiB (< fileBytes 2048), so only oversizedToday exceeds fileBytes,
  // while conv-1's 4 non-expired files exceed conversationBytes (4096) and conv-2/conv-3 push total > totalBytes (6144).
  const expiredFile = writeDay('conv-1', utcDayOffset(20), 8, 'e', 20 * 86400);
  const oversizedToday = writeDay('conv-1', utcDayOffset(0), 30, 't', 10); // > 6 KiB (> fileBytes 2048)
  const day2 = writeDay('conv-1', utcDayOffset(2), 8, 'b', 2 * 86400);
  const day3 = writeDay('conv-1', utcDayOffset(3), 8, 'c', 3 * 86400);
  const day4 = writeDay('conv-1', utcDayOffset(4), 8, 'd', 4 * 86400);
  const snap1Path = join(dirname(oversizedToday), '_snapshot.json');
  const snap1Body = JSON.stringify({ conversationId: 'conv-1', model: 'gpt-5', totalEvents: 99 });
  writeFileSync(snap1Path, snap1Body, 'utf8');
  const keepOtherPath = join(dirname(oversizedToday), 'notes.txt');
  writeFileSync(keepOtherPath, 'keep-me', 'utf8');

  // Conversation 2 & 3: push aggregate total over totalBytes (6144).
  const c2Old = writeDay('conv-2', utcDayOffset(5), 8, 'x', 5 * 86400);
  const c2Recent = writeDay('conv-2', utcDayOffset(1), 8, 'y', 1 * 86400);
  const snap2Path = join(dirname(c2Recent), '_snapshot.json');
  writeFileSync(snap2Path, JSON.stringify({ conversationId: 'conv-2', model: 'gemini' }), 'utf8');
  const c3Recent = writeDay('conv-3', utcDayOffset(1), 8, 'z', 1800);

  const summary = await sdkLog.pruneNow();
  assert.ok(summary.removedFiles > 0, 'expected expired/excess files removed');
  assert.equal(summary.trimmedFiles, 1, 'expected oversized pre-existing today file tail-trimmed');
  assert.ok(summary.remainingBytes <= 6144, `expected total <= 6144, got ${summary.remainingBytes}`);

  // Age expiration enforced.
  assert.equal(existsSync(expiredFile), false, 'file older than retentionDays must be removed');
  // Pre-existing oversized today file was tail-trimmed, not deleted, and remains valid JSONL.
  assert.equal(existsSync(oversizedToday), true, 'today active file must survive and be trimmed');
  assert.ok(statSync(oversizedToday).size <= 2048);
  const trimmedRows = readFileSync(oversizedToday, 'utf8').trim().split('\n').map(l => JSON.parse(l));
  assert.equal(trimmedRows.at(-1).event.id, `conv-1-${utcDayOffset(0)}-29`, 'newest event survives startup tail-trim');
  // Oldest files across conversations pruned to satisfy conversationBytes + totalBytes.
  assert.equal(existsSync(c2Old), false);
  assert.equal(existsSync(day4), false);
  // _snapshot.json and unrelated files strictly protected.
  assert.equal(readFileSync(snap1Path, 'utf8'), snap1Body);
  assert.equal(existsSync(snap2Path), true);
  assert.equal(readFileSync(keepOtherPath, 'utf8'), 'keep-me');
  assert.ok(existsSync(day2) || existsSync(day3) || existsSync(c2Recent) || existsSync(c3Recent));
  assert.ok(SDK_EVENT_LOG_LIMITS.totalBytes > 0 && SDK_EVENT_LOG_LIMITS.fileBytes > 0);
  assert.ok(existsSync(join(dir, 'sdk-events')));
});

test('SdkEventLog pruneNow degrades cleanly on missing/blocked root without throwing', async t => {
  const dir = withTempDataDir(t);
  const sdkLog = new SdkEventLog({ pruneIntervalMs: 60_000 });
  // Non-existent sdk-events root: must return empty summary without throwing.
  const empty = await sdkLog.pruneNow();
  assert.equal(empty.removedFiles, 0);
  assert.equal(empty.remainingBytes, 0);

  // Blocked sdk-events path (file instead of directory): must degrade to warning without throwing.
  writeFileSync(join(dir, 'sdk-events'), 'not-a-dir', 'utf8');
  const blocked = await sdkLog.pruneNow();
  assert.equal(blocked.removedFiles, 0);

  sdkLog.startRetention();
  await sdkLog.close();
});

test('SseBroker skips serialization when no subscriber matches and still redacts for active subscribers', () => {
  const broker = new SseBroker();
  let getterCalls = 0;
  const payload = {
    get value() {
      getterCalls++;
      return 'Bearer ghp_' + '1'.repeat(36);
    },
  };
  // No subscribers: must not invoke serializer.
  broker.publish({ channel: 'sdk', conversationId: 'chat-1', data: payload });
  assert.equal(getterCalls, 0);

  // Non-matching conversation subscriber: still must not invoke serializer.
  let otherWire = '';
  const unsubOther = broker.subscribe({ set() {}, write(s) { otherWire += s; }, end() {} }, 'sdk', 'chat-2');
  broker.publish({ channel: 'sdk', conversationId: 'chat-1', data: payload });
  assert.equal(getterCalls, 0);
  assert.equal(otherWire.includes('event: sdk'), false);
  unsubOther();

  // Matching subscriber: serializes and redacts credentials.
  let wire = '';
  const unsub = broker.subscribe({ set() {}, write(s) { wire += s; }, end() {} }, 'sdk', 'chat-1');
  broker.publish({ channel: 'sdk', conversationId: 'chat-1', data: payload });
  assert.equal(getterCalls, 1);
  assert.ok(wire.includes('[redacted credential]'));
  assert.ok(!wire.includes('ghp_' + '1'.repeat(36)));
  unsub();

  // MCP failure diagnostics must be sanitized while preserving classification.
  let mcpWire = '';
  const unsubMcp = broker.subscribe(
    { set() {}, write(s) { mcpWire += s; }, end() {} },
    'sdk',
    'chat-mcp',
  );

  broker.publish({
    channel: 'sdk',
    conversationId: 'chat-mcp',
    data: {
      type: 'session.mcp_server_status_changed',
      data: {
        serverName: 'github',
        status: 'failed',
        error: 'Authentication failed: Bearer secret-token-123',
        errorClassification: 'authentication',
      },
    },
  });

  assert.ok(mcpWire.includes('authentication'));
  assert.ok(mcpWire.includes('[redacted credential]'));
  assert.ok(!mcpWire.includes('secret-token-123'));

  unsubMcp();
});
