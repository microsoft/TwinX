import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import express from 'express';
import { openDb, migrate } from '../dist/db.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { registerWebRoutes } from '../dist/web/server.js';
import { applyWorkiqMcpPolicy, WORKIQ_MCP_ID } from '../dist/agent/builtin-mcp.js';
import {
  discoverBuiltinPluginDirectories,
  discoveredExternalMcpServers,
  getDiscoveredCliMcpServer,
  resetDiscoveredCliMcpServers,
  setDiscoveredCliMcpServers,
} from '../dist/agent/copilot-builtin-plugins.js';
import { ConversationWorker } from '../dist/agent/worker.js';

const WORKIQ_STDIO = {
  type: 'stdio',
  command: 'npx',
  args: ['-y', '@microsoft/workiq@1.0.1', 'mcp'],
  tools: ['*'],
};

test('discoveredExternalMcpServers extracts sanitized metadata and discoverBuiltinPluginDirectories caches it', async (t) => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-ext-mcp-'));
  t.after(() => {
    resetDiscoveredCliMcpServers();
    rmSync(dir, { recursive: true, force: true });
  });

  const inventory = {
    mcpServers: {
      workiq: {
        source: 'plugin',
        enabled: true,
        type: 'http',
        sourcePlugin: 'workiq',
        url: 'https://secret.example.test/mcp',
        headers: { Authorization: 'Bearer super-secret' },
      },
      'user-custom': {
        source: 'user',
        enabled: true,
        type: 'stdio',
        command: 'node',
        args: ['--token', 'secret-arg'],
        env: { API_KEY: 'secret-key' },
      },
      'disabled-plugin': {
        source: 'plugin',
        enabled: false,
        type: 'http',
        sourcePlugin: 'other',
      },
      'builtin-ignored': {
        source: 'builtin',
        enabled: true,
        type: 'stdio',
      },
    },
  };

  const parsed = discoveredExternalMcpServers(inventory);
  assert.deepEqual(parsed, {
    workiq: { source: 'plugin', transport: 'http', sourcePlugin: 'workiq' },
    'user-custom': { source: 'user', transport: 'stdio' },
  });
  assert.equal('url' in parsed.workiq, false);
  assert.equal('headers' in parsed.workiq, false);
  assert.equal('env' in parsed['user-custom'], false);

  const fakeCli = join(dir, 'cli.js');
  writeFileSync(fakeCli, `console.log(${JSON.stringify(JSON.stringify(inventory))});`, 'utf8');
  await discoverBuiltinPluginDirectories(fakeCli);
  assert.deepEqual(getDiscoveredCliMcpServer('workiq'), {
    source: 'plugin',
    transport: 'http',
    sourcePlugin: 'workiq',
  });
  assert.equal(getDiscoveredCliMcpServer('disabled-plugin'), undefined);

  resetDiscoveredCliMcpServers();
  assert.equal(getDiscoveredCliMcpServer('workiq'), undefined);
});

test('applyWorkiqMcpPolicy strips workiq and adds disabledMcpServers entry when disabled', () => {
  const enabledRes = applyWorkiqMcpPolicy({
    workiqEnabled: true,
    mcpServers: { workiq: WORKIQ_STDIO, other: { type: 'http', url: 'https://example.test' } },
    disabledMcpServers: ['legacy'],
  });
  assert.ok(enabledRes.mcpServers.workiq);
  assert.deepEqual(enabledRes.disabledMcpServers, ['legacy']);

  const disabledRes = applyWorkiqMcpPolicy({
    workiqEnabled: false,
    mcpServers: { workiq: WORKIQ_STDIO, other: { type: 'http', url: 'https://example.test' } },
    disabledMcpServers: ['legacy'],
  });
  assert.equal('workiq' in disabledRes.mcpServers, false);
  assert.ok(disabledRes.mcpServers.other);
  assert.deepEqual(disabledRes.disabledMcpServers, ['legacy', WORKIQ_MCP_ID]);
});

test('ConversationWorker defers built-in WorkIQ to CLI plugin/user server only when config discovery is default', async (t) => {
  t.after(() => resetDiscoveredCliMcpServers());
  setDiscoveredCliMcpServers({
    workiq: { source: 'plugin', transport: 'http', sourcePlugin: 'workiq' },
  });

  const buildWith = async (opts) => {
    const worker = new ConversationWorker({
      conversationId: 'conv-defer',
      systemPrompt: 'test',
      workspaceDir: tmpdir(),
      mcpServers: { workiq: WORKIQ_STDIO },
      builtinMcpIds: ['workiq'],
      deferrableBuiltinMcpIds: ['workiq'],
      ...opts,
    });
    t.after(() => worker.shutdown());
    return worker.buildSessionConfig();
  };

  const deferredCfg = await buildWith({});
  assert.equal(deferredCfg.mcp?.servers?.workiq, undefined, 'built-in stdio WorkIQ omitted when CLI plugin is enabled');

  const isolatedCfg = await buildWith({ configDir: join(tmpdir(), 'isolated-copilot-home') });
  assert.ok(isolatedCfg.mcp?.servers?.workiq, 'isolated configDir must keep injected built-in WorkIQ');

  const noDiscoveryCfg = await buildWith({ enableConfigDiscovery: false });
  assert.ok(noDiscoveryCfg.mcp?.servers?.workiq, 'enableConfigDiscovery=false must keep injected built-in WorkIQ');

  const disabledCfg = await buildWith({ disabledMcpServers: ['workiq'] });
  assert.ok(disabledCfg.mcp?.disabledServers?.includes('workiq'), 'explicit disable must block WorkIQ');
});

test('ConversationWorker retries transient timeout_initialize once and falls back only if retry fails', async (t) => {
  const makeWorker = (restartImpl, delayMs = 15) => {
    const listeners = [];
    const disabled = [];
    const fallbacks = [];
    const fakeSession = {
      sessionId: 'sess-retry',
      on: (cb) => { listeners.push(cb); return () => {}; },
      send: async () => {},
      abort: async () => {},
      disconnect: async () => {},
      rpc: {
        mcp: {
          disable: async (p) => { disabled.push(p); },
          restartServer: restartImpl,
        },
      },
    };
    const worker = new ConversationWorker({
      conversationId: 'conv-retry',
      systemPrompt: 'test',
      workspaceDir: tmpdir(),
      mcpServers: { workiq: WORKIQ_STDIO },
      builtinMcpIds: ['workiq'],
      workiqTimeoutRetryDelayMs: delayMs,
      onBuiltinMcpFallback: (info) => fallbacks.push(info),
    });
    worker.session = fakeSession;
    t.after(() => worker.shutdown());
    const emit = (ev) => worker.observeBuiltinMcpEvent(ev, fakeSession);
    return { worker, disabled, fallbacks, emit };
  };

  // Scenario 1: retry succeeds -> no fallback warning
  let restarts = 0;
  const f1 = makeWorker(async () => { restarts++; });
  f1.emit({
    type: 'session.mcp_server_status_changed',
    data: { serverName: 'workiq', status: 'failed', errorClassification: 'timeout_initialize', error: 'MCP lifecycle negotiation did not complete within 30000ms' },
  });
  await new Promise((r) => setTimeout(r, 40));
  assert.equal(restarts, 1);
  assert.equal(f1.fallbacks.length, 0);
  assert.equal(f1.disabled.length, 0);

  // Subsequent second timeout after single retry -> falls back with retried: true
  f1.emit({
    type: 'session.mcp_server_status_changed',
    data: { serverName: 'workiq', status: 'failed', errorClassification: 'timeout_initialize', error: 'timeout_initialize again' },
  });
  assert.equal(f1.fallbacks.length, 1);
  assert.equal(f1.fallbacks[0].phase, 'status-failed');
  assert.equal(f1.fallbacks[0].retried, true);
  assert.equal(f1.disabled.length, 1);

  // Scenario 2: restartServer rejects -> falls back with retried: true
  const f2 = makeWorker(async () => { throw new Error('restart failed'); });
  f2.emit({
    type: 'session.mcp_server_status_changed',
    data: { serverName: 'workiq', status: 'failed', errorClassification: 'timeout_initialize', error: 'init timeout' },
  });
  await new Promise((r) => setTimeout(r, 40));
  assert.equal(f2.fallbacks.length, 1);
  assert.equal(f2.fallbacks[0].retried, true);
  assert.match(f2.fallbacks[0].reason, /restart failed/);
});

test('ConversationWorker defers post-connect WorkIQ os_connection_closed and suppresses teardown races', async (t) => {
  const makeWorker = (graceMs = 35) => {
    const disabled = [];
    const fallbacks = [];
    const fakeSession = {
      sessionId: 'sess-grace',
      on: () => () => {},
      send: async () => {},
      abort: async () => {},
      disconnect: async () => {},
      rpc: { mcp: { disable: async (p) => { disabled.push(p); } } },
    };
    const worker = new ConversationWorker({
      conversationId: 'conv-grace',
      systemPrompt: 'test',
      workspaceDir: tmpdir(),
      mcpServers: { workiq: WORKIQ_STDIO },
      builtinMcpIds: ['workiq'],
      workiqDisconnectGraceMs: graceMs,
      onBuiltinMcpFallback: (info) => fallbacks.push(info),
    });
    worker.session = fakeSession;
    t.after(() => worker.shutdown());
    const emit = (ev) => worker.observeBuiltinMcpEvent(ev, fakeSession);
    return { worker, disabled, fallbacks, emit };
  };

  // Scenario A: connected -> os_connection_closed -> session.shutdown within grace -> suppressed
  const fA = makeWorker(40);
  fA.emit({ type: 'session.mcp_server_status_changed', data: { serverName: 'workiq', status: 'connected' } });
  fA.emit({ type: 'session.mcp_server_status_changed', data: { serverName: 'workiq', status: 'failed', errorClassification: 'os_connection_closed', error: 'MCP connection closed unexpectedly' } });
  assert.equal(fA.fallbacks.length, 0, 'post-connect os_connection_closed must wait through grace window');
  fA.emit({ type: 'session.shutdown', data: {} });
  await new Promise((r) => setTimeout(r, 60));
  assert.equal(fA.fallbacks.length, 0, 'session.shutdown must suppress teardown warning');
  assert.equal(fA.disabled.length, 0);

  // Scenario B: connected -> os_connection_closed -> reconnects within grace -> suppressed
  const fB = makeWorker(40);
  fB.emit({ type: 'session.mcp_server_status_changed', data: { serverName: 'workiq', status: 'connected' } });
  fB.emit({ type: 'session.mcp_server_status_changed', data: { serverName: 'workiq', status: 'failed', errorClassification: 'os_connection_closed', error: 'MCP connection closed unexpectedly' } });
  fB.emit({ type: 'session.mcp_server_status_changed', data: { serverName: 'workiq', status: 'connected' } });
  await new Promise((r) => setTimeout(r, 60));
  assert.equal(fB.fallbacks.length, 0);

  // Scenario C: connected -> persistent os_connection_closed past grace -> fires runtime-disconnected
  const fC = makeWorker(25);
  fC.emit({ type: 'session.mcp_server_status_changed', data: { serverName: 'workiq', status: 'connected' } });
  fC.emit({ type: 'session.mcp_server_status_changed', data: { serverName: 'workiq', status: 'failed', errorClassification: 'os_connection_closed', error: 'MCP connection closed unexpectedly' } });
  await new Promise((r) => setTimeout(r, 50));
  assert.equal(fC.fallbacks.length, 1);
  assert.equal(fC.fallbacks[0].phase, 'runtime-disconnected');
  assert.equal(fC.disabled.length, 1);
});

test('GET /api/twin/workiq/config exposes discovered external CLI WorkIQ source', async (t) => {
  const db = openDb(':memory:');
  migrate(db);
  const conversations = new ConversationsRepo(db);
  const app = express();
  app.use(express.json());
  registerWebRoutes(app, { log: () => {}, conversations });
  const server = await new Promise((resolve) => {
    const s = app.listen(0, '127.0.0.1', () => resolve(s));
  });
  t.after(() => {
    resetDiscoveredCliMcpServers();
    server.closeAllConnections();
    server.close();
    db.close();
  });
  const base = `http://127.0.0.1:${server.address().port}`;

  resetDiscoveredCliMcpServers();
  let body = await (await fetch(`${base}/api/twin/workiq/config`)).json();
  assert.equal(body.externalSource, null);

  setDiscoveredCliMcpServers({ workiq: { source: 'plugin', transport: 'http', sourcePlugin: 'workiq' } });
  body = await (await fetch(`${base}/api/twin/workiq/config`)).json();
  assert.deepEqual(body.externalSource, { source: 'plugin', transport: 'http', sourcePlugin: 'workiq' });
  assert.equal(getDiscoveredCliMcpServer('__proto__'), undefined);
});

test('ConversationWorker buffers early cfg.events.onEvent WorkIQ status events until attachEventBridge without double delivery', async (t) => {
  // Case A: early connected event during session creation preserves workiqConnectedInSession
  // so a subsequent post-attach os_connection_closed + session.shutdown is suppressed by the grace window.
  {
    const fallbacks = [];
    const disabled = [];
    const listeners = [];
    const fakeSession = {
      sessionId: 'sess-early-connected',
      on: (cb) => { listeners.push(cb); return () => {}; },
      send: async () => {},
      abort: async () => {},
      disconnect: async () => {},
      rpc: { mcp: { disable: async (p) => { disabled.push(p); } } },
    };
    const worker = new ConversationWorker({
      conversationId: 'conv-early-connected',
      systemPrompt: 'test',
      workspaceDir: tmpdir(),
      mcpServers: { workiq: WORKIQ_STDIO },
      builtinMcpIds: ['workiq'],
      workiqDisconnectGraceMs: 40,
      onBuiltinMcpFallback: (info) => fallbacks.push(info),
    });
    t.after(() => worker.shutdown());
    const cfg = await worker.buildSessionConfig();

    // Emit early connected via cfg.events.onEvent BEFORE attachEventBridge runs.
    cfg.events.onEvent({
      type: 'session.mcp_servers_loaded',
      data: { servers: [{ name: 'workiq', status: 'connected' }] },
    });

    worker.session = fakeSession;
    worker.attachEventBridge(fakeSession, false);

    // Live drop arrives via session.on -> must enter grace window instead of immediate status-failed.
    listeners[0]({
      type: 'session.mcp_server_status_changed',
      data: { serverName: 'workiq', status: 'failed', errorClassification: 'os_connection_closed', error: 'MCP connection closed unexpectedly' },
    });
    assert.equal(fallbacks.length, 0, 'early connected must enable post-connect disconnect grace');
    listeners[0]({ type: 'session.shutdown', data: {} });
    await new Promise((r) => setTimeout(r, 60));
    assert.equal(fallbacks.length, 0, 'teardown during grace must stay suppressed');
    assert.equal(disabled.length, 0);
  }

  // Case B: early timeout_initialize failure before attachEventBridge replays on attach and triggers retry once.
  {
    const fallbacks = [];
    let restarts = 0;
    const listeners = [];
    const fakeSession = {
      sessionId: 'sess-early-failed',
      on: (cb) => { listeners.push(cb); return () => {}; },
      send: async () => {},
      abort: async () => {},
      disconnect: async () => {},
      rpc: {
        mcp: {
          disable: async () => {},
          restartServer: async () => { restarts++; },
        },
      },
    };
    const worker = new ConversationWorker({
      conversationId: 'conv-early-failed',
      systemPrompt: 'test',
      workspaceDir: tmpdir(),
      mcpServers: { workiq: WORKIQ_STDIO },
      builtinMcpIds: ['workiq'],
      workiqTimeoutRetryDelayMs: 15,
      onBuiltinMcpFallback: (info) => fallbacks.push(info),
    });
    t.after(() => worker.shutdown());
    const cfg = await worker.buildSessionConfig();

    cfg.events.onEvent({
      type: 'session.mcp_server_status_changed',
      data: { serverName: 'workiq', status: 'failed', errorClassification: 'timeout_initialize', error: 'MCP lifecycle negotiation did not complete within 30000ms' },
    });

    worker.session = fakeSession;
    worker.attachEventBridge(fakeSession, false);
    await new Promise((r) => setTimeout(r, 40));
    assert.equal(restarts, 1, 'early timeout_initialize must replay and trigger restartServer once');
    assert.equal(fallbacks.length, 0);

    // Post-attach cfg.events.onEvent must not buffer/replay again.
    cfg.events.onEvent({
      type: 'session.mcp_server_status_changed',
      data: { serverName: 'workiq', status: 'failed', errorClassification: 'timeout_initialize', error: 'duplicate' },
    });
    assert.equal(fallbacks.length, 0, 'post-attach cfg.events.onEvent must not double-deliver');
  }
});
