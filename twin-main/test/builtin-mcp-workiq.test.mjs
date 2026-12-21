// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { existsSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import express from 'express';
import { openDb, migrate } from '../dist/db.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { registerWebRoutes } from '../dist/web/server.js';
import { applyWorkiqMcpPolicy, resolveMcpServers, WORKIQ_MCP_ID } from '../dist/agent/builtin-mcp.js';
import {
  discoverBuiltinPluginDirectories,
  discoveredExternalMcpServers,
  getDiscoveredCliMcpServer,
  resetDiscoveredCliMcpServers,
  setDiscoveredCliMcpServers,
} from '../dist/agent/copilot-builtin-plugins.js';
import { ConversationWorker } from '../dist/agent/worker.js';

const WORKIQ_STDIO = resolveMcpServers(['workiq']).servers.workiq;

test('WorkIQ uses only read and discovery tools by default and fails closed on stale selections', () => {
  assert.deepEqual(WORKIQ_STDIO.tools.slice().sort(), [
    'ask', 'call_function', 'discover', 'fetch', 'fetch_blob', 'get_schema', 'list_agents', 'retrieve', 'search_paths',
  ]);
  for (const workiq of [[], ['*'], ['ask', 'unknown']]) {
    const resolved = resolveMcpServers(['workiq'], { workiq });
    assert.deepEqual(resolved.ids, []);
    assert.equal(resolved.prepareWorkiq, undefined);
  }
});

test('WorkIQ installs once on demand, retries failed installs and launches the local entry directly', async (t) => {
  const root = mkdtempSync(join(tmpdir(), 'workiq install-'));
  const dir = join(root, 'mcp-workiq');
  const previous = { ...process.env };
  t.after(() => {
    for (const key of ['npm_execpath', 'TWIN_NPM_REGISTRY']) {
      if (previous[key] === undefined) delete process.env[key];
      else process.env[key] = previous[key];
    }
    rmSync(root, { recursive: true, force: true });
  });
  assert.equal(resolveMcpServers([], null, root).prepareWorkiq, undefined);
  assert.deepEqual(readdirSync(root), []);
  const { servers, prepareWorkiq } = resolveMcpServers(['workiq'], null, root);
  const entry = join(dir, 'node_modules', '@microsoft', 'workiq', 'bin', 'workiq.js');
  assert.equal(servers.workiq.command, process.execPath);
  assert.deepEqual(servers.workiq.args, [entry, 'mcp']);
  assert.equal(existsSync(dir), false);
  process.env.npm_execpath = join(root, 'npm-cli.js');
  process.env.TWIN_NPM_REGISTRY = 'https://registry.example.test/';
  writeFileSync(process.env.npm_execpath, 'process.exit(1)');
  await assert.rejects(prepareWorkiq(), /npm ci failed/);
  assert.equal(existsSync(join(dir, '.installed')), false);
  writeFileSync(process.env.npm_execpath, `
    const fs = require('node:fs');
    require('node:assert/strict').deepEqual(process.argv.slice(2),
      ['ci', '--ignore-scripts', '--no-audit', '--no-fund', '--registry=https://registry.example.test/']);
    fs.appendFileSync('runs', 'x');
    fs.mkdirSync('node_modules/@microsoft/workiq/bin', {recursive:true});
    fs.writeFileSync('node_modules/@microsoft/workiq/bin/workiq.js', '');
  `);
  await Promise.all([prepareWorkiq(), prepareWorkiq()]);
  const lock = join(dir, 'package-lock.json');
  assert.deepEqual(readFileSync(lock), readFileSync(new URL('../config/workiq-mcp/package-lock.json', import.meta.url)));
  await prepareWorkiq();
  assert.equal(readFileSync(join(dir, 'runs'), 'utf8'), 'x');
  writeFileSync(join(dir, '.installed'), 'stale');
  await prepareWorkiq();
  rmSync(lock);
  await prepareWorkiq();
  rmSync(entry);
  await prepareWorkiq();
  assert.equal(readFileSync(join(dir, 'runs'), 'utf8'), 'xxxx');
});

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

test('ConversationWorker keeps the explicit WorkIQ selection over a same-name plugin', async (t) => {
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
      ...opts,
    });
    t.after(() => worker.shutdown());
    return worker.buildSessionConfig();
  };

  const cfg = await buildWith({});
  assert.deepEqual(cfg.mcp.servers.workiq, WORKIQ_STDIO);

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

test('Console reports WorkIQ sources and persists validated per-chat tools without changing legacy toggles', async (t) => {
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

  const registry = await (await fetch(`${base}/api/twin/builtin-mcp`)).json();
  const meta = registry.servers.find(s => s.id === 'workiq');
  assert.deepEqual(meta.defaultTools, WORKIQ_STDIO.tools);
  assert.ok(meta.optInTools.includes('update_entity'));
  assert.equal(meta.mcp, undefined);
  conversations.upsertOnActivity({ id: 'chat', kind: 'groupChat', serviceUrl: 'https://example.test/' });
  const patch = (body) => fetch(`${base}/api/twin/conversations/chat`, {
    method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body),
  });
  const selected = { workiq: ['fetch', 'update_entity'] };
  assert.equal((await patch({ enabledBuiltinMcp: ['workiq'], enabledBuiltinMcpTools: selected })).status, 200);
  for (const invalid of [{ workiq: ['*'] }, { missing: ['fetch'] }, { ['__proto__']: ['fetch'] },
    { workiq: [] }, { workiq: ['ask', 'ask'] }, []]) {
    assert.equal((await patch({ enabledBuiltinMcp: [], enabledBuiltinMcpTools: invalid })).status, 400);
  }
  const row = conversations.getEffective('chat');
  assert.deepEqual(row.enabledBuiltinMcpTools, selected);
  assert.deepEqual(resolveMcpServers(row.enabledBuiltinMcp, row.enabledBuiltinMcpTools).servers.workiq.tools, selected.workiq);
  assert.equal((await patch({ enabledBuiltinMcpTools: null })).status, 200);
  assert.deepEqual(conversations.get('chat').enabledBuiltinMcp, ['workiq']);
  assert.equal(conversations.get('chat').enabledBuiltinMcpTools, null);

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

test('sessions never auto-enable persistent MCP OAuth storage even for HTTP/SSE Copilot plugins in Owner 1:1', async (t) => {
  t.after(resetDiscoveredCliMcpServers);
  const makeCfg = (extra = {}) => {
    const worker = new ConversationWorker({
      conversationId: 'conv-oauth-test',
      isOwnerPersonal: true,
      enableConfigDiscovery: true,
      systemPrompt: 'test',
      workspaceDir: tmpdir(),
      ...extra,
    });
    t.after(() => worker.shutdown());
    return worker.buildSessionConfig();
  };

  setDiscoveredCliMcpServers({ calendar: { source: 'plugin', transport: 'http', sourcePlugin: 'calendar' } });
  assert.equal(makeCfg().mcp?.oauthTokenStorage, undefined);
  assert.equal(makeCfg({ enableConfigDiscovery: undefined }).mcp?.oauthTokenStorage, undefined);
  assert.equal(makeCfg({ copilotConnectorsEnabled: true }).mcp?.oauthTokenStorage, undefined);

  setDiscoveredCliMcpServers({ notes: { source: 'plugin', transport: 'sse', sourcePlugin: 'notes' } });
  assert.equal(makeCfg().mcp?.oauthTokenStorage, undefined);
  assert.equal(makeCfg({ copilotConnectorsEnabled: true }).mcp?.oauthTokenStorage, undefined);

  // Shared chats, test chats, separate profiles, discovery off, managed children, disabled or overridden servers also keep SDK default in-memory storage.
  for (const extra of [
    { isOwnerPersonal: false },
    { isTestChat: true },
    { configDir: join(tmpdir(), 'isolated-copilot-profile') },
    { enableConfigDiscovery: false },
    { managedCreation: { parentSessionId: 'parent', name: 'child' } },
    { disabledMcpServers: ['notes'] },
    { mcpServers: { notes: { type: 'http', url: 'https://override.example.invalid/mcp', tools: ['*'] } } },
  ]) {
    assert.equal(makeCfg(extra).mcp?.oauthTokenStorage, undefined);
  }

  // Non-plugin user servers or stdio plugins never opt into persistent OAuth storage.
  setDiscoveredCliMcpServers({
    custom: { source: 'user', transport: 'http' },
    localPlugin: { source: 'plugin', transport: 'stdio', sourcePlugin: 'local' },
  });
  assert.equal(makeCfg().mcp?.oauthTokenStorage, undefined);

  // Built-in WorkIQ overrides same-name plugin servers and never opts into persistent storage.
  setDiscoveredCliMcpServers({ workiq: { source: 'plugin', transport: 'http', sourcePlugin: 'workiq' } });
  assert.equal(makeCfg({ mcpServers: { workiq: WORKIQ_STDIO }, builtinMcpIds: ['workiq'] }).mcp?.oauthTokenStorage, undefined);
  assert.equal(makeCfg({ disabledMcpServers: ['workiq'] }).mcp?.oauthTokenStorage, undefined);
});

test('observeBuiltinMcpEvent ignores subagent shutdown and MCP status events carrying agentId', (t) => {
  const fallbacks = [];
  const disabled = [];
  const fakeSession = {
    sessionId: 'sess-subagent-guard',
    on: () => () => {},
    send: async () => {},
    abort: async () => {},
    disconnect: async () => {},
    rpc: { mcp: { disable: async (p) => { disabled.push(p); } } },
  };
  const worker = new ConversationWorker({
    conversationId: 'conv-subagent-guard',
    systemPrompt: 'test',
    workspaceDir: tmpdir(),
    mcpServers: { workiq: WORKIQ_STDIO },
    builtinMcpIds: ['workiq'],
    onBuiltinMcpFallback: (info) => fallbacks.push(info),
  });
  t.after(() => worker.shutdown());
  worker.observeBuiltinMcpEvent({ agentId: 'sub-1', type: 'session.shutdown', data: {} }, fakeSession);
  worker.observeBuiltinMcpEvent({
    agentId: 'sub-1',
    type: 'session.mcp_server_status_changed',
    data: { serverName: 'workiq', status: 'failed', error: 'subagent failed' },
  }, fakeSession);
  assert.equal(fallbacks.length, 0);
  assert.equal(disabled.length, 0);

  // Parent session failure still triggers fallback because subagent shutdown did not set shuttingDown.
  worker.observeBuiltinMcpEvent({
    type: 'session.mcp_server_status_changed',
    data: { serverName: 'workiq', status: 'failed', error: 'parent failed' },
  }, fakeSession);
  assert.equal(fallbacks.length, 1);
  assert.equal(disabled.length, 1);
});

test('GitHub Copilot Connectors opt-in/default eligibility, WorkIQ policy suppression, fail-closed retirement, and PATCH persistence', async (t) => {
  // 1. Flag eligibility defaults and overrides
  const makeCfg = (extra = {}) => {
    const worker = new ConversationWorker({
      conversationId: 'conv-connectors-cfg',
      isOwnerPersonal: true,
      enableConfigDiscovery: true,
      systemPrompt: 'test',
      workspaceDir: tmpdir(),
      ...extra,
    });
    t.after(() => worker.shutdown());
    return worker.buildSessionConfig();
  };
  assert.equal(makeCfg({ enableConfigDiscovery: undefined }).enableConfigDiscovery, false);
  assert.equal(makeCfg({ enableConfigDiscovery: undefined, copilotConnectorsEnabled: true }).experiments?.flags?.MANAGED_MCP_SERVERS, undefined);
  assert.equal(makeCfg().experiments?.flags?.MANAGED_MCP_SERVERS, undefined);
  assert.equal(makeCfg({ copilotConnectorsEnabled: null }).experiments?.flags?.MANAGED_MCP_SERVERS, undefined);
  assert.equal(makeCfg({ copilotConnectorsEnabled: false }).experiments?.flags?.MANAGED_MCP_SERVERS, undefined);
  assert.equal(makeCfg({ copilotConnectorsEnabled: true }).experiments?.flags?.MANAGED_MCP_SERVERS, true);
  assert.equal(makeCfg({ isOwnerPersonal: false }).experiments?.flags?.MANAGED_MCP_SERVERS, undefined);
  assert.equal(makeCfg({ isOwnerPersonal: false, copilotConnectorsEnabled: true }).experiments?.flags?.MANAGED_MCP_SERVERS, true);
  for (const blocked of [
    { isTestChat: true, copilotConnectorsEnabled: true },
    { managedCreation: { parentSessionId: 'p', name: 'c' }, copilotConnectorsEnabled: true },
    { configDir: join(tmpdir(), 'isolated-connectors'), copilotConnectorsEnabled: true },
    { enableConfigDiscovery: false, copilotConnectorsEnabled: true },
  ]) {
    assert.equal(makeCfg(blocked).experiments?.flags?.MANAGED_MCP_SERVERS, undefined);
  }

  // 2. Reconcile non-WorkIQ Connectors while suppressing workiqmcp fail-closed under WorkIQ-off and local tool policy
  const runConnectorTurn = async ({
    copilotConnectorsEnabled = true,
    disabledMcpServers,
    mcpServers,
    catalog,
    runtimeServers,
    failGetAccount = false,
    failList = false,
    hangList = false,
    failDisable = false,
    hangReconcile = false,
    timeoutMs = 5000,
  }) => {
    const calls = [];
    let disconnected = false;
    let failedErr = null;
    const sent = Promise.withResolvers();
    const session = {
      sessionId: 'sess-connectors',
      on: () => () => {},
      send: async () => { calls.push('send'); sent.resolve(); return 'msg-1'; },
      abort: async () => {},
      disconnect: async () => { disconnected = true; },
      rpc: {
        connectors: {
          getCapabilities: async () => ({ availability: 'enabled' }),
          getAccount: async () => {
            if (failGetAccount) throw new Error('account API 503');
            return { accountId: 'acct-1' };
          },
          list: async () => {
            if (failList) throw new Error('connectors list 429');
            if (hangList) await new Promise(() => {});
            return { connectors: catalog };
          },
          reconcile: async () => {
            calls.push('reconcile');
            if (hangReconcile) await new Promise(() => {});
            return { runtimeServers };
          },
        },
        mcp: {
          disable: async ({ serverName }) => {
            calls.push(`disable:${serverName}`);
            if (failDisable) throw new Error('disable denied');
          },
          stopServer: async ({ serverName }) => { calls.push(`stop:${serverName}`); },
        },
      },
    };
    const worker = new ConversationWorker({
      conversationId: 'conv-connectors-run',
      isOwnerPersonal: true,
      enableConfigDiscovery: true,
      copilotConnectorsEnabled,
      systemPrompt: 'test',
      workspaceDir: tmpdir(),
      disabledMcpServers,
      mcpServers,
      workiqPreparationTimeoutMs: timeoutMs,
      clientFactory: async () => ({ createSession: async () => session }),
      onReply: async () => {},
      onSessionId: () => {},
      onMessageFailed: (_id, err) => { failedErr = err; sent.resolve(); },
    });
    t.after(() => worker.shutdownAndWait());
    await worker.warmUp();
    worker.pushUserTurn('hello', { originEventId: 'ev-1' });
    await sent.promise;
    return { calls, disconnected, failedErr };
  };

  // Unconfigured Owner 1:1 defaults to Connectors OFF and skips reconciliation completely
  const unconfiguredOwner = await runConnectorTurn({
    copilotConnectorsEnabled: null,
    catalog: [{ name: 'figma', status: 'connected' }],
    runtimeServers: [{ connectorName: 'figma', runtimeServerId: 'conn:figma' }],
  });
  assert.deepEqual(unconfiguredOwner.calls, ['send']);
  assert.equal(unconfiguredOwner.disconnected, false);
  assert.equal(unconfiguredOwner.failedErr, null);

  // Pre-reconcile read-only RPC failure or timeout skips reconciliation and sends cleanly without retiring session
  for (const preflightFailure of [
    { failGetAccount: true },
    { failList: true },
    { hangList: true, timeoutMs: 30 },
  ]) {
    const degraded = await runConnectorTurn({
      disabledMcpServers: ['workiq'],
      catalog: [{ name: 'figma', status: 'connected' }],
      runtimeServers: [{ connectorName: 'workiqmcp', runtimeServerId: 'conn:workiq' }],
      ...preflightFailure,
    });
    assert.deepEqual(degraded.calls, ['send']);
    assert.equal(degraded.disconnected, false);
    assert.equal(degraded.failedErr, null);
  }

  // Only workiqmcp connected + WorkIQ disabled -> skip reconcile completely
  const onlyWorkiq = await runConnectorTurn({
    disabledMcpServers: ['workiq'],
    catalog: [{ name: 'workiqmcp', status: 'connected' }],
    runtimeServers: [{ connectorName: 'workiqmcp', runtimeServerId: 'conn:workiq' }],
  });
  assert.deepEqual(onlyWorkiq.calls, ['send']);
  assert.equal(onlyWorkiq.failedErr, null);

  // Mixed Connectors + local tool-allowlisted WorkIQ -> reconciles figma, suppresses workiqmcp
  const mixed = await runConnectorTurn({
    mcpServers: { workiq: WORKIQ_STDIO },
    catalog: [
      { name: 'figma', status: 'connected' },
      { name: 'workiqmcp', status: 'connected' },
    ],
    runtimeServers: [
      { connectorName: 'figma', runtimeServerId: 'conn:figma' },
      { connectorName: 'workiqmcp', runtimeServerId: 'conn:workiq' },
    ],
  });
  assert.deepEqual(mixed.calls, ['reconcile', 'disable:conn:workiq', 'stop:conn:workiq', 'send']);
  assert.equal(mixed.failedErr, null);

  // Suppression failure -> blocks prompt fail-closed and retires contaminated session
  const suppressFail = await runConnectorTurn({
    disabledMcpServers: ['workiq'],
    catalog: [{ name: 'figma', status: 'connected' }, { name: 'workiqmcp', status: 'connected' }],
    runtimeServers: [{ connectorName: 'workiqmcp', runtimeServerId: 'conn:workiq' }],
    failDisable: true,
  });
  assert.equal(suppressFail.calls.includes('send'), false);
  assert.equal(suppressFail.disconnected, true);
  assert.match(String(suppressFail.failedErr?.message), /Blocked prompt/);

  // Startup timeout while suppression guard armed -> blocks prompt fail-closed and retires session
  const timedOut = await runConnectorTurn({
    disabledMcpServers: ['workiq'],
    catalog: [{ name: 'figma', status: 'connected' }, { name: 'workiqmcp', status: 'connected' }],
    runtimeServers: [{ connectorName: 'workiqmcp', runtimeServerId: 'conn:workiq' }],
    hangReconcile: true,
    timeoutMs: 30,
  });
  assert.equal(timedOut.calls.includes('send'), false);
  assert.equal(timedOut.disconnected, true);
  assert.match(String(timedOut.failedErr?.message), /Blocked prompt/);

  // 3. Console PATCH validation, persistence, and channel thread scope inheritance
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
    server.closeAllConnections();
    server.close();
    db.close();
  });
  const base = `http://127.0.0.1:${server.address().port}`;
  const threadId = '19:conn-chan@thread.tacv2;messageid=100';
  conversations.upsertOnActivity({ id: threadId, kind: 'channel', serviceUrl: 'https://example.test/', tenantId: 'tenant' });
  const patch = (body) => fetch(`${base}/api/twin/conversations/${encodeURIComponent(threadId)}`, {
    method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body),
  });
  assert.equal((await patch({ copilotConnectorsEnabled: 'yes' })).status, 400);
  assert.equal((await patch({ copilotConnectorsEnabled: true })).status, 200);
  assert.equal(conversations.getEffective(threadId).copilotConnectorsEnabled, true);
  assert.equal((await patch({ copilotConnectorsEnabled: false })).status, 200);
  assert.equal(conversations.getEffective(threadId).copilotConnectorsEnabled, false);
  assert.equal((await patch({ copilotConnectorsEnabled: null })).status, 200);
  assert.equal(conversations.getEffective(threadId).copilotConnectorsEnabled, null);
});
