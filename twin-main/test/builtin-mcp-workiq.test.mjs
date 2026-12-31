// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import express from 'express';
import { openDb, migrate } from '../dist/db.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { EventsRepo } from '../dist/repo/events.js';
import { SessionsRepo } from '../dist/repo/sessions.js';
import { PendingEventsRepo } from '../dist/repo/pending-events.js';
import { BotMessagesRepo } from '../dist/repo/bot-messages.js';
import { ConversationMembersRepo } from '../dist/repo/conversation-members.js';
import { GlobalUsersRepo } from '../dist/repo/global-users.js';
import { MainAgentOverridesRepo } from '../dist/repo/main-agent-overrides.js';
import { SchedulesRepo } from '../dist/schedule/repo.js';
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
import {
  Orchestrator,
  buildBuiltinMcpFallbackNotice,
  formatBuiltinMcpFallbackReason,
} from '../dist/agent/orchestrator.js';
import { resolveSandboxPolicy } from '../dist/agent/sandbox.js';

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
  const fetchMock = t.mock.method(globalThis, 'fetch', async () => new Response(null, { status: 200 }));
  t.after(() => {
    fetchMock.mock.restore();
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

test('WorkIQ on-demand install reuses persisted ~/.twin/npm-registry.json, fails fast on unreachable registry, and honors offline mode', async (t) => {
  const root = mkdtempSync(join(tmpdir(), 'workiq-persisted-'));
  const twinHome = join(root, '.twin');
  const deployed = 'https://deployed-mirror.example.test/npm/';
  mkdirSync(twinHome, { recursive: true });
  writeFileSync(join(twinHome, 'npm-registry.json'), JSON.stringify({ defaultNpmRegistry: deployed }));
  const keys = ['npm_execpath', 'TWIN_NPM_REGISTRY', 'TWIN_HOME', 'NPM_CONFIG_USERCONFIG', 'NPM_CONFIG_GLOBALCONFIG', 'npm_config_registry'];
  const previous = Object.fromEntries(keys.map(k => [k, process.env[k]]));
  let failPreflight = false;
  const probedUrls = [];
  const fetchMock = t.mock.method(globalThis, 'fetch', async (url) => {
    probedUrls.push(String(url));
    if (failPreflight) {
      const cause = Object.assign(new Error('ssl/tls alert handshake failure'), {
        code: 'ERR_SSL_SSL/TLS_ALERT_HANDSHAKE_FAILURE',
      });
      throw new TypeError('fetch failed', { cause });
    }
    return new Response(null, { status: 200 });
  });
  t.after(() => {
    fetchMock.mock.restore();
    for (const [k, v] of Object.entries(previous)) {
      if (v === undefined) delete process.env[k];
      else process.env[k] = v;
    }
    rmSync(root, { recursive: true, force: true });
  });

  delete process.env.TWIN_NPM_REGISTRY;
  delete process.env.npm_config_registry;
  process.env.TWIN_HOME = twinHome;
  process.env.NPM_CONFIG_USERCONFIG = join(root, 'missing.npmrc');
  process.env.NPM_CONFIG_GLOBALCONFIG = join(root, 'missing-global.npmrc');
  process.env.npm_execpath = join(root, 'npm-cli.js');
  writeFileSync(process.env.npm_execpath, `
    const fs = require('node:fs');
    require('node:assert/strict').deepEqual(process.argv.slice(2),
      ['ci', '--ignore-scripts', '--no-audit', '--no-fund', '--registry=${deployed}']);
    fs.mkdirSync('node_modules/@microsoft/workiq/bin', {recursive:true});
    fs.writeFileSync('node_modules/@microsoft/workiq/bin/workiq.js', '');
  `);

  const { prepareWorkiq } = resolveMcpServers(['workiq'], null, join(root, 'data-ok'));
  await prepareWorkiq();
  assert.deepEqual(probedUrls, [deployed]);

  // Unreachable registry fails fast at preflight without spawning npm-cli.js.
  failPreflight = true;
  writeFileSync(process.env.npm_execpath, 'throw new Error("must not spawn npm on preflight failure");');
  const { prepareWorkiq: prepareBlocked } = resolveMcpServers(['workiq'], null, join(root, 'data-blocked'));
  await assert.rejects(
    prepareBlocked(),
    /WorkIQ npm ci failed: Cannot reach npm registry .*ERR_SSL_SSL\/TLS_ALERT_HANDSHAKE_FAILURE.*TWIN_NPM_REGISTRY/,
  );

  // Explicit npm_config_offline=true skips preflight (0 probes) and lets npm ci attempt cached install.
  const prevOffline = process.env.npm_config_offline;
  process.env.npm_config_offline = 'true';
  const probesBeforeOffline = probedUrls.length;
  writeFileSync(process.env.npm_execpath, `
    const fs = require('node:fs');
    fs.mkdirSync('node_modules/@microsoft/workiq/bin', {recursive:true});
    fs.writeFileSync('node_modules/@microsoft/workiq/bin/workiq.js', '');
  `);
  try {
    const { prepareWorkiq: prepareOffline } = resolveMcpServers(['workiq'], null, join(root, 'data-offline'));
    await prepareOffline();
    assert.equal(probedUrls.length, probesBeforeOffline, 'WorkIQ offline mode must make 0 preflight probes');
  } finally {
    if (prevOffline === undefined) delete process.env.npm_config_offline;
    else process.env.npm_config_offline = prevOffline;
  }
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

test('sessions explicitly pin in-memory MCP OAuth storage and never auto-enable persistent storage', async (t) => {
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

  // CopilotClient uses mode: 'coding-agent' where omitted oauthTokenStorage falls through to persistent storage.
  // All sessions must explicitly pass oauthTokenStorage: 'in-memory'.
  setDiscoveredCliMcpServers({ calendar: { source: 'plugin', transport: 'http', sourcePlugin: 'calendar' } });
  assert.equal(makeCfg().mcp?.oauthTokenStorage, 'in-memory');
  assert.equal(makeCfg({ enableConfigDiscovery: undefined }).mcp?.oauthTokenStorage, 'in-memory');
  assert.equal(makeCfg({ copilotConnectorsEnabled: true }).mcp?.oauthTokenStorage, 'in-memory');

  setDiscoveredCliMcpServers({ notes: { source: 'plugin', transport: 'sse', sourcePlugin: 'notes' } });
  assert.equal(makeCfg().mcp?.oauthTokenStorage, 'in-memory');
  assert.equal(makeCfg({ copilotConnectorsEnabled: true }).mcp?.oauthTokenStorage, 'in-memory');

  // Shared chats, test chats, separate profiles, discovery off, managed children, disabled or overridden servers all pin in-memory storage.
  for (const extra of [
    { isOwnerPersonal: false },
    { isTestChat: true },
    { configDir: join(tmpdir(), 'isolated-copilot-profile') },
    { enableConfigDiscovery: false },
    { managedCreation: { parentSessionId: 'parent', name: 'child' } },
    { disabledMcpServers: ['notes'] },
    { mcpServers: { notes: { type: 'http', url: 'https://override.example.invalid/mcp', tools: ['*'] } } },
  ]) {
    assert.equal(makeCfg(extra).mcp?.oauthTokenStorage, 'in-memory', JSON.stringify(extra));
  }

  // Non-plugin user servers or stdio plugins keep in-memory OAuth storage.
  setDiscoveredCliMcpServers({
    custom: { source: 'user', transport: 'http' },
    localPlugin: { source: 'plugin', transport: 'stdio', sourcePlugin: 'local' },
  });
  assert.equal(makeCfg().mcp?.oauthTokenStorage, 'in-memory');

  // Built-in WorkIQ overrides same-name plugin servers and keeps in-memory storage.
  setDiscoveredCliMcpServers({ workiq: { source: 'plugin', transport: 'http', sourcePlugin: 'workiq' } });
  assert.equal(makeCfg({ mcpServers: { workiq: WORKIQ_STDIO }, builtinMcpIds: ['workiq'] }).mcp?.oauthTokenStorage, 'in-memory');
  assert.equal(makeCfg({ disabledMcpServers: ['workiq'] }).mcp?.oauthTokenStorage, 'in-memory');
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

test('formatBuiltinMcpFallbackReason preserves redacted Server stderr detail beyond 240 chars', () => {
  const syntheticSig = ['synthetic', 'stderr', 'sig', '123456'].join('_');
  const syntheticToken = ['eyJhbGciOiJIUzI1NiJ9', 'eyJzdWIiOiJ0ZXN0In0', syntheticSig].join('.');
  const longPrefix = 'MCP server "workiq" failed to initialize inside Windows MXC ProcessContainer sandbox '
    + '(connection closed: discover response; command: node C:\\Users\\owner\\.twin\\data\\bot\\mcp-workiq\\node_modules\\@microsoft\\workiq\\bin\\workiq.js mcp; '
    + 'last stderr: Node.js v26.15.1)';
  const stderr = [
    'node:internal/modules/cjs/loader:1247 throw err;',
    'Error: EACCES: permission denied, open C:\\Users\\owner\\.twin\\data\\bot\\mcp-workiq\\workiq.js',
    `Authorization: Bearer ${syntheticToken}`,
    'https://storage.example.test/blob?sig=topsecretvalue&se=2099',
    'at Module._load (node:internal/modules/cjs/loader:1059:19)',
    ...Array.from({ length: 12 }, () => 'at stackFrame (node:internal/modules/cjs/loader:999:1)'),
    'code: EACCES_FINAL_TAIL',
    'Node.js v26.15.1',
  ].join('\n');
  const formatted = formatBuiltinMcpFallbackReason(
    `${longPrefix} Server stderr: ${stderr}`,
    'WorkIQ MCP server failed to start.',
  );

  assert.ok(formatted.length <= 600, `expected <= 600 chars, got ${formatted.length}`);
  assert.match(formatted, /Server stderr:/);
  assert.match(formatted, /EACCES: permission denied/);
  assert.match(formatted, /EACCES_FINAL_TAIL/);
  assert.doesNotMatch(formatted, new RegExp(`${syntheticSig}|topsecretvalue`));
  assert.match(formatted, /\[redacted/);

  const noStderr = `MCP startup failed: ${'x'.repeat(700)} ROOT_CAUSE_AT_END`;
  const trimmed = formatBuiltinMcpFallbackReason(noStderr, 'fallback');
  assert.ok(trimmed.length <= 600);
  assert.match(trimmed, /^MCP startup failed:/);
  assert.match(trimmed, /ROOT_CAUSE_AT_END$/);
});

test('buildBuiltinMcpFallbackNotice distinguishes observed sandbox policy, conditional recurrence, and npm vs generic errors', () => {
  const sandboxOutboundDenied = buildBuiltinMcpFallbackNotice({
    serverId: 'workiq',
    phase: 'status-failed',
    reason: 'connection closed: discover response; last stderr: Node.js v26.15.1 Server stderr: Error: EACCES: permission denied',
    sandbox: { mcpSandboxed: true, allowOutbound: false },
  });
  assert.equal(sandboxOutboundDenied.sandboxConfined, true);
  assert.match(sandboxOutboundDenied.notice, /could not start inside the OS sandbox/i);
  assert.match(sandboxOutboundDenied.notice, /Observed sandbox policy:.*sandboxMcpServers: true.*allowOutbound: false/i);
  assert.match(sandboxOutboundDenied.notice, /If the error above is caused by sandbox network or path restrictions/i);
  assert.match(sandboxOutboundDenied.notice, /MCP tools.*Settings → WorkIQ default/);
  assert.match(sandboxOutboundDenied.notice, /global `sandbox` or per-conversation `sandbox\.conversations`/);
  assert.match(sandboxOutboundDenied.notice, /local-overrides\.json/);
  assert.match(sandboxOutboundDenied.notice, /EACCES: permission denied/);
  assert.doesNotMatch(sandboxOutboundDenied.notice, /TWIN_NPM_REGISTRY/);
  assert.doesNotMatch(sandboxOutboundDenied.notice, /Settings → MCP tools/);

  const sandboxTransientTimeout = buildBuiltinMcpFallbackNotice({
    serverId: 'workiq',
    phase: 'status-failed',
    retried: true,
    reason: 'MCP lifecycle negotiation did not complete within 60000 ms',
    sandbox: { mcpSandboxed: true, allowOutbound: true },
  });
  assert.equal(sandboxTransientTimeout.sandboxConfined, true);
  assert.match(sandboxTransientTimeout.notice, /timed out while starting inside the OS sandbox/i);
  assert.match(sandboxTransientTimeout.notice, /Observed sandbox policy:.*sandboxMcpServers: true.*allowOutbound: true/i);
  assert.match(sandboxTransientTimeout.notice, /If the failure was transient, send `\/restart`/);
  assert.match(sandboxTransientTimeout.notice, /if the error above is caused by sandbox path or network restrictions, restarting will repeat it/i);
  assert.match(sandboxTransientTimeout.notice, /sandbox\.conversations/);
  assert.doesNotMatch(sandboxTransientTimeout.notice, /TWIN_NPM_REGISTRY/);

  const unsandboxedPathFailure = buildBuiltinMcpFallbackNotice({
    serverId: 'workiq',
    phase: 'status-failed',
    reason: 'spawn node C:\\Users\\sandbox\\workiq.js failed',
    sandbox: { mcpSandboxed: false },
  });
  assert.equal(unsandboxedPathFailure.sandboxConfined, false);
  assert.match(unsandboxedPathFailure.notice, /\/restart/);
  assert.doesNotMatch(unsandboxedPathFailure.notice, /TWIN_NPM_REGISTRY/);

  for (const nonNpmReason of [
    'Error: ENOENT: no such file or directory, open C:\\work\\missing-config.json',
    'read ECONNRESET',
    'connection closed: discover response',
  ]) {
    const genericFailure = buildBuiltinMcpFallbackNotice({
      serverId: 'workiq',
      phase: 'status-failed',
      reason: nonNpmReason,
    });
    assert.equal(genericFailure.sandboxConfined, false);
    assert.match(genericFailure.notice, /\/restart/);
    assert.doesNotMatch(genericFailure.notice, /TWIN_NPM_REGISTRY/, `unexpected registry advice for: ${nonNpmReason}`);
  }

  const npmFailure = buildBuiltinMcpFallbackNotice({
    serverId: 'workiq',
    phase: 'session-open',
    reason: 'WorkIQ npm ci failed. Check registry access and package integrity.',
  });
  assert.equal(npmFailure.sandboxConfined, false);
  assert.match(npmFailure.notice, /TWIN_NPM_REGISTRY/);
  assert.match(npmFailure.notice, /MCP tools.*Settings → WorkIQ default/);
});

test('ConversationWorker separates host prepareWorkiq npm failures from sandboxed MCP failures and reports connected recovery', async (t) => {
  const defaultSandboxPolicy = resolveSandboxPolicy(undefined);

  // 1. Host-process prepareWorkiq failure does not misclassify as sandbox confinement.
  const installFallbacks = [];
  const installWorker = new ConversationWorker({
    conversationId: 'conv-workiq-install-fail',
    ownerAadId: '11111111-1111-4111-8111-111111111111',
    systemPrompt: 'test',
    workspaceDir: tmpdir(),
    sandbox: defaultSandboxPolicy,
    builtinMcpIds: ['workiq'],
    mcpServers: { workiq: WORKIQ_STDIO },
    prepareWorkiq: async () => { throw new Error('WorkIQ npm ci failed. Check registry access and package integrity.'); },
    clientFactory: async () => ({
      rpc: { sandbox: { getHostSupport: async () => ({ supported: true, capabilities: [] }) } },
      createSession: async () => ({
        sessionId: 'sess-install-fail',
        on: () => () => {},
        send: async () => 'msg-1',
        disconnect: async () => {},
        abort: async () => {},
        getMessages: async () => [],
      }),
    }),
    onSessionId: () => {},
    onReply: async () => {},
    onBuiltinMcpFallback: (info) => installFallbacks.push(info),
  });
  t.after(() => installWorker.shutdownAndWait());
  await installWorker.warmUp();
  assert.equal(installFallbacks.length, 1);
  assert.equal(installFallbacks[0].sandbox, undefined);
  assert.equal(buildBuiltinMcpFallbackNotice(installFallbacks[0]).sandboxConfined, false);
  assert.match(buildBuiltinMcpFallbackNotice(installFallbacks[0]).notice, /TWIN_NPM_REGISTRY/);

  // 2. Sandboxed MCP startup failure reports active sandbox confinement without relaxing sandbox policy.
  const listeners = [];
  let capturedSandbox = null;
  const mcpFallbacks = [];
  const connected = [];
  const mcpWorker = new ConversationWorker({
    conversationId: 'conv-workiq-sandbox-fail',
    ownerAadId: '11111111-1111-4111-8111-111111111111',
    systemPrompt: 'test',
    workspaceDir: tmpdir(),
    sandbox: defaultSandboxPolicy,
    builtinMcpIds: ['workiq'],
    mcpServers: { workiq: WORKIQ_STDIO },
    clientFactory: async () => ({
      rpc: { sandbox: { getHostSupport: async () => ({ supported: true, capabilities: [] }) } },
      createSession: async (cfg) => {
        capturedSandbox = cfg.permissions?.sandbox;
        return {
          sessionId: 'sess-sandbox-fail',
          on: (cb) => { listeners.push(cb); return () => {}; },
          send: async () => 'msg-1',
          disconnect: async () => {},
          abort: async () => {},
          getMessages: async () => [],
          rpc: { mcp: { disable: async () => ({}) } },
        };
      },
    }),
    onSessionId: () => {},
    onReply: async () => {},
    onBuiltinMcpFallback: (info) => mcpFallbacks.push(info),
    onBuiltinMcpConnected: (serverId) => connected.push(serverId),
  });
  t.after(() => mcpWorker.shutdownAndWait());
  await mcpWorker.warmUp();
  assert.deepEqual(capturedSandbox, defaultSandboxPolicy.config, 'sandbox restrictions must remain strictly enforced');
  for (const emit of listeners) {
    emit({
      type: 'session.mcp_server_status_changed',
      data: {
        serverName: 'workiq',
        status: 'failed',
        error: 'connection closed: discover response Server stderr: Error: EACCES: permission denied',
      },
    });
  }
  assert.equal(mcpFallbacks.length, 1);
  assert.deepEqual(mcpFallbacks[0].sandbox, { mcpSandboxed: true, allowOutbound: false });
  assert.deepEqual(connected, []);

  // 3. onBuiltinMcpConnected fires once across mcp_server_status_changed + mcp_servers_loaded.
  const connListeners = [];
  const connEvents = [];
  const connWorker = new ConversationWorker({
    conversationId: 'conv-workiq-connected',
    ownerAadId: '11111111-1111-4111-8111-111111111111',
    systemPrompt: 'test',
    workspaceDir: tmpdir(),
    builtinMcpIds: ['workiq'],
    mcpServers: { workiq: WORKIQ_STDIO },
    clientFactory: async () => ({
      createSession: async () => ({
        sessionId: 'sess-connected',
        on: (cb) => { connListeners.push(cb); return () => {}; },
        send: async () => 'msg-1',
        disconnect: async () => {},
        abort: async () => {},
        getMessages: async () => [],
      }),
    }),
    onSessionId: () => {},
    onReply: async () => {},
    onBuiltinMcpConnected: (serverId) => connEvents.push(serverId),
  });
  t.after(() => connWorker.shutdownAndWait());
  await connWorker.warmUp();
  for (const emit of connListeners) {
    emit({ type: 'session.mcp_servers_loaded', data: { servers: [{ name: 'workiq', status: 'connected' }] } });
    emit({ type: 'session.mcp_server_status_changed', data: { serverName: 'workiq', status: 'connected' } });
  }
  assert.deepEqual(connEvents, ['workiq']);
});

test('Orchestrator + ConversationWorker lifecycle: startup failure -> worker recreation dedupe -> connected reset -> re-failure notice with continuity', async (t) => {
  const db = openDb(':memory:');
  migrate(db);
  const conversations = new ConversationsRepo(db);
  const events = new EventsRepo(db);
  const sent = [];
  const ownerOid = '11111111-1111-4111-8111-111111111111';
  const tenantId = '22222222-2222-4222-8222-222222222222';
  const botAppId = '33333333-3333-4333-8333-333333333333';
  const convId = 'a:owner-1on1-sandbox-lifecycle';
  const syntheticSecret = ['synthetic', 'lifecycle', 'sig', '987654'].join('_');
  const failureError = [
    'connection closed: discover response',
    'Server stderr:',
    'Error: EACCES: permission denied',
    `Authorization: Bearer ${['eyJhbGciOiJIUzI1NiJ9', 'eyJzdWIiOiJ0ZXN0In0', syntheticSecret].join('.')}`,
    'code: EACCES_LIFECYCLE_TAIL',
  ].join('\n');
  const phases = ['fail', 'fail', 'connect', 'fail'];
  let workerSpawns = 0;

  const orchestrator = new Orchestrator({
    conversations,
    events,
    sessions: new SessionsRepo(db),
    pendingEvents: new PendingEventsRepo(db),
    botMessages: new BotMessagesRepo(db),
    members: new ConversationMembersRepo(db),
    users: new GlobalUsersRepo(db),
    mainOverrides: new MainAgentOverridesRepo(db),
    schedules: new SchedulesRepo(db),
    ownerAadId: ownerOid,
    tenantId,
    botAppId,
    sandboxOverride: { enabled: false },
    guardrailSetupPromptEnabled: false,
    relay: {
      sendActivity: async (input) => {
        sent.push(input);
        return { messageId: `msg-${sent.length}` };
      },
    },
    createWorker: (opts) => {
      const mode = phases[workerSpawns++] ?? 'fail';
      let listener = null;
      const sessionId = `sess-lifecycle-${workerSpawns}`;
      let nativeMode = 'interactive';
      const makeSession = (id) => ({
        sessionId: id,
        on: (cb) => { listener = cb; return () => { listener = null; }; },
        send: async () => {
          setImmediate(() => {
            if (mode === 'fail') {
              listener?.({
                type: 'session.mcp_server_status_changed',
                data: { serverName: 'workiq', status: 'failed', error: failureError },
              });
            } else {
              listener?.({
                type: 'session.mcp_server_status_changed',
                data: { serverName: 'workiq', status: 'connected' },
              });
            }
            listener?.({ type: 'assistant.message', data: { content: `<reply>TURN-${workerSpawns}-OK</reply>` } });
            listener?.({ type: 'session.task_complete', data: { summary: `<reply>TURN-${workerSpawns}-OK</reply>` } });
            listener?.({ type: 'session.idle', data: {} });
          });
          return `sdk-msg-${workerSpawns}`;
        },
        disconnect: async () => {},
        abort: async () => {},
        getMessages: async () => [],
        rpc: {
          mcp: { disable: async () => ({}) },
          mode: {
            set: async (req) => {
              nativeMode = typeof req === 'string' ? req : (req?.mode ?? nativeMode);
              return { modeApplied: true };
            },
            get: async () => nativeMode,
          },
          permissions: { getMode: async () => ({ mode: 'manual' }), configure: async () => ({ success: true }) },
        },
      });
      const fakeClient = {
        rpc: { sandbox: { getHostSupport: async () => ({ supported: true, capabilities: [] }) } },
        createSession: async () => makeSession(sessionId),
        resumeSession: async (existingId) => makeSession(existingId),
      };
      return new ConversationWorker({
        ...opts,
        prepareWorkiq: undefined,
        copilotConnectorsEnabled: false,
        clientFactory: async () => fakeClient,
      });
    },
  });
  t.after(async () => {
    await orchestrator.shutdown();
    db.close();
  });

  conversations.setOwnerOid(ownerOid);
  conversations.upsertOnActivity({
    id: convId,
    kind: 'personal',
    serviceUrl: 'https://example.invalid/',
    tenantId,
    personalIdentity: { tenantId, botAppId, userId: ownerOid },
  });
  conversations.setEnabledBuiltinMcp(convId, ['workiq']);

  const runTurn = async (idx) => {
    const marker = `TURN-${idx}-OK`;
    await orchestrator.handle({
      conversationId: convId,
      kind: 'personal',
      serviceUrl: 'https://example.invalid/',
      tenantId,
      text: `ping ${idx}`,
      actorName: 'Owner',
      actorAadId: ownerOid,
      provenanceSource: 'teams',
      eventSource: 'user',
      activityId: `act-${idx}`,
    });
    const deadline = Date.now() + 5_000;
    while (Date.now() < deadline) {
      if (sent.some((m) => (m.activity?.text ?? '').includes(marker))) break;
      await new Promise((r) => setTimeout(r, 15));
    }
    assert.ok(sent.some((m) => (m.activity?.text ?? '').includes(marker)), `expected ${marker} reply`);
    await new Promise((r) => setTimeout(r, 30));
  };

  const fallbackNotices = () => sent.filter((m) => (m.activity?.text ?? '').includes('⚠️ **WorkIQ'));

  await runTurn(1);
  assert.equal(workerSpawns, 1);
  assert.equal(fallbackNotices().length, 1);
  assert.match(fallbackNotices()[0].activity.text, /EACCES_LIFECYCLE_TAIL/);
  assert.doesNotMatch(fallbackNotices()[0].activity.text, new RegExp(syntheticSecret));
  assert.doesNotMatch(fallbackNotices()[0].activity.text, /TWIN_NPM_REGISTRY/);

  await orchestrator.restartConversationWorker(convId);
  await runTurn(2);
  assert.equal(workerSpawns, 2);
  assert.equal(fallbackNotices().length, 1, 'identical failure after worker recreation must be suppressed');

  await orchestrator.restartConversationWorker(convId);
  await runTurn(3);
  assert.equal(workerSpawns, 3);
  assert.equal(fallbackNotices().length, 1);

  await orchestrator.restartConversationWorker(convId);
  await runTurn(4);
  assert.equal(workerSpawns, 4);
  assert.equal(fallbackNotices().length, 2, 'failure after WorkIQ connected recovery must emit a fresh notice');
});

test('Orchestrator clears cached WorkIQ fallback fingerprint when initial Teams delivery fails', async (t) => {
  const db = openDb(':memory:');
  migrate(db);
  const conversations = new ConversationsRepo(db);
  const events = new EventsRepo(db);
  const ownerOid = '11111111-1111-4111-8111-111111111111';
  const tenantId = '22222222-2222-4222-8222-222222222222';
  const botAppId = '33333333-3333-4333-8333-333333333333';
  const convId = 'a:owner-1on1-fallback-delivery-fail';
  let attempts = 0;
  const delivered = [];

  const orchestrator = new Orchestrator({
    conversations,
    events,
    sessions: new SessionsRepo(db),
    pendingEvents: new PendingEventsRepo(db),
    botMessages: new BotMessagesRepo(db),
    members: new ConversationMembersRepo(db),
    users: new GlobalUsersRepo(db),
    mainOverrides: new MainAgentOverridesRepo(db),
    schedules: new SchedulesRepo(db),
    ownerAadId: ownerOid,
    tenantId,
    botAppId,
    guardrailSetupPromptEnabled: false,
    relay: {
      sendActivity: async (input) => {
        attempts += 1;
        if (attempts === 1) throw new Error('relay temporarily unavailable');
        delivered.push(input);
        return { messageId: `msg-${attempts}` };
      },
    },
  });
  t.after(async () => {
    await orchestrator.shutdown();
    db.close();
  });

  conversations.setOwnerOid(ownerOid);
  conversations.upsertOnActivity({
    id: convId,
    kind: 'personal',
    serviceUrl: 'https://example.invalid/',
    tenantId,
    personalIdentity: { tenantId, botAppId, userId: ownerOid },
  });
  const ownerConv = conversations.getEffective(convId);
  const info = {
    serverId: 'workiq',
    phase: 'status-failed',
    reason: 'connection closed: discover response Server stderr: Error: EACCES: permission denied',
    sandbox: { mcpSandboxed: true, allowOutbound: false },
  };

  // 1st attempt fails delivery -> fingerprint is cleared.
  orchestrator.handleBuiltinMcpFallback(ownerConv, info);
  await new Promise((r) => setTimeout(r, 40));
  assert.equal(attempts, 1);
  assert.equal(delivered.length, 0);

  // 2nd identical failure retries delivery and succeeds.
  orchestrator.handleBuiltinMcpFallback(ownerConv, info);
  await new Promise((r) => setTimeout(r, 40));
  assert.equal(attempts, 2);
  assert.equal(delivered.length, 1);

  // 3rd identical failure after successful delivery is suppressed.
  orchestrator.handleBuiltinMcpFallback(ownerConv, info);
  await new Promise((r) => setTimeout(r, 40));
  assert.equal(attempts, 2, 'identical failure after confirmed delivery must be suppressed');
  assert.equal(delivered.length, 1);
});
