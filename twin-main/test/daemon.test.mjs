// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { existsSync, mkdirSync, mkdtempSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:http';
import os from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';

import {
  canonicalDataRoot,
  daemonLockPath,
  daemonPipePath,
} from '../dist/daemon/protocol.js';
import { loadOrMigrateMachineConfig, machineConfigPath, patchMachineConfig } from '../dist/daemon/machine-config.js';
import { startDaemonServer } from '../dist/daemon/server.js';
import { attachBotToDaemon, DaemonClient, ensureDaemonRunning } from '../dist/daemon/client.js';
import { SETTINGS_ENTRIES, SETTINGS_GROUPS, matchesSetting } from '../src/web/static/settings-navigation.js';

function makeTempRoot(t, prefix = 'twin-daemon-test-') {
  const dir = mkdtempSync(join(os.tmpdir(), prefix));
  t.after(() => {
    rmSync(dir, { recursive: true, force: true });
  });
  return dir;
}

function writeBotConfig(root, botAppId, { displayName, ownerOid, ownerUpn = 'owner@contoso.test', lastPort } = {}) {
  const dir = join(root, botAppId);
  mkdirSync(dir, { recursive: true });
  writeFileSync(
    join(dir, 'config.json'),
    JSON.stringify({
      version: 1,
      botAppId,
      displayName: displayName ?? botAppId.slice(0, 8),
      ownerOid: ownerOid ?? '11111111-1111-1111-1111-111111111111',
      ownerUpn,
      relayUrl: 'ws://127.0.0.1:19999',
      relayPublicBaseUrl: 'http://127.0.0.1:19999',
      aadTenantId: '22222222-2222-2222-2222-222222222222',
      aadAudience: 'api://test',
      aadScope: 'api://test/.default',
      createdAt: Date.now(),
      importedAt: Date.now(),
    }, null, 2),
    'utf8',
  );
  if (lastPort) {
    writeFileSync(join(dir, 'last-port.json'), JSON.stringify({ port: lastPort }), 'utf8');
  }
  return dir;
}

test('protocol: isolates pipe and lock paths strictly by dataRoot', () => {
  const fakeHome = process.platform === 'win32' ? 'C:\\Users\\alice' : '/home/alice';
  const defaultRoot = join(fakeHome, '.twin', 'data');
  const devRoot = process.platform === 'win32' ? 'C:\\src\\twinx\\data' : '/src/twinx/data';

  assert.notEqual(canonicalDataRoot(defaultRoot), canonicalDataRoot(devRoot));
  assert.notEqual(daemonPipePath(defaultRoot), daemonPipePath(devRoot));
  assert.notEqual(daemonLockPath(defaultRoot), daemonLockPath(devRoot));
});

test('daemon server: two dataRoots stay isolated, enforces ownerOid, and auto-exits when last bot unregisters', async (t) => {
  const root1 = makeTempRoot(t, 'twin-daemon-r1-');
  const root2 = makeTempRoot(t, 'twin-daemon-r2-');

  const ownerA = 'aaaa1111-1111-1111-1111-111111111111';
  const ownerB = 'bbbb2222-2222-2222-2222-222222222222';
  const botA1Dir = writeBotConfig(root1, '11111111-0000-0000-0000-000000000001', { displayName: 'Alpha', ownerOid: ownerA, lastPort: 19321 });
  const botA2Dir = writeBotConfig(root1, '11111111-0000-0000-0000-000000000002', { displayName: 'Beta', ownerOid: ownerA, lastPort: 19322 });
  writeBotConfig(root1, '22222222-0000-0000-0000-000000000001', { displayName: 'OtherOwner', ownerOid: ownerB, lastPort: 19323 });
  writeBotConfig(root2, '33333333-0000-0000-0000-000000000001', { displayName: 'Isolated', ownerOid: ownerA, lastPort: 19324 });

  let autoExited1 = false;
  const d1 = await startDaemonServer({
    dataRoot: root1,
    autoExitOnEmpty: true,
    emptyExitDelayMs: 80,
    onAutoExit: () => { autoExited1 = true; },
  });
  const d2 = await startDaemonServer({
    dataRoot: root2,
    autoExitOnEmpty: false,
  });
  t.after(async () => {
    await d1.stop();
    await d2.stop();
  });

  const c1 = new DaemonClient(root1);
  const c2 = new DaemonClient(root2);

  const h1 = await c1.health();
  const h2 = await c2.health();
  assert.equal(h1.ok, true);
  assert.equal(h2.ok, true);
  assert.notEqual(h1.pipePath, h2.pipePath);

  await c1.registerBot({
    botAppId: '11111111-0000-0000-0000-000000000001',
    displayName: 'Alpha',
    ownerOid: ownerA,
    dataDir: botA1Dir,
    pid: process.pid,
    port: 19321,
    version: '0.9.25',
    devTunnelEnabled: false,
  });
  await c1.registerBot({
    botAppId: '11111111-0000-0000-0000-000000000002',
    displayName: 'Beta',
    ownerOid: ownerA,
    dataDir: botA2Dir,
    pid: process.pid,
    port: 19322,
    version: '0.9.25',
    devTunnelEnabled: false,
  });

  const listA = await c1.listBots(ownerA);
  assert.deepEqual(listA.bots.map((b) => b.displayName), ['Alpha', 'Beta']);
  const listRoot2 = await c2.listBots(ownerA);
  assert.deepEqual(listRoot2.bots.map((b) => b.displayName), ['Isolated']);

  // Cross-owner control MUST be rejected with 403
  await assert.rejects(
    () => c1.stopBot('22222222-0000-0000-0000-000000000001', { ownerOid: ownerA }),
    (err) => err.status === 403,
  );

  // Unregister first bot -> daemon stays alive
  await c1.unregisterBot('11111111-0000-0000-0000-000000000001', process.pid);
  await new Promise((r) => setTimeout(r, 150));
  assert.equal(autoExited1, false);
  assert.equal(await c1.isAlive(), true);

  // Unregister last bot -> daemon auto-exits cleanly & removes lockfile; d2 remains untouched
  await c1.unregisterBot('11111111-0000-0000-0000-000000000002', process.pid);
  await new Promise((r) => setTimeout(r, 250));
  assert.equal(autoExited1, true);
  assert.equal(existsSync(d1.lockPath), false, 'daemon lock must be cleaned up on auto-exit');
  assert.equal(await c2.isAlive(), true, 'other dataRoot daemon must stay completely unaffected');
});

test('E2E detached daemon process: ensureDaemonRunning spawns real entry.js and auto-exits on last unregister', async (t) => {
  const root = makeTempRoot(t, 'twin-daemon-e2e-');
  const ownerA = 'cccc3333-3333-3333-3333-333333333333';
  const botId = '44444444-0000-0000-0000-000000000001';
  const botDir = writeBotConfig(root, botId, { displayName: 'E2EBot', ownerOid: ownerA });

  const fakeBotHttp = createServer((req, res) => {
    if (req.url === '/api/healthz') {
      res.writeHead(200, { 'content-type': 'application/json' });
      res.end(JSON.stringify({ ok: true, ready: true, pid: process.pid, version: '0.9.25', port, botAppId: botId, dataDir: botDir, busy: false, updateIdle: true, relayConnected: true }));
      return;
    }
    res.writeHead(404);
    res.end();
  });
  await new Promise((r) => fakeBotHttp.listen(0, '127.0.0.1', r));
  const port = fakeBotHttp.address().port;
  t.after(() => fakeBotHttp.close());

  const client = await ensureDaemonRunning(root, { waitMs: 8000 });
  assert.ok(client, 'ensureDaemonRunning must spawn and connect to real detached daemon');
  t.after(async () => {
    try { await client.shutdown(); } catch { /* may already have exited */ }
  });

  const session = await attachBotToDaemon({
    client,
    botAppId: botId,
    displayName: 'E2EBot',
    ownerOid: ownerA,
    dataDir: botDir,
    port,
    version: '0.9.25',
    devTunnelEnabled: false,
    onUrl: () => {},
  });

  const diag = await client.getDiagnostics(ownerA);
  assert.equal(diag.ok, true);
  assert.deepEqual(diag.capabilities, {
    devtunnel: false,
    autoUpdate: false,
    keepWarm: false,
    tokenBroker: false,
  });
  assert.equal(diag.bots.length, 1);
  assert.equal(diag.bots[0].displayName, 'E2EBot');
  assert.equal(diag.bots[0].running, true);
  assert.equal(diag.bots[0].ready, true);
  assert.equal(diag.bots[0].port, port);

  await session.unregister();
  const deadline = Date.now() + 5000;
  let alive = true;
  let lockExists = true;
  while (Date.now() < deadline) {
    alive = await client.isAlive();
    lockExists = existsSync(daemonLockPath(root));
    if (!alive && !lockExists) break;
    await new Promise((r) => setTimeout(r, 150));
  }
  assert.equal(alive, false, 'detached twin-daemon should exit automatically after last bot unregisters');
  assert.equal(lockExists, false, 'lock file should be removed after exit');
});

test('Console UI navigation exposes This machine group with OSS machine-scoped entries', () => {
  const group = SETTINGS_GROUPS.find((g) => g.id === 'machine');
  assert.ok(group, 'SETTINGS_GROUPS must include machine group');
  assert.equal(SETTINGS_ENTRIES['machine-bots'].scope, 'machine');
  assert.equal(SETTINGS_ENTRIES['machine-health'].scope, 'machine');
  assert.equal(matchesSetting(SETTINGS_ENTRIES['machine-bots'], '本机'), true);
  assert.equal(matchesSetting(SETTINGS_ENTRIES['machine-health'], 'daemon'), true);
});

test('machine-config: skips legacy overrides when migrateLegacyOverrides is false and persists explicit saves', async (t) => {
  const root = makeTempRoot(t, 'twin-daemon-cfg-');
  const d1 = writeBotConfig(root, '11111111-0000-0000-0000-000000000001', { displayName: 'FreshBot' });
  writeFileSync(join(d1, 'local-overrides.json'), JSON.stringify({ autoUpdate: true, autoUpdateChannel: 'preview' }), 'utf8');

  const initial = await loadOrMigrateMachineConfig(root, { migrateLegacyOverrides: false });
  assert.equal(initial.autoUpdate, false);
  assert.equal(initial.updateChannel, 'stable');
  assert.equal(initial.keepWarm.enabled, false);
  assert.equal(existsSync(machineConfigPath(root)), true);

  const updated = await patchMachineConfig(root, { updateChannel: 'preview' }, { migrateLegacyOverrides: false });
  assert.equal(updated.updateChannel, 'preview');
  const reloaded = await loadOrMigrateMachineConfig(root, { migrateLegacyOverrides: false });
  assert.equal(reloaded.updateChannel, 'preview');
});

test('E2E Express /api/machine/* proxy enforces ownerOid and serves Core-only daemon summary', async (t) => {
  const root = makeTempRoot(t, 'twin-daemon-express-');
  const ownerA = 'aaaa1111-1111-1111-1111-111111111111';
  const ownerB = 'bbbb2222-2222-2222-2222-222222222222';
  const botAId = '55555555-0000-0000-0000-000000000001';
  const botA2Id = '55555555-0000-0000-0000-000000000002';
  const botBId = '66666666-0000-0000-0000-000000000001';
  const botADir = writeBotConfig(root, botAId, { displayName: 'ConsoleBotA', ownerOid: ownerA });
  writeFileSync(join(botADir, 'local-overrides.json'), JSON.stringify({ shortcutsBootstrappedAt: Date.now() }), 'utf8');
  writeBotConfig(root, botA2Id, { displayName: 'SiblingBotA2', ownerOid: ownerA });
  writeBotConfig(root, botBId, { displayName: 'ForeignOwnerBotB', ownerOid: ownerB });

  const probeSrv = createServer();
  await new Promise((r) => probeSrv.listen(0, '127.0.0.1', r));
  const freePort = probeSrv.address().port;
  await new Promise((r) => probeSrv.close(r));

  const daemon = await startDaemonServer({
    dataRoot: root,
    autoExitOnEmpty: false,
  });
  const daemonClient = new DaemonClient(root);
  t.after(async () => { await daemon.stop(); });

  const { resolveConfigPaths } = await import('../dist/config.js');
  const { startServer } = await import('../dist/server.js');
  const prevNoRelay = process.env.TWIN_NO_OPEN;
  process.env.TWIN_NO_OPEN = '1';
  t.after(() => {
    if (prevNoRelay === undefined) delete process.env.TWIN_NO_OPEN;
    else process.env.TWIN_NO_OPEN = prevNoRelay;
  });

  const srv = await startServer({
    port: freePort,
    paths: resolveConfigPaths(botADir),
    rootDir: root,
    botAppId: botAId,
    daemonClient,
    tokenSourceFactory: () => ({
      lastPath: 'mock',
      async ensureToken() { throw new Error('offline-test-token'); },
      invalidateRejectedToken() {},
    }),
  });
  t.after(async () => { await srv.close(); });

  let summary;
  for (let i = 0; i < 20; i++) {
    const resp = await fetch(`http://127.0.0.1:${srv.port}/api/machine/summary`);
    assert.equal(resp.status, 200);
    summary = await resp.json();
    if (summary.bots?.some((b) => b.botAppId === botAId && b.running)) break;
    await new Promise((r) => setTimeout(r, 100));
  }

  assert.equal(summary.ok, true);
  assert.equal(summary.currentBotAppId, botAId);
  assert.deepEqual(summary.capabilities, {
    devtunnel: false,
    autoUpdate: false,
    keepWarm: false,
    tokenBroker: false,
  });
  assert.deepEqual(
    summary.bots.map((b) => b.displayName),
    ['ConsoleBotA', 'SiblingBotA2'],
    'must return only same-owner bots in this dataRoot',
  );
  const currentBot = summary.bots.find((b) => b.botAppId === botAId);
  assert.equal(currentBot.running, true);
  assert.equal(currentBot.port, srv.port);
  assert.equal(summary.update, null);

  // Attempting to stop another owner's bot via Console proxy must fail with 403
  const forbidden = await fetch(`http://127.0.0.1:${srv.port}/api/machine/bots/${botBId}/stop`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: '{}',
  });
  assert.equal(forbidden.status, 403);
});

test('Core-only daemon defaults: zero optional extensions mounted and disabled extension routes return 501', async (t) => {
  const root = makeTempRoot(t, 'twin-daemon-core-only-');
  const ownerA = 'aaaa1111-1111-1111-1111-111111111111';
  const botDir = writeBotConfig(root, '88888888-0000-0000-0000-000000000001', { displayName: 'CoreOnlyBot', ownerOid: ownerA });
  writeFileSync(join(botDir, 'local-overrides.json'), JSON.stringify({ autoUpdate: true, autoUpdateChannel: 'preview' }), 'utf8');

  const daemon = await startDaemonServer({
    dataRoot: root,
    autoExitOnEmpty: false,
  });
  t.after(async () => { await daemon.stop(); });

  const client = new DaemonClient(root);
  const health = await client.health();
  assert.deepEqual(health.capabilities, {
    devtunnel: false,
    autoUpdate: false,
    keepWarm: false,
    tokenBroker: false,
  });

  // OSS default skips legacy local-overrides.json migration
  const cfg = await client.getMachineConfig();
  assert.equal(cfg.config.autoUpdate, false);
  assert.equal(cfg.config.updateChannel, 'stable');

  const reg = await client.registerBot({
    botAppId: '88888888-0000-0000-0000-000000000001',
    displayName: 'CoreOnlyBot',
    ownerOid: ownerA,
    dataDir: botDir,
    pid: process.pid,
    port: 7399,
    version: '0.9.25',
    devTunnelEnabled: false,
  });
  assert.equal(reg.ok, true);
  assert.equal(reg.tunnelId, null);

  const updStatus = await client.getUpdateStatus(ownerA);
  assert.equal(updStatus.update, null);
  await assert.rejects(() => client.checkUpdate(), (err) => err.status === 501);
  await assert.rejects(() => client.reconnectDevtunnel(ownerA), (err) => err.status === 501);
});

test('stopBotGracefully passes verified pid to /api/prepare-stop and refuses reused-port botAppId mismatch', async (t) => {
  const root = makeTempRoot(t, 'twin-daemon-p0-1-');
  const ownerA = 'aaaa1111-1111-1111-1111-111111111111';
  const bot1Id = '11111111-0000-0000-0000-000000000011';
  const bot2Id = '22222222-0000-0000-0000-000000000022';
  const d1 = writeBotConfig(root, bot1Id, { displayName: 'StoppedBot1', ownerOid: ownerA });
  const d2 = writeBotConfig(root, bot2Id, { displayName: 'ReusingBot2', ownerOid: ownerA });

  const { spawn } = await import('node:child_process');
  const child = spawn(process.execPath, ['-e', 'setInterval(() => {}, 1000)'], { stdio: 'ignore', windowsHide: true });
  t.after(() => { try { child.kill('SIGKILL'); } catch {} });

  const prepareBodies = [];
  const srv = createServer((req, res) => {
    if (req.url === '/api/healthz') {
      res.writeHead(200, { 'content-type': 'application/json' });
      res.end(JSON.stringify({
        ok: true, ready: true, pid: child.pid, version: '0.9.25', botAppId: bot2Id,
        relayConnected: true, uiMounted: true, busy: false, updateIdle: true,
      }));
      return;
    }
    if (req.url === '/api/prepare-stop' && req.method === 'POST') {
      const chunks = [];
      req.on('data', (c) => chunks.push(c));
      req.on('end', () => {
        const body = JSON.parse(Buffer.concat(chunks).toString('utf8'));
        prepareBodies.push(body);
        if (body.pid !== child.pid) {
          res.writeHead(409, { 'content-type': 'application/json' });
          res.end(JSON.stringify({ error: 'STALE_PROCESS' }));
          return;
        }
        res.writeHead(200, { 'content-type': 'application/json' });
        res.end(JSON.stringify({ ok: true, pid: child.pid }));
      });
      return;
    }
    res.writeHead(404);
    res.end();
  });
  await new Promise((r) => srv.listen(0, '127.0.0.1', r));
  t.after(() => srv.close());
  const sharedPort = srv.address().port;

  writeFileSync(join(d1, 'last-port.json'), JSON.stringify({ port: sharedPort }), 'utf8');

  const daemon = await startDaemonServer({ dataRoot: root, autoExitOnEmpty: false });
  t.after(async () => { await daemon.stop(); });
  const client = new DaemonClient(root);
  await client.registerBot({ botAppId: bot2Id, displayName: 'ReusingBot2', ownerOid: ownerA, dataDir: d2, pid: child.pid, port: sharedPort, version: '0.9.25', devTunnelEnabled: false });

  const { bots } = await client.listBots(ownerA);
  const b1 = bots.find((b) => b.botAppId === bot1Id);
  const b2 = bots.find((b) => b.botAppId === bot2Id);
  assert.equal(b1.running, false, 'StoppedBot1 must NOT adopt ReusingBot2 PID on reused port');
  assert.equal(b1.pid, null);
  assert.equal(b2.running, true);
  assert.equal(b2.pid, child.pid);

  const stopRes = await client.stopBot(bot2Id, { ownerOid: ownerA });
  assert.equal(stopRes.ok, true);
  assert.equal(prepareBodies.length, 1);
  assert.equal(prepareBodies[0].pid, child.pid, '/api/prepare-stop must receive verified PID');
});

test('attachBotToDaemon re-registers automatically after daemon replacement', async (t) => {
  const root = makeTempRoot(t, 'twin-daemon-rereg-');
  const ownerA = 'aaaa1111-1111-1111-1111-111111111111';
  const botId = '77777777-0000-0000-0000-0000000000r1';
  const botDir = writeBotConfig(root, botId, { displayName: 'HeartbeatBot', ownerOid: ownerA });

  const daemon1 = await startDaemonServer({ dataRoot: root, autoExitOnEmpty: false });
  const client = new DaemonClient(root);
  const session = await attachBotToDaemon({
    client,
    botAppId: botId,
    displayName: 'HeartbeatBot',
    ownerOid: ownerA,
    dataDir: botDir,
    port: 7499,
    version: '0.9.25',
    devTunnelEnabled: false,
    onUrl: () => {},
    heartbeatIntervalMs: 60,
  });
  t.after(async () => { await session.unregister(); });

  assert.equal((await client.listBots(ownerA)).bots.find((b) => b.botAppId === botId)?.daemonManaged, true);

  await daemon1.stop();
  const daemon2 = await startDaemonServer({ dataRoot: root, autoExitOnEmpty: false });
  t.after(async () => { await daemon2.stop(); });

  let reregistered = false;
  const deadline = Date.now() + 2000;
  while (Date.now() < deadline) {
    const bots = (await client.listBots(ownerA)).bots;
    if (bots.find((b) => b.botAppId === botId)?.daemonManaged === true) {
      reregistered = true;
      break;
    }
    await new Promise((r) => setTimeout(r, 50));
  }
  assert.equal(reregistered, true, 'bot must auto-re-register on fresh replacement daemon');
});

test('daemon IPC redacts unexpected 500 errors and enforces 0o600 UDS permissions on POSIX', async (t) => {
  const root = makeTempRoot(t, 'twin-daemon-sec-');
  const daemon = await startDaemonServer({
    dataRoot: root,
    autoExitOnEmpty: false,
    extensions: {
      updater: {
        start() {},
        stop() {},
        async tick() {},
        notifyConfigChanged() {},
        async getStatus() { throw new Error('sensitive internal path C:\\secret\\token'); },
        async triggerCheck() { throw new Error('sensitive internal path'); },
        async applyNow() { return { ok: false, targetVersion: '', restartedCount: 0 }; },
      },
    },
  });
  t.after(async () => { await daemon.stop(); });

  if (process.platform !== 'win32') {
    const mode = statSync(daemon.pipePath).mode & 0o777;
    assert.equal(mode, 0o600, 'POSIX daemon UDS socket must be restricted to owner-only 0o600');
  }

  const client = new DaemonClient(root);
  await assert.rejects(
    () => client.getUpdateStatus(),
    (err) => err.status === 500 && err.message === 'Internal daemon error',
  );
});

test('Express /api/machine/bots/:self/stop and /restart return 202 and defer daemon call until response finishes', async (t) => {
  const root = makeTempRoot(t, 'twin-daemon-self-');
  const ownerA = 'aaaa1111-1111-1111-1111-111111111111';
  const botId = '99999999-0000-0000-0000-000000000001';
  const botDir = writeBotConfig(root, botId, { displayName: 'SelfBot', ownerOid: ownerA });
  writeFileSync(join(botDir, 'local-overrides.json'), JSON.stringify({ shortcutsBootstrappedAt: Date.now() }), 'utf8');

  const probeSrv = createServer();
  await new Promise((r) => probeSrv.listen(0, '127.0.0.1', r));
  const freePort = probeSrv.address().port;
  await new Promise((r) => probeSrv.close(r));

  const deferredCalls = [];
  const fakeDaemonClient = {
    async isAlive() { return true; },
    async health() {
      return {
        ok: true, protocolVersion: 1, pid: process.pid, version: '0.9.25',
        dataRoot: root, pipePath: 'fake', startedAt: Date.now(), uptimeMs: 1,
        nodeVersion: process.version, platform: process.platform, arch: process.arch,
        botCount: 1, runningBotCount: 1,
        capabilities: { devtunnel: false, autoUpdate: false, keepWarm: false, tokenBroker: false },
        devtunnel: { state: 'idle', tunnelId: null, cluster: null, partitionedAuth: false, user: null, maxPorts: 10, ports: [], error: null, lastRestartAt: null },
      };
    },
    async registerBot() { return { ok: true, daemonPid: process.pid, daemonStartedAt: Date.now(), botAppId: botId, port: freePort, tunnelId: null, tunnelUrl: null, partitionedAuth: false, devtunnelState: 'idle' }; },
    async unregisterBot() { return { ok: true }; },
    async stopBot(id, opts) { deferredCalls.push({ action: 'stop', id, opts }); return { ok: true, stopped: true }; },
    async restartBot(id, opts) { deferredCalls.push({ action: 'restart', id, opts }); return { ok: true, restarted: true }; },
  };

  const { resolveConfigPaths } = await import('../dist/config.js');
  const { startServer } = await import('../dist/server.js');
  const prevNoOpen = process.env.TWIN_NO_OPEN;
  process.env.TWIN_NO_OPEN = '1';
  t.after(() => {
    if (prevNoOpen === undefined) delete process.env.TWIN_NO_OPEN;
    else process.env.TWIN_NO_OPEN = prevNoOpen;
  });

  const srv = await startServer({
    port: freePort,
    paths: resolveConfigPaths(botDir),
    rootDir: root,
    botAppId: botId,
    daemonClient: fakeDaemonClient,
    tokenSourceFactory: () => ({
      lastPath: 'mock',
      async ensureToken() { throw new Error('offline-test-token'); },
      invalidateRejectedToken() {},
    }),
  });
  t.after(async () => { await srv.close(); });

  const stopResp = await fetch(`http://127.0.0.1:${srv.port}/api/machine/bots/${botId}/stop`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: '{}',
  });
  assert.equal(stopResp.status, 202);
  const stopBody = await stopResp.json();
  assert.deepEqual(stopBody, { ok: true, self: true, accepted: true, action: 'stop' });

  const restartResp = await fetch(`http://127.0.0.1:${srv.port}/api/machine/bots/${botId}/restart`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: '{}',
  });
  assert.equal(restartResp.status, 202);
  const restartBody = await restartResp.json();
  assert.deepEqual(restartBody, { ok: true, self: true, accepted: true, action: 'restart' });

  // Wait briefly for res.once('finish') callbacks
  for (let i = 0; i < 20 && deferredCalls.length < 2; i++) {
    await new Promise((r) => setTimeout(r, 25));
  }
  assert.equal(deferredCalls.length, 2);
  assert.equal(deferredCalls[0].action, 'stop');
  assert.equal(deferredCalls[0].id, botId);
  assert.equal(deferredCalls[0].opts.ownerOid, ownerA);
  assert.equal(deferredCalls[1].action, 'restart');
  assert.equal(deferredCalls[1].id, botId);
});

test('daemon aggregates per-bot activeThreads and sanitizes URLs from bot /api/healthz', async (t) => {
  const root = makeTempRoot(t);
  const ownerA = '11111111-1111-4111-8111-111111111111';
  const botId = 'aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa';

  let activeThreadsPayload = [
    {
      conversationId: '19:abc@thread.tacv2;messageid=123',
      title: 'Team Channel · Active Thread',
      kind: 'channel',
      inFlight: true,
      pendingDepth: 2,
      detail: 'Active turn · 2 queued',
      consolePath: '#/conversations/19%3Aabc%40thread.tacv2%3Bmessageid%3D123',
      teamsThreadUrl: 'https://teams.microsoft.com/l/message/19%3Aabc%40thread.tacv2/123?parentMessageId=123',
      currentTurnMessage: 'Please review the release checklist '.repeat(12),
      actorName: 'Alice Example',
      source: 'teams',
      startedAt: Date.now() - 5000,
    },
    {
      conversationId: '19:unsafe@thread.tacv2',
      title: 'Bad URL Thread',
      inFlight: true,
      pendingDepth: 0,
      detail: 'Busy',
      consolePath: 'javascript:alert(1)',
      teamsThreadUrl: 'javascript:alert(1)',
      currentTurnMessage: null,
      actorName: null,
      source: 'teams',
      startedAt: null,
    },
  ];

  const stub = createServer((req, res) => {
    if (req.url === '/api/healthz') {
      res.writeHead(200, { 'content-type': 'application/json' });
      res.end(JSON.stringify({
        ok: true,
        ready: true,
        pid: process.pid,
        version: '0.9.40',
        botAppId: botId,
        relayConnected: true,
        busy: activeThreadsPayload.length > 0,
        activeThreadCount: activeThreadsPayload.length,
        pendingPermissionCount: activeThreadsPayload.length > 0 ? 1 : 0,
        activeThreads: activeThreadsPayload,
        updateIdle: activeThreadsPayload.length === 0,
        updateIdleReason: activeThreadsPayload.length > 0 ? '1 active turn' : null,
        idleMs: 0,
      }));
      return;
    }
    res.writeHead(404);
    res.end();
  });
  await new Promise((resolve) => stub.listen(0, '127.0.0.1', resolve));
  t.after(() => {
    stub.closeAllConnections?.();
    return new Promise((resolve) => stub.close(resolve));
  });
  const port = stub.address().port;

  writeBotConfig(root, botId, { displayName: 'Active Bot', ownerOid: ownerA, lastPort: port });

  const daemon = await startDaemonServer({ dataRoot: root, autoExitOnEmpty: false });
  t.after(async () => { await daemon.stop(); });
  const client = new DaemonClient(root);

  const list1 = await client.listBots(ownerA);
  assert.equal(list1.bots.length, 1);
  const bot = list1.bots[0];
  assert.equal(bot.running, true);
  assert.equal(bot.busy, true);
  assert.equal(bot.activeThreadCount, 2);
  assert.equal(bot.pendingPermissionCount, 1);
  assert.equal(bot.activeThreads.length, 2);

  assert.equal(bot.activeThreads[0].title, 'Team Channel · Active Thread');
  assert.equal(bot.activeThreads[0].inFlight, true);
  assert.equal(bot.activeThreads[0].pendingDepth, 2);
  assert.equal(
    bot.activeThreads[0].conversationUrl,
    `http://127.0.0.1:${port}/#/conversations/19%3Aabc%40thread.tacv2%3Bmessageid%3D123`,
  );
  assert.equal(
    bot.activeThreads[0].teamsThreadUrl,
    'https://teams.microsoft.com/l/message/19%3Aabc%40thread.tacv2/123?parentMessageId=123',
  );
  assert.equal(bot.activeThreads[0].actorName, 'Alice Example');
  assert.ok(bot.activeThreads[0].currentTurnMessage.length <= 240);
  assert.ok(bot.activeThreads[0].currentTurnMessage.endsWith('…'));

  // Unsafe consolePath and teamsThreadUrl must be stripped to null
  assert.equal(bot.activeThreads[1].consolePath, null);
  assert.equal(bot.activeThreads[1].conversationUrl, null);
  assert.equal(bot.activeThreads[1].teamsThreadUrl, null);

  // When bot becomes idle, activeThreadCount and activeThreads clear
  activeThreadsPayload = [];
  const list2 = await client.listBots(ownerA);
  assert.equal(list2.bots[0].busy, false);
  assert.equal(list2.bots[0].activeThreadCount, 0);
  assert.equal(list2.bots[0].pendingPermissionCount, 0);
  assert.deepEqual(list2.bots[0].activeThreads, []);
});
