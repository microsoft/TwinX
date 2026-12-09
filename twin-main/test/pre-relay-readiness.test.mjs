import test from 'node:test';
import assert from 'node:assert/strict';
import { createServer } from 'node:http';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { formatAuthFailure, InteractiveSignInRequired } from '../dist/auth/az-cli-source.js';
import { BrokerTokenSource, ChainedTokenSource } from '../dist/auth/interactive-source.js';
import { checkEnvReadiness } from '../dist/env/readiness.js';
import { resolveConfigPaths } from '../dist/config.js';
import { startServer } from '../dist/server.js';
import { disposeCopilotClient } from '../dist/agent/copilot-client.js';
import { waitForActivation } from '../scripts/auto-update-restart.mjs';

const pkgVersion = JSON.parse(readFileSync(new URL('../package.json', import.meta.url), 'utf8')).version;

const WIN_ERROR_5_TRACEBACK = [
  'Traceback (most recent call last):',
  '  File "D:\\a\\_work\\1\\s\\build_scripts\\windows\\artifacts\\cli\\Lib\\site-packages\\azure\\cli\\core\\extension\\__init__.py", line 123, in get_extension_path',
  '    for item in os.listdir(ext_dir):',
  "PermissionError: [WinError 5] Access is denied: 'C:\\\\Users\\\\owner\\\\.azure\\\\cliextensions\\\\azure-devops\\\\azure_devops-1.0.6.dist-info'",
].join('\n');

test('formatAuthFailure preserves the root diagnostic line from multi-line Azure CLI tracebacks', () => {
  const summary = formatAuthFailure(new Error(WIN_ERROR_5_TRACEBACK));
  assert.match(summary, /PermissionError: \[WinError 5\] Access is denied/);
  assert.match(summary, /azure_devops-1\.0\.6\.dist-info/);
  assert.doesNotMatch(summary, /^Traceback/);

  const aad = formatAuthFailure(new Error('WARNING: stale cache\nERROR: AADSTS700082: refresh token expired'));
  assert.equal(aad, 'ERROR: AADSTS700082: refresh token expired');

  const long = formatAuthFailure(new Error('x'.repeat(400)), 50);
  assert.equal(long.length, 50);
  assert.ok(long.endsWith('…'));
});

test('checkEnvReadiness distinguishes Entra authentication failures from sign-in expiry and preserves root cause', async () => {
  const cliFail = await checkEnvReadiness({
    tokenSource: {
      async getToken() { throw new Error(WIN_ERROR_5_TRACEBACK); },
      async ensureToken() { throw new Error(WIN_ERROR_5_TRACEBACK); },
      async clearCache() {},
    },
  });
  assert.equal(cliFail.azure.ok, false);
  assert.match(cliFail.azure.detail, /Microsoft Entra authentication failed/);
  assert.match(cliFail.azure.detail, /PermissionError: \[WinError 5\] Access is denied/);
  assert.doesNotMatch(cliFail.azure.detail, /sign-in expired/i);
  assert.equal(cliFail.azure.recover, 'twin auth login');

  const signInFail = await checkEnvReadiness({
    tokenSource: {
      async getToken() { throw new InteractiveSignInRequired('MSAL/WAM requires sign-in'); },
      async ensureToken() { throw new InteractiveSignInRequired('MSAL/WAM requires sign-in'); },
      async clearCache() {},
    },
  });
  assert.equal(signInFail.azure.ok, false);
  assert.match(signInFail.azure.detail, /sign-in required/i);
  assert.equal(signInFail.azure.recover, 'twin auth login');
});

test('ChainedTokenSource prefers native MSAL and surfaces InteractiveSignInRequired when silent sign-in fails', async () => {
  const broker = new BrokerTokenSource(
    {
      relayUrl: 'https://test-relay.example',
      botAppId: 'bot',
      tenantId: '22222222-2222-4222-8222-222222222222',
      clientId: '11111111-1111-4111-8111-111111111111',
      expectedOid: '33333333-3333-4333-8333-333333333333',
    },
    async () => ({
      async getTokens() { throw Object.assign(new Error('interaction required'), { errorCode: 'interaction_required' }); },
    }),
  );
  const chain = new ChainedTokenSource(broker, null);
  await assert.rejects(
    chain.getToken(),
    err => err instanceof InteractiveSignInRequired
      && /MSAL\/WAM requires sign-in/.test(err.message),
  );
});

test('startServer exposes pre-Relay auth failures on healthz/status/readiness and distinguishes package currency from failed activation', async t => {
  const dataDir = await mkdtemp(join(tmpdir(), 'twin-pre-relay-'));
  t.after(() => rm(dataDir, { recursive: true, force: true }));

  const relayStub = createServer((req, res) => {
    if (req.url === '/api/agent/versions') {
      res.setHeader('content-type', 'application/json');
      res.end(JSON.stringify({
        stable: { version: pkgVersion, bundle: `twin-main-${pkgVersion}.zip`, sha256: 'a'.repeat(64), size: 100, platform: 'win32-x64' },
        preview: { version: pkgVersion, bundle: `twin-main-${pkgVersion}.zip`, sha256: 'a'.repeat(64), size: 100, platform: 'win32-x64' },
        errors: {},
      }));
      return;
    }
    res.writeHead(404).end();
  });
  await new Promise(resolve => relayStub.listen(0, '127.0.0.1', resolve));
  t.after(() => new Promise(resolve => relayStub.close(resolve)));
  const relayBase = `http://127.0.0.1:${relayStub.address().port}`;

  const botAppId = '11111111-1111-4111-8111-111111111111';
  await writeFile(join(dataDir, 'config.json'), JSON.stringify({
    botAppId,
    displayName: 'Pre-Relay Fixture Bot',
    ownerOid: '22222222-2222-4222-8222-222222222222',
    ownerUpn: 'owner@example.test',
    aadTenantId: '33333333-3333-4333-8333-333333333333',
    aadAudience: 'api://44444444-4444-4444-8444-444444444444',
    aadScope: 'api://44444444-4444-4444-8444-444444444444/twin.connect',
    relayUrl: relayBase,
    relayPublicBaseUrl: relayBase,
  }));
  await writeFile(join(dataDir, 'local-overrides.json'), JSON.stringify({
    autoUpdate: true,
    autoUpdateChannel: 'preview',
    shortcutsBootstrappedAt: Date.now(),
  }));
  await writeFile(join(dataDir, 'auto-update-result.json'), JSON.stringify({
    ok: false,
    version: pkgVersion,
    error: `Version ${pkgVersion} did not reconnect within 120 seconds: Pre-Relay authentication failed: PermissionError: [WinError 5] Access is denied`,
    at: Date.now() - 5000,
  }));

  const reservation = createServer();
  await new Promise(resolve => reservation.listen(0, '127.0.0.1', resolve));
  const reservedPort = reservation.address().port;
  await new Promise(resolve => reservation.close(resolve));

  let nextAuthError = new Error(WIN_ERROR_5_TRACEBACK);
  const resolveAuth = async () => {
    if (typeof nextAuthError === 'function') return await nextAuthError();
    throw nextAuthError;
  };
  const handle = await startServer({
    port: reservedPort,
    paths: resolveConfigPaths(dataDir),
    botAppId,
    tokenSourceFactory: () => ({
      getToken: resolveAuth,
      ensureToken: resolveAuth,
      async clearCache() {},
    }),
  });
  t.after(async () => {
    await handle.close();
    await disposeCopilotClient(true);
  });
  const base = `http://127.0.0.1:${handle.port}`;

  // Wait briefly for the fire-and-forget boot connectIfReady to record lastConnectError.
  let health;
  for (let i = 0; i < 40; i++) {
    health = await (await fetch(`${base}/api/healthz`)).json();
    if (health.lastConnectError) break;
    await new Promise(resolve => setTimeout(resolve, 25));
  }

  assert.equal(health.ok, true, 'HTTP liveness stays true');
  assert.equal(health.ready, false, 'readiness must be false when pre-Relay auth fails');
  assert.equal(health.relayConnected, false);
  assert.equal(health.uiMounted, false);
  assert.equal(health.restartError, null);
  assert.match(health.lastConnectError, /Pre-Relay authentication failed/);
  assert.match(health.lastConnectError, /PermissionError: \[WinError 5\] Access is denied/);
  assert.match(health.lastConnectError, /twin auth login/);

  const status = await (await fetch(`${base}/api/status`)).json();
  assert.equal(status.signedIn, false);
  assert.equal(status.relayConnected, false);
  assert.equal(status.relayReconnecting, false, 'terminal pre-Relay auth error stops background retry');
  assert.equal(status.uiMounted, false);
  assert.equal(status.lastConnectError, health.lastConnectError);

  const convRes = await fetch(`${base}/api/twin/conversations`);
  assert.equal(convRes.status, 503, 'unmounted /api/twin/* must return structured 503 instead of bare HTML 404');
  const convBody = await convRes.json();
  assert.equal(convBody.error, 'CONNECT_FAILED');
  assert.match(convBody.message, /WinError 5/);

  const readinessRes = await fetch(`${base}/api/env-readiness`);
  assert.equal(readinessRes.headers.get('cache-control'), 'no-store');
  const readiness = await readinessRes.json();
  assert.equal(readiness.azure.ok, false);
  assert.match(readiness.azure.detail, /PermissionError: \[WinError 5\] Access is denied/);
  assert.equal(readiness.azure.recover, 'twin auth login');

  const updateStatus = await (await fetch(`${base}/api/update/status`)).json();
  assert.equal(updateStatus.running, pkgVersion);
  assert.equal(updateStatus.supported, false);
  assert.equal(updateStatus.updateAvailable, false);
  assert.equal(updateStatus.activation.status, 'failed');
  assert.equal(updateStatus.activation.ready, false);
  assert.match(updateStatus.activation.liveError, /PermissionError: \[WinError 5\] Access is denied/);
  assert.equal(updateStatus.lastAutomaticResult.ok, false, 'update history retains the activation failure');

  // Reconnect hitting InteractiveSignInRequired exposes relayReconnecting=true while in flight,
  // then clears it and populates lastConnectError once sign-in is required.
  let releasePendingAuth;
  const authBlocked = new Promise(resolve => { releasePendingAuth = resolve; });
  const origFactoryErr = new InteractiveSignInRequired("az CLI not ready: Please run 'az login'");
  let blockOnce = true;
  nextAuthError = async () => {
    if (blockOnce) {
      blockOnce = false;
      await authBlocked;
    }
    throw origFactoryErr;
  };
  const reconnectRes = await fetch(`${base}/api/reconnect`, {
    method: 'POST',
    headers: { accept: 'application/json' },
  });
  assert.equal(reconnectRes.status, 200);
  const reconnectBody = await reconnectRes.json();
  assert.equal(reconnectBody.status.relayConnected, false);
  assert.equal(reconnectBody.status.relayReconnecting, true, 'active connect attempt reports relayReconnecting=true');
  assert.equal(reconnectBody.status.lastConnectError, null);
  const whileConnecting = await (await fetch(`${base}/api/status`)).json();
  assert.equal(whileConnecting.relayReconnecting, true);
  releasePendingAuth();
  let afterReconnect;
  for (let i = 0; i < 40; i++) {
    afterReconnect = await (await fetch(`${base}/api/healthz`)).json();
    if (afterReconnect.lastConnectError?.includes('sign-in required')) break;
    await new Promise(resolve => setTimeout(resolve, 25));
  }
  assert.equal(afterReconnect.ready, false);
  assert.match(afterReconnect.lastConnectError, /sign-in required:.*az login/i);
  const statusAfterFailure = await (await fetch(`${base}/api/status`)).json();
  assert.equal(statusAfterFailure.relayReconnecting, false, 'terminal sign-in error clears relayReconnecting');
});

test('waitForActivation preserves lastConnectError on timeout and requires uiMounted and clean errors for success', async () => {
  const failed = await waitForActivation({
    port: 7321,
    version: '0.7.98',
    botAppId: 'bot-1',
    attempts: 2,
    intervalMs: 1000,
    sleepFn: async () => {},
    fetchFn: async () => ({
      ok: true,
      json: async () => ({
        ok: true,
        ready: false,
        pid: 4242,
        version: '0.7.98',
        botAppId: 'bot-1',
        relayConnected: false,
        uiMounted: false,
        lastConnectError: 'Pre-Relay authentication failed: PermissionError: [WinError 5] Access is denied',
        restartError: null,
      }),
    }),
  });
  assert.equal(failed.ok, false);
  assert.equal(failed.pid, 4242);
  assert.match(failed.error, /Version 0\.7\.98 started \(PID 4242\) but did not reconnect within 2 seconds:/);
  assert.match(failed.error, /WinError 5/);
  assert.match(failed.lastConnectError, /WinError 5/);

  const sequence = [
    { ok: true, pid: 4242, version: '0.7.98', botAppId: 'bot-1', relayConnected: true, uiMounted: false, lastConnectError: null, restartError: null },
    { ok: true, pid: 4242, version: '0.7.98', botAppId: 'bot-1', relayConnected: true, uiMounted: true, lastConnectError: null, restartError: null },
  ];
  const succeeded = await waitForActivation({
    port: 7321,
    version: '0.7.98',
    botAppId: 'bot-1',
    attempts: 3,
    intervalMs: 1000,
    sleepFn: async () => {},
    fetchFn: async () => ({ ok: true, json: async () => sequence.shift() }),
  });
  assert.equal(succeeded.ok, true);
  assert.equal(succeeded.pid, 4242);
  assert.equal(sequence.length, 0, 'waited for uiMounted before declaring activation succeeded');
});

test('onboarding mode returns structured 503 NOT_CONFIGURED on /api/twin/conversations instead of bare HTTP 404', async (t) => {
  const dir = await mkdtemp(join(tmpdir(), 'twin-onboard-503-'));
  t.after(async () => { await rm(dir, { recursive: true, force: true }); });
  const reservation = createServer();
  await new Promise(resolve => reservation.listen(0, '127.0.0.1', resolve));
  const reservedPort = reservation.address().port;
  await new Promise(resolve => reservation.close(resolve));

  const handle = await startServer({
    port: reservedPort,
    paths: resolveConfigPaths(dir),
    onboarding: true,
    rootDir: dir,
  });
  t.after(async () => { await handle.close(); });
  const base = `http://127.0.0.1:${handle.port}`;

  const status = await (await fetch(`${base}/api/status`)).json();
  assert.equal(status.cfgLoaded, false);
  assert.equal(status.uiMounted, false);

  const convRes = await fetch(`${base}/api/twin/conversations`);
  assert.equal(convRes.status, 503);
  const body = await convRes.json();
  assert.equal(body.error, 'NOT_CONFIGURED');
  assert.match(body.message, /Settings/i);
});
