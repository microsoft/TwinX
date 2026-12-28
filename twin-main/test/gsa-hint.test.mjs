// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { randomUUID } from 'node:crypto';
import { createServer } from 'node:http';
import { mkdtemp, rm, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import {
  GSA_RUNNING_ADVISORY_HINT,
  GSA_STOPPED_HINT,
  WINDOWS_DEVBOX_AGENT_SERVICE,
  isTransportConnectError,
  parseScQueryOutput,
  probeGsaConnectivityHint,
} from '../dist/env/gsa-hint.js';
import { resolveConfigPaths } from '../dist/config.js';
import { startServer } from '../dist/server.js';
import { disposeCopilotClient } from '../dist/agent/copilot-client.js';

const SC_RUNNING_EN = `
SERVICE_NAME: GlobalSecureAccessEngineService
        TYPE               : 10  WIN32_OWN_PROCESS
        STATE              : 4  RUNNING
                                (STOPPABLE, NOT_PAUSABLE, ACCEPTS_SHUTDOWN)
`;

const SC_RUNNING_ZH = `
SERVICE_NAME: GlobalSecureAccessTunnelingService
        TYPE               : 10  WIN32_OWN_PROCESS
        STATE              : 4  运行中
`;

const SC_STOPPED_EN = `
SERVICE_NAME: GlobalSecureAccessTunnelingService
        TYPE               : 10  WIN32_OWN_PROCESS
        STATE              : 1  STOPPED
`;

const SC_NOT_INSTALLED = `
[SC] EnumQueryServicesStatus:OpenService FAILED 1060:

The specified service does not exist as an installed service.
`;

test('parseScQueryOutput distinguishes running, stopped, not-installed, and unknown', () => {
  assert.equal(parseScQueryOutput(SC_RUNNING_EN), 'running');
  assert.equal(parseScQueryOutput(SC_RUNNING_ZH), 'running');
  assert.equal(parseScQueryOutput(SC_STOPPED_EN), 'stopped');
  assert.equal(parseScQueryOutput(SC_NOT_INSTALLED), 'not-installed');
  assert.equal(parseScQueryOutput('unexpected output'), 'unknown');
});

test('probeGsaConnectivityHint returns zero noise on non-Windows without invoking sc.exe', async () => {
  let called = 0;
  const res = await probeGsaConnectivityHint({
    platform: 'linux',
    execFile: async () => {
      called++;
      return { stdout: SC_STOPPED_EN, stderr: '' };
    },
  });
  assert.equal(called, 0);
  assert.deepEqual(res, { installed: false, state: 'not-installed', hint: null });
});

test('probeGsaConnectivityHint returns zero noise when GSA is not installed (Dev Box / OSS)', async () => {
  const res = await probeGsaConnectivityHint({
    platform: 'win32',
    execFile: async () => {
      const err = new Error('Command failed');
      err.stdout = SC_NOT_INSTALLED;
      err.stderr = '';
      throw err;
    },
  });
  assert.deepEqual(res, { installed: false, state: 'not-installed', hint: null });
});

test('probeGsaConnectivityHint returns zero noise on Dev Box even when GSA services are preinstalled', async () => {
  const res = await probeGsaConnectivityHint({
    platform: 'win32',
    execFile: async (_file, args) => ({
      stdout: args[1] === WINDOWS_DEVBOX_AGENT_SERVICE ? SC_RUNNING_EN : SC_STOPPED_EN,
      stderr: '',
    }),
  });
  assert.deepEqual(res, { installed: false, state: 'not-applicable', hint: null });
});

test('probeGsaConnectivityHint fails closed when Dev Box Agent query times out while GSA services succeed', async () => {
  const res = await probeGsaConnectivityHint({
    platform: 'win32',
    execFile: async (_file, args) => {
      if (args[1] === WINDOWS_DEVBOX_AGENT_SERVICE) {
        const err = new Error('Command timed out');
        err.killed = true;
        err.stdout = '';
        err.stderr = '';
        throw err;
      }
      return { stdout: SC_RUNNING_EN, stderr: '' };
    },
  });
  assert.deepEqual(res, { installed: false, state: 'unknown', hint: null });
});

test('probeGsaConnectivityHint returns stopped hint when any core Windows GSA service is stopped', async () => {
  const res = await probeGsaConnectivityHint({
    platform: 'win32',
    execFile: async (_file, args) => {
      if (args[1] === WINDOWS_DEVBOX_AGENT_SERVICE) {
        const err = new Error('Command failed');
        err.stdout = SC_NOT_INSTALLED;
        err.stderr = '';
        throw err;
      }
      return {
        stdout: args[1] === 'GlobalSecureAccessEngineService' ? SC_RUNNING_EN : SC_STOPPED_EN,
        stderr: '',
      };
    },
  });
  assert.deepEqual(res, { installed: true, state: 'stopped', hint: GSA_STOPPED_HINT });
});

test('probeGsaConnectivityHint returns soft advisory hint when installed GSA services are running', async () => {
  const res = await probeGsaConnectivityHint({
    platform: 'win32',
    execFile: async (_file, args) => {
      if (args[1] === WINDOWS_DEVBOX_AGENT_SERVICE) {
        const err = new Error('Command failed');
        err.stdout = SC_NOT_INSTALLED;
        err.stderr = '';
        throw err;
      }
      return {
        stdout: args[1] === 'GlobalSecureAccessEngineService' ? SC_RUNNING_EN : SC_RUNNING_ZH,
        stderr: '',
      };
    },
  });
  assert.deepEqual(res, { installed: true, state: 'running', hint: GSA_RUNNING_ADVISORY_HINT });
});

test('probeGsaConnectivityHint fails silently on ENOENT or timeout', async () => {
  const res = await probeGsaConnectivityHint({
    platform: 'win32',
    execFile: async () => {
      const err = new Error('spawn sc.exe ENOENT');
      err.code = 'ENOENT';
      throw err;
    },
  });
  assert.deepEqual(res, { installed: false, state: 'unknown', hint: null });
});

test('isTransportConnectError excludes auth, policy, and intentional disconnects', () => {
  for (const nonTransport of [
    null,
    undefined,
    '',
    'INVALID_TOKEN',
    'NOT_OWNER',
    'OIDC_DISABLED',
    'OIDC_POLICY_REJECTED',
    'MISSING_SCOPE',
    'AUTH_UNAVAILABLE',
    'AUTH_POLICY_CHANGED',
    'io client disconnect',
    'io server disconnect',
    'kicked: duplicate connection',
    'sign-in required: refresh expired',
    'HTTP 401 Unauthorized',
    '403 Forbidden',
  ]) {
    assert.equal(isTransportConnectError(nonTransport), false, `expected false for ${String(nonTransport)}`);
  }

  for (const transport of [
    'transport close',
    'transport error',
    'ping timeout',
    'xhr poll error',
    'websocket error',
    'connect ETIMEDOUT 20.1.2.3:443',
    'fetch failed',
  ]) {
    assert.equal(isTransportConnectError(transport), true, `expected true for ${transport}`);
  }
});

test('startServer wires transport failures to /api/status and /api/twin/status and clears hint on reconnect or kick', async (t) => {
  const dataDir = await mkdtemp(join(tmpdir(), 'twin-gsa-server-'));
  let handle;
  t.after(async () => {
    try { await handle?.close(); } catch { /* ignore */ }
    try { await disposeCopilotClient(true); } catch { /* ignore */ }
    await rm(dataDir, { recursive: true, force: true });
  });

  const botAppId = randomUUID();
  const paths = resolveConfigPaths(dataDir);
  await writeFile(paths.configPath, JSON.stringify({
    botAppId,
    displayName: 'GSA Hint Fixture Bot',
    ownerOid: '22222222-2222-4222-8222-222222222222',
    ownerUpn: 'owner@example.test',
    aadTenantId: '33333333-3333-4333-8333-333333333333',
    aadAudience: 'api://44444444-4444-4444-8444-444444444444',
    aadScope: 'api://44444444-4444-4444-8444-444444444444/twin.connect',
    relayUrl: 'http://127.0.0.1:1',
    relayPublicBaseUrl: 'https://relay.example.test',
  }, null, 2));
  await writeFile(join(dataDir, 'local-overrides.json'), JSON.stringify({
    shortcutsBootstrappedAt: Date.now(),
  }));

  const reservation = createServer();
  await new Promise((resolve) => reservation.listen(0, '127.0.0.1', resolve));
  const reservedPort = reservation.address().port;
  await new Promise((resolve) => reservation.close(resolve));

  let hooks = null;
  let connected = false;
  const fakeRelayFactory = (opts) => {
    hooks = opts;
    return {
      start: async () => {},
      stop: () => { connected = false; },
      isConnected: () => connected,
      isReconnecting: () => !connected,
      sendMetrics: () => {},
      setBotState: () => {},
      sendActivity: async () => ({}),
      updateActivity: async () => ({}),
      deleteActivity: async () => ({}),
      sendTyping: async () => ({}),
      readMembers: async () => ({ members: [] }),
      getPeerNetworkEligibility: async () => ({ ok: true, eligible: false }),
      request: async () => ({}),
      sendPeerMessage: async () => ({}),
    };
  };

  const probe = () => probeGsaConnectivityHint({
    platform: 'win32',
    execFile: async (_file, args) => {
      if (args[1] === WINDOWS_DEVBOX_AGENT_SERVICE) {
        const err = new Error('Command failed');
        err.stdout = SC_NOT_INSTALLED;
        err.stderr = '';
        throw err;
      }
      return {
        stdout: args[1] === 'GlobalSecureAccessEngineService' ? SC_RUNNING_EN : SC_STOPPED_EN,
        stderr: '',
      };
    },
  });

  const validToken = { accessToken: 'stub-token', expiresOnTimestamp: Date.now() + 3600_000, upn: 'owner@example.test' };
  handle = await startServer({
    port: reservedPort,
    paths,
    botAppId,
    daemonClient: null,
    copilotAuth: { prewarm: async () => {}, probe: async () => ({ ok: true }) },
    tokenSourceFactory: () => ({
      async getToken() { return validToken; },
      async ensureToken() { return validToken; },
      async clearCache() {},
    }),
    onLocalOrchestratorReady: (orch) => {
      orch.warmRecentSessions = async () => ({ selected: 0, warmed: 0, failed: 0, skipped: 0 });
    },
    relayClientFactory: fakeRelayFactory,
    probeConnectivityHint: probe,
  });

  const base = `http://127.0.0.1:${handle.port}`;
  const waitFor = async (predicate, timeoutMs = 4000) => {
    const deadline = Date.now() + timeoutMs;
    while (Date.now() < deadline) {
      const val = await predicate();
      if (val) return val;
      await new Promise((r) => setTimeout(r, 50));
    }
    throw new Error('Timed out waiting for server status condition');
  };

  // Wait for connectIfReady to mount UI and wire relay hooks.
  await waitFor(async () => {
    const s = await (await fetch(`${base}/api/status`)).json();
    return hooks && s.uiMounted ? s : null;
  });

  // 1. Transport error surfaces GSA hint on both /api/status and /api/twin/status.
  hooks.onTransportError('xhr poll error');
  await waitFor(async () => {
    const s = await (await fetch(`${base}/api/status`)).json();
    return s.connectivityHint === GSA_STOPPED_HINT ? s : null;
  });
  const twinDisconnected = await (await fetch(`${base}/api/twin/status`)).json();
  assert.equal(twinDisconnected.relay.connected, false);
  assert.equal(twinDisconnected.relay.details.connectivityHint, GSA_STOPPED_HINT);

  // 2. Reconnect clears GSA hint on both APIs.
  connected = true;
  hooks.onConnected();
  const statusConnected = await (await fetch(`${base}/api/status`)).json();
  const twinConnected = await (await fetch(`${base}/api/twin/status`)).json();
  assert.equal(statusConnected.relayConnected, true);
  assert.equal(statusConnected.connectivityHint, null);
  assert.equal(twinConnected.relay.connected, true);
  assert.equal(twinConnected.relay.details.connectivityHint, null);

  // 3. Transport disconnect resurfaces hint; auth kick clears it immediately.
  connected = false;
  hooks.onDisconnected('transport close');
  await waitFor(async () => {
    const s = await (await fetch(`${base}/api/status`)).json();
    return s.connectivityHint === GSA_STOPPED_HINT ? s : null;
  });
  hooks.onKick('NOT_OWNER');
  const statusKicked = await (await fetch(`${base}/api/status`)).json();
  const twinKicked = await (await fetch(`${base}/api/twin/status`)).json();
  assert.equal(statusKicked.connectivityHint, null);
  assert.equal(twinKicked.relay.details.connectivityHint, null);
});
