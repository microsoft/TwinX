// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { request as httpRequest } from 'node:http';
import { test } from 'node:test';
import { setTimeout as sleep } from 'node:timers/promises';
import { productRequire, productUrl } from '../harness/env.mjs';
import { makeBotSpec, waitForRelayConnected, withLab } from '../harness/lab.mjs';

function rawHttpGet(baseUrl, path, headers = {}) {
  const target = new URL(path, baseUrl);
  return new Promise((resolve, reject) => {
    const req = httpRequest({
      hostname: target.hostname,
      port: target.port,
      path: `${target.pathname}${target.search}`,
      method: 'GET',
      headers,
      timeout: 10_000,
    }, (res) => {
      const chunks = [];
      res.on('data', (chunk) => chunks.push(chunk));
      res.on('end', () => resolve({
        status: res.statusCode ?? 0,
        headers: res.headers,
        body: Buffer.concat(chunks).toString('utf8'),
      }));
    });
    req.on('error', reject);
    req.on('timeout', () => req.destroy(new Error(`Timeout GET ${path}`)));
    req.end();
  });
}

async function probeSocketAuth(relayUrl, botAppId, token) {
  const { io } = productRequire('twin-main')('socket.io-client');
  return new Promise((resolve) => {
    const socket = io(`${relayUrl}/twin`, {
      transports: ['websocket'],
      reconnection: false,
      timeout: 5_000,
      auth: {
        botAppId,
        ...(token !== undefined ? { token } : {}),
      },
    });
    const done = (result) => {
      socket.removeAllListeners();
      socket.disconnect();
      resolve(result);
    };
    socket.on('connect', () => done({ connected: true }));
    socket.on('connect_error', (err) => done({ connected: false, message: err?.message ?? String(err) }));
    setTimeout(() => done({ connected: false, message: 'TIMEOUT' }), 6_000);
  });
}

test('Tier 1 OSS process smoke E2E: handshake, security defaults, loopback guard, console UI, fresh ZIP onboard & reconnect', { timeout: 60_000 }, async () => {
  const spec = makeBotSpec(0, {}, { freshOnboarding: true });

  await withLab('tier1-smoke', { bots: [spec], enablePeer: false }, async ({ relay, bots, consoleApi, restartClient }) => {
    const bot = bots[0];

    // 1. Relay & Main health probes
    const relayHealth = await rawHttpGet(relay.url, '/api/health');
    assert.equal(relayHealth.status, 200);
    assert.equal(JSON.parse(relayHealth.body).ok, true);

    const mainHealth = await rawHttpGet(bot.url, '/api/healthz');
    assert.equal(mainHealth.status, 200);

    // 2. Authenticated /twin WS handshake + negative WS auth
    const status = await consoleApi(bot, '/api/status');
    assert.equal(status.cfgLoaded, true);
    assert.equal(status.relayConnected, true);
    assert.equal(status.uiMounted, true);
    assert.equal(status.botAppId, bot.botAppId);

    const noToken = await probeSocketAuth(relay.url, bot.botAppId, undefined);
    assert.equal(noToken.connected, false, 'WS without token must be rejected');
    assert.match(noToken.message, /NO_TOKEN|UNAUTHORIZED|INVALID/i);

    const badToken = await probeSocketAuth(relay.url, bot.botAppId, 'bogus.jwt.token');
    assert.equal(badToken.connected, false, 'WS with invalid token must be rejected');
    assert.match(badToken.message, /INVALID_TOKEN|UNAUTHORIZED/i);

    // 3. Six OSS secure runtime defaults
    const users = await consoleApi(bot, '/api/twin/users');
    assert.equal(users.accessMode, 'allowlist', 'OSS default accessMode must be allowlist');

    const extTools = await consoleApi(bot, '/api/twin/external-tools');
    assert.equal(extTools.enabled, true, 'OSS default ExternalToolPolicy must be enabled');
    assert.equal(extTools.mode, 'none', 'OSS default ExternalToolPolicy mode must be none');

    const messageChecks = await consoleApi(bot, '/api/twin/message-checks/status');
    assert.equal(messageChecks.config?.mode, 'on', 'OSS default AI reply review must be on');
    assert.equal(messageChecks.config?.retryRejectedOutput, true, 'OSS default AI reply review retry must be enabled');

    const workiq = await consoleApi(bot, '/api/twin/workiq/config');
    assert.equal(workiq.enabled, false, 'OSS default WorkIQ MCP must be OFF');

    const { isSelfUpdateDisabled } = await import(productUrl('twin-main', 'dist/capabilities.js'));
    assert.equal(isSelfUpdateDisabled(), true, 'OSS self-update must be disabled by default');

    const { resolveSandboxPolicy } = await import(productUrl('twin-main', 'dist/config.js'));
    assert.equal(resolveSandboxPolicy(undefined)?.config?.enabled, true, 'OSS sandbox policy must default to enabled=true');
    assert.equal(resolveSandboxPolicy({ enabled: false })?.config?.enabled, false, 'Explicit opt-out must disable sandbox');

    // 4. Loopback Host header DNS-rebinding guard
    const spoofedHost = await rawHttpGet(bot.url, '/api/status', { Host: 'evil.example' });
    assert.equal(spoofedHost.status, 403, 'Spoofed Host header must be rejected with 403');

    // 5. Console static UI serves cleanly
    for (const asset of ['/', '/app.js', '/presentation.js']) {
      const res = await rawHttpGet(bot.url, asset);
      assert.equal(res.status, 200, `Console asset ${asset} must return HTTP 200`);
      assert.ok(res.body.length > 100, `Console asset ${asset} must be non-empty`);
    }

    // 6. Relay disconnect -> automatic reconnect recovery
    relay.disconnectAllSockets();
    await sleep(300);
    await waitForRelayConnected(bot, 15_000);

    // 7. Fresh ZIP onboarding persisted config and explicit MessageChecks override across client restart
    const disabledChecks = await consoleApi(bot, '/api/twin/message-checks/config', 'PUT', {
      config: { mode: 'off' },
      acknowledgeProcessingAndCost: false,
    });
    assert.equal(disabledChecks.config?.mode, 'off', 'Owner must be able to disable AI reply review');

    const restarted = await restartClient(0);
    const restartedStatus = await consoleApi(restarted, '/api/status');
    assert.equal(restartedStatus.cfgLoaded, true);
    assert.equal(restartedStatus.relayConnected, true);
    assert.equal(restartedStatus.botAppId, bot.botAppId);

    const restartedChecks = await consoleApi(restarted, '/api/twin/message-checks/status');
    assert.equal(restartedChecks.config?.mode, 'off', 'Explicit AI reply review Off override must persist across restart');
  });
});
