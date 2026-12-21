// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Regression tests for the relay handshake `auth` builder.
//
// Dependency-free: Node's built-in test runner against the COMPILED output in
// dist/. Tests ONLY the pure buildHandshakeAuth logic — nothing connects.
//
// Guards the 2026-07 regression where the token-refresh reconnect path rebuilt
// socket.auth WITHOUT `caps`, so after a relay restart tripped a token refresh
// the agent silently dropped its advertised capabilities and the portal showed
// "update unsupported" for a fully-capable agent. buildHandshakeAuth is now the
// single source both the initial connect and the refresh reconnect use, so the
// two can never drift — these tests lock that in.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { buildHandshakeAuth, RelayClient } from '../dist/relay/client.js';
import { agentCapabilities } from '../dist/capabilities.js';

test('buildHandshakeAuth: always carries version AND caps', () => {
  const a = buildHandshakeAuth({ token: 'tok', botAppId: 'bot-123' });
  assert.equal(a.token, 'tok');
  assert.equal(a.botAppId, 'bot-123');
  assert.equal(typeof a.version, 'string');
  assert.ok(a.version.length > 0, 'version is a non-empty string');
  assert.deepEqual(a.caps, agentCapabilities(), 'caps mirror agentCapabilities()');
  assert.ok(a.caps.includes('workload'), 'advertises the workload capability');
});

test('hosting machine name survives authenticated token-refresh reconnects', async () => {
  const client = new RelayClient({ botAppId: 'test-bot', pkce: { ensureToken: async () => ({ accessToken: 'refreshed' }) } });
  client.machineName = Promise.resolve('fixture-devbox');
  client.socket = { auth: {}, connect() {} };
  await client.refreshTokenForNextAttempt();
  assert.equal(client.socket.auth.machineName, 'fixture-devbox');
  assert.equal(buildHandshakeAuth({ token: 'test', botAppId: 'test-bot', machineName: 'fixture-devbox' }).machineName, 'fixture-devbox');
  const withoutName = buildHandshakeAuth({ token: 'test', botAppId: 'test-bot' });
  assert.ok(!Object.hasOwn(withoutName, 'machineName'));
  assert.deepEqual(Object.keys(withoutName).sort(), ['botAppId', 'caps', 'token', 'version']);
});

test('shutdown during hosting lookup cannot open a late connection', async () => {
  let resolveName;
  let sockets = 0;
  const client = new RelayClient({
    botAppId: 'test-bot', relayUrl: 'http://127.0.0.1:1',
    pkce: { ensureToken: async () => ({ accessToken: 'test' }) },
    onSocketReady: () => { sockets++; },
  });
  client.machineName = new Promise(resolve => { resolveName = resolve; });
  const pending = client.connect();
  client.shutdown();
  resolveName('fixture-devbox');
  await pending;
  assert.equal(sockets, 0);
});

test('buildHandshakeAuth: caps present on the token-refresh shape', () => {
  const a = buildHandshakeAuth({ token: 'refreshed', botAppId: 'bot-9' });
  assert.deepEqual(a.caps, agentCapabilities());
  assert.ok(!('tunnelUrl' in a), 'no tunnelUrl key');
});
