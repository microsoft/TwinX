// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { createServer } from 'node:http';
import { mkdtemp, mkdir, readdir, readFile, rm, writeFile } from 'node:fs/promises';
import { randomUUID } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { formatAuthFailure, InteractiveSignInRequired } from '../dist/auth/az-cli-source.js';
import { BrokerTokenSource, ChainedTokenSource } from '../dist/auth/interactive-source.js';
import { checkEnvReadiness } from '../dist/env/readiness.js';
import { resolveConfigPaths } from '../dist/config.js';
import { startServer } from '../dist/server.js';
import { migrate, openDb } from '../dist/db.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { SessionsRepo } from '../dist/repo/sessions.js';
import { conversationSessionConfigDirectory } from '../dist/agent/peer-v2.js';
import { sessionDirFor } from '../dist/agent/sdk-transcript-repair.js';
import { ConversationWorker } from '../dist/agent/worker.js';
import { disposeCopilotClient } from '../dist/agent/copilot-client.js';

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
  const archive = join(dataDir, 'inbound-payloads');
  await mkdir(archive);
  await writeFile(join(archive, 'inbound-20000101.jsonl'), 'expired');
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

  const personaUrl = `${base}/api/bot-identity/persona`;
  const savePersona = (persona, headers = {}) => fetch(personaUrl, {
    method: 'PUT', headers: { 'Content-Type': 'application/json', ...headers }, body: JSON.stringify({ persona }),
  });
  assert.equal((await savePersona('invalid origin', { Origin: 'https://example.test' })).status, 403);
  assert.equal((await savePersona(null)).status, 400);
  const limit = 'a'.repeat(4000);
  assert.equal((await savePersona(limit)).status, 200);
  assert.equal((await savePersona(limit + 'b')).status, 400);
  const saved = await fetch(personaUrl);
  assert.equal(saved.headers.get('cache-control'), 'no-store');
  assert.deepEqual(await saved.json(), { ok: true, persona: limit, maxLength: 4000 });
  assert.equal((await savePersona('')).status, 200);
  assert.equal((await (await fetch(personaUrl)).json()).persona, '');
  assert.deepEqual(await readdir(archive), [], 'startup expires archives even before relay sign-in');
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
  assert.equal(reconnectBody.status.relayStarting, true, 'initial connect attempt before first Relay connect reports relayStarting=true');
  assert.equal(reconnectBody.status.lastConnectError, null);
  const whileConnecting = await (await fetch(`${base}/api/status`)).json();
  assert.equal(whileConnecting.relayReconnecting, true);
  assert.equal(whileConnecting.relayStarting, true);
  releasePendingAuth();
  let afterReconnect;
  for (let i = 0; i < 40; i++) {
    afterReconnect = await (await fetch(`${base}/api/healthz`)).json();
    if (afterReconnect.lastConnectError?.includes('sign-in required')) break;
    await new Promise(resolve => setTimeout(resolve, 25));
  }
  assert.equal(afterReconnect.ready, false);
  assert.equal(afterReconnect.relayStarting, false);
  assert.match(afterReconnect.lastConnectError, /sign-in required:.*az login/i);
  const statusAfterFailure = await (await fetch(`${base}/api/status`)).json();
  assert.equal(statusAfterFailure.relayReconnecting, false, 'terminal sign-in error clears relayReconnecting');
  assert.equal(statusAfterFailure.relayStarting, false, 'terminal sign-in error clears relayStarting');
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

test('startup skips full-history transcript repair before Relay connect while ConversationWorker lazily repairs on resume', async (t) => {
  const dataDir = await mkdtemp(join(tmpdir(), 'twin-lazy-repair-'));
  let transcriptDir;
  let relayStub;
  let handle;
  let worker;
  t.after(async () => {
    try { await worker?.shutdown(); } catch { /* ignore */ }
    try { await handle?.close(); } catch { /* ignore */ }
    try { await disposeCopilotClient(true); } catch { /* ignore */ }
    if (relayStub) {
      await new Promise(resolve => {
        relayStub.closeAllConnections?.();
        relayStub.close(resolve);
      });
    }
    if (transcriptDir) await rm(transcriptDir, { recursive: true, force: true });
    await rm(dataDir, { recursive: true, force: true });
  });

  const botAppId = '55555555-5555-4555-8555-555555555555';
  const convId = '19:cold-history@thread.v2';
  const sessionId = randomUUID();
  const paths = resolveConfigPaths(dataDir);

  // Seed a cold historical conversation with an orphaned tool_use transcript.
  const db = openDb(paths.dbPath);
  migrate(db);
  const conversations = new ConversationsRepo(db);
  const sessions = new SessionsRepo(db);
  const coldTs = Date.now() - 30 * 24 * 60 * 60 * 1000;
  conversations.upsertOnActivity({
    id: convId,
    kind: 'personal',
    serviceUrl: 'https://smba.trafficmanager.net/amer/',
    displayNameHint: 'Cold History',
  });
  db.prepare('UPDATE conversations SET last_event_at = ? WHERE id = ?').run(coldTs, convId);
  sessions.upsert(convId, sessionId);
  conversations.setSessionConfigDirectory(convId, dataDir);
  const configDir = conversationSessionConfigDirectory(botAppId, conversations.get(convId), conversations);
  assert.equal(configDir, dataDir);
  db.close();

  transcriptDir = sessionDirFor(sessionId, configDir);
  await mkdir(transcriptDir, { recursive: true });
  const transcriptPath = join(transcriptDir, 'events.jsonl');
  const orphanedRaw = `${JSON.stringify({
    type: 'assistant.message',
    timestamp: '2026-01-01T00:00:00Z',
    data: { toolRequests: [{ toolCallId: 'toolu_orphan_lazy_repair', name: 'slow_tool' }] },
  })}\n`;
  await writeFile(transcriptPath, orphanedRaw, 'utf8');
  const unrelated = sessionDirFor(randomUUID(), dataDir);
  if (process.platform === 'win32') {
    await mkdir(unrelated, { recursive: true });
    for (const dir of [transcriptDir, unrelated]) {
      await writeFile(join(dir, 'inuse.2147483644.lock'), '2147483644\n');
      await writeFile(join(dir, 'inuse.2147483644.hold'), '');
    }
  }

  let relayHit = false;
  relayStub = createServer((req, res) => {
    if (req.url?.startsWith('/socket.io/')) relayHit = true;
    res.writeHead(503).end();
  });
  await new Promise(resolve => relayStub.listen(0, '127.0.0.1', resolve));
  const relayBase = `http://127.0.0.1:${relayStub.address().port}`;

  await writeFile(join(dataDir, 'config.json'), JSON.stringify({
    botAppId,
    displayName: 'Lazy Repair Bot',
    ownerOid: '22222222-2222-4222-8222-222222222222',
    ownerUpn: 'owner@example.test',
    aadTenantId: '33333333-3333-4333-8333-333333333333',
    aadAudience: 'api://44444444-4444-4444-8444-444444444444',
    aadScope: 'api://44444444-4444-4444-8444-444444444444/twin.connect',
    relayUrl: relayBase,
    relayPublicBaseUrl: 'https://relay.example.test',
  }));
  await writeFile(join(dataDir, 'local-overrides.json'), JSON.stringify({
    autoUpdate: false,
    devTunnel: { enabled: false },
    terminus: { enabled: false },
    shortcutsBootstrappedAt: Date.now(),
  }));

  const reservation = createServer();
  await new Promise(resolve => reservation.listen(0, '127.0.0.1', resolve));
  const reservedPort = reservation.address().port;
  await new Promise(resolve => reservation.close(resolve));

  const validToken = { accessToken: 'stub-token', expiresOnTimestamp: Date.now() + 3600_000, upn: 'owner@example.test' };
  handle = await startServer({
    port: reservedPort,
    paths,
    botAppId,
    tokenSourceFactory: () => ({
      async getToken() { return validToken; },
      async ensureToken() { return validToken; },
      async clearCache() {},
    }),
  });
  const base = `http://127.0.0.1:${handle.port}`;

  // Wait for connectIfReady to mount UI and reach adapter.start() (socket.io connect attempt).
  let health;
  for (let i = 0; i < 80; i++) {
    health = await (await fetch(`${base}/api/healthz`)).json();
    if (health.uiMounted && relayHit) break;
    await new Promise(resolve => setTimeout(resolve, 50));
  }
  assert.equal(health.uiMounted, true, 'Console UI must mount during startup');
  assert.equal(relayHit, true, 'connectIfReady must reach adapter.start() without waiting for full-history repair');

  // Cold historical transcript must remain untouched during boot.
  assert.equal(await readFile(transcriptPath, 'utf8'), orphanedRaw, 'boot must not rewrite cold historical transcripts');
  assert.deepEqual(await readdir(transcriptDir), ['events.jsonl'], 'boot removes only the abandoned pair, without transcript backups');
  if (process.platform === 'win32') {
    assert.deepEqual((await readdir(unrelated)).sort(), ['inuse.2147483644.hold', 'inuse.2147483644.lock']);
  }

  // When a worker actually resumes that session, ConversationWorker.ensureSession() repairs it before resumeSession().
  let sawRepairedBeforeResume = false;
  const stubSession = {
    sessionId,
    on: () => () => {},
    send: async () => {},
    abort: async () => {},
    disconnect: async () => {},
  };
  worker = new ConversationWorker({
    conversationId: convId,
    ownerUpn: 'owner@example.test',
    workspaceDir: dataDir,
    configDir,
    systemPrompt: 'test',
    resumeSessionId: sessionId,
    onSessionId: () => {},
    onReply: async () => {},
    clientFactory: async () => ({
      async listModels() { return []; },
      async createSession() { return stubSession; },
      async resumeSession(id) {
        assert.equal(id, sessionId);
        const contents = await readFile(transcriptPath, 'utf8');
        const lines = contents.trim().split('\n').map(l => JSON.parse(l));
        sawRepairedBeforeResume = lines.some(
          e => e.type === 'tool.execution_complete' && e.data?.toolCallId === 'toolu_orphan_lazy_repair',
        );
        return stubSession;
      },
    }),
  });

  await worker.warmUp();
  assert.equal(sawRepairedBeforeResume, true, 'ConversationWorker must lazily repair orphaned transcript before resumeSession');
});

test('boot auto-connect retries transient pre-Relay auth failures with bounded backoff, skips InteractiveSignInRequired, and cancels timers on reconnect/close', async (t) => {
  async function bootFixture({ getTokenImpl, delaysMs, onLocalOrchestratorReady }) {
    const dataDir = await mkdtemp(join(tmpdir(), 'twin-boot-retry-'));
    const relayStub = createServer((_req, res) => { res.writeHead(404).end(); });
    await new Promise(resolve => relayStub.listen(0, '127.0.0.1', resolve));
    const relayBase = `http://127.0.0.1:${relayStub.address().port}`;
    const botAppId = randomUUID();
    await writeFile(join(dataDir, 'config.json'), JSON.stringify({
      botAppId,
      displayName: 'Boot Retry Fixture Bot',
      ownerOid: '22222222-2222-4222-8222-222222222222',
      ownerUpn: 'owner@example.test',
      aadTenantId: '33333333-3333-4333-8333-333333333333',
      aadAudience: 'api://44444444-4444-4444-8444-444444444444',
      aadScope: 'api://44444444-4444-4444-8444-444444444444/twin.connect',
      relayUrl: relayBase,
      relayPublicBaseUrl: 'https://relay.example.test',
    }));
    await writeFile(join(dataDir, 'local-overrides.json'), JSON.stringify({
      autoUpdate: false,
      devTunnel: { enabled: false },
      terminus: { enabled: false },
      shortcutsBootstrappedAt: Date.now(),
    }));
    const reservation = createServer();
    await new Promise(resolve => reservation.listen(0, '127.0.0.1', resolve));
    const reservedPort = reservation.address().port;
    await new Promise(resolve => reservation.close(resolve));

    const handle = await startServer({
      port: reservedPort,
      paths: resolveConfigPaths(dataDir),
      botAppId,
      daemonClient: null,
      bootConnectRetry: { delaysMs, jitterRatio: 0 },
      onLocalOrchestratorReady,
      tokenSourceFactory: () => ({
        getToken: getTokenImpl,
        ensureToken: getTokenImpl,
        async clearCache() {},
      }),
    });
    const cleanup = async () => {
      try { await handle.close(); } catch { /* ignore */ }
      await new Promise(resolve => { relayStub.closeAllConnections?.(); relayStub.close(resolve); });
      await rm(dataDir, { recursive: true, force: true });
    };
    return { handle, dataDir, base: `http://127.0.0.1:${handle.port}`, cleanup };
  }

  t.after(async () => {
    try { await disposeCopilotClient(true); } catch { /* ignore */ }
  });

  // 1. Transient MSAL lockfile error at boot recovers automatically after backoff retry
  let transientCalls = 0;
  const f1 = await bootFixture({
    delaysMs: [40, 80],
    getTokenImpl: async () => {
      transientCalls += 1;
      if (transientCalls === 1) {
        throw new Error("PermissionError: [Errno 13] Permission denied: 'C:\\Users\\owner\\.azure\\msal_token_cache.bin.lockfile'");
      }
      return {
        accessToken: 'recovered-boot-tok',
        expiresAt: Date.now() + 3600_000,
        oid: '22222222-2222-4222-8222-222222222222',
        upn: 'owner@example.test',
      };
    },
  });
  try {
    let status;
    for (let i = 0; i < 80; i++) {
      status = await (await fetch(`${f1.base}/api/status`)).json();
      if (status.uiMounted && status.signedIn) break;
      await new Promise(resolve => setTimeout(resolve, 50));
    }
    assert.ok(transientCalls >= 2, `expected boot retry to invoke getToken again (got ${transientCalls})`);
    assert.equal(status.signedIn, true, 'bot must recover signedIn=true after transient boot auth error');
    assert.equal(status.uiMounted, true, 'bot must mount UI after transient boot auth recovery');
    assert.equal(status.lastConnectError, null, 'lastConnectError must clear on recovery');
  } finally {
    await f1.cleanup();
  }

  // 2. InteractiveSignInRequired must NEVER be retried automatically
  let interactiveCalls = 0;
  const f2 = await bootFixture({
    delaysMs: [30, 30],
    getTokenImpl: async () => {
      interactiveCalls += 1;
      throw new InteractiveSignInRequired("MSAL/WAM requires sign-in");
    },
  });
  try {
    for (let i = 0; i < 20; i++) {
      const h = await (await fetch(`${f2.base}/api/healthz`)).json();
      if (h.lastConnectError) break;
      await new Promise(resolve => setTimeout(resolve, 20));
    }
    await new Promise(resolve => setTimeout(resolve, 150));
    assert.equal(interactiveCalls, 1, 'InteractiveSignInRequired must not trigger boot retry');
  } finally {
    await f2.cleanup();
  }

  // 3. Manual /api/reconnect cancels pending boot retry timer (no duplicate retry)
  let reconnectCalls = 0;
  const f3 = await bootFixture({
    delaysMs: [180],
    getTokenImpl: async () => {
      reconnectCalls += 1;
      if (reconnectCalls === 1) {
        throw new Error('transient lockfile contention');
      }
      // Throw InteractiveSignInRequired on manual reconnect so socket.io does not start
      // and call getToken() on its own, isolating whether the boot retry timer was cancelled.
      throw new InteractiveSignInRequired("MSAL/WAM requires sign-in");
    },
  });
  try {
    for (let i = 0; i < 30; i++) {
      const h = await (await fetch(`${f3.base}/api/healthz`)).json();
      if (h.lastConnectError) break;
      await new Promise(resolve => setTimeout(resolve, 15));
    }
    const res = await fetch(`${f3.base}/api/reconnect`, { method: 'POST', headers: { accept: 'application/json' } });
    assert.equal(res.status, 200);
    for (let i = 0; i < 40; i++) {
      const h = await (await fetch(`${f3.base}/api/healthz`)).json();
      if (h.lastConnectError?.includes('sign-in required')) break;
      await new Promise(resolve => setTimeout(resolve, 15));
    }
    assert.equal(reconnectCalls, 2);
    // Wait past the original 180ms boot retry timer to prove it was cancelled
    await new Promise(resolve => setTimeout(resolve, 260));
    assert.equal(reconnectCalls, 2, 'cancelled boot retry timer must not fire after manual /api/reconnect');
  } finally {
    await f3.cleanup();
  }

  // 4. Shutdown cancels pending boot retry timer so no post-close attempt fires
  let shutdownCalls = 0;
  const f4 = await bootFixture({
    delaysMs: [120],
    getTokenImpl: async () => {
      shutdownCalls += 1;
      throw new Error('transient lockfile contention');
    },
  });
  for (let i = 0; i < 30; i++) {
    const h = await (await fetch(`${f4.base}/api/healthz`)).json();
    if (h.lastConnectError) break;
    await new Promise(resolve => setTimeout(resolve, 15));
  }
  await f4.cleanup();
  const callsAtClose = shutdownCalls;
  await new Promise(resolve => setTimeout(resolve, 200));
  assert.equal(shutdownCalls, callsAtClose, 'closeRuntime must cancel pending boot retry timer');

  // 5. Shutdown while a boot retry is ALREADY in-flight in getToken() must invalidate the attempt
  //    so resolving the deferred token afterwards never initializes the orchestrator or opens the DB.
  let inFlightCalls = 0;
  let orchestratorReadyCount = 0;
  let resolveRetryInFlight;
  let signalRetryStarted;
  const retryStarted = new Promise(resolve => { signalRetryStarted = resolve; });
  const deferredRetryToken = new Promise(resolve => { resolveRetryInFlight = resolve; });

  const f5 = await bootFixture({
    delaysMs: [25],
    onLocalOrchestratorReady: () => { orchestratorReadyCount += 1; },
    getTokenImpl: async () => {
      inFlightCalls += 1;
      if (inFlightCalls === 1) {
        throw new Error('transient lockfile contention');
      }
      signalRetryStarted();
      return await deferredRetryToken;
    },
  });
  try {
    await retryStarted;
    assert.equal(inFlightCalls, 2, 'second boot retry attempt must be in flight in getToken()');
    await f5.handle.close();

    // Now resolve the deferred token AFTER closeRuntime() has finished.
    resolveRetryInFlight({
      accessToken: 'late-token-after-close',
      expiresAt: Date.now() + 3600_000,
      oid: '22222222-2222-4222-8222-222222222222',
      upn: 'owner@example.test',
    });
    await new Promise(resolve => setTimeout(resolve, 150));

    assert.equal(orchestratorReadyCount, 0, 'resolving token after closeRuntime must not build orchestrator');
    const filesAfterClose = await readdir(f5.dataDir);
    assert.equal(
      filesAfterClose.some(name => name.endsWith('.db') || name.endsWith('.sqlite')),
      false,
      `resolving token after closeRuntime must not open/create DB (found: ${filesAfterClose.join(', ')})`,
    );
  } finally {
    await f5.cleanup();
  }
});

test('startup defers warmRecentSessions while offline (relayConnected=false) and runs it once on first Relay connect', async (t) => {
  const dataDir = await mkdtemp(join(tmpdir(), 'twin-offline-warmup-'));
  let handle;
  t.after(async () => {
    try { await handle?.close(); } catch { /* ignore */ }
    try { await disposeCopilotClient(true); } catch { /* ignore */ }
    await rm(dataDir, { recursive: true, force: true });
  });

  const botAppId = randomUUID();
  const paths = resolveConfigPaths(dataDir);
  await writeFile(join(dataDir, 'config.json'), JSON.stringify({
    botAppId,
    displayName: 'Offline Warmup Bot',
    ownerOid: '22222222-2222-4222-8222-222222222222',
    ownerUpn: 'owner@example.test',
    aadTenantId: '33333333-3333-4333-8333-333333333333',
    aadAudience: 'api://44444444-4444-4444-8444-444444444444',
    aadScope: 'api://44444444-4444-4444-8444-444444444444/twin.connect',
    relayUrl: 'http://127.0.0.1:1',
    relayPublicBaseUrl: 'https://relay.example.test',
  }));
  await writeFile(join(dataDir, 'local-overrides.json'), JSON.stringify({
    autoUpdate: false,
    devTunnel: { enabled: false },
    terminus: { enabled: false },
    shortcutsBootstrappedAt: Date.now(),
  }));

  const reservation = createServer();
  await new Promise(resolve => reservation.listen(0, '127.0.0.1', resolve));
  const reservedPort = reservation.address().port;
  await new Promise(resolve => reservation.close(resolve));

  let connected = false;
  let capturedCallbacks;
  let warmupCalls = 0;
  let resolveFirstWarmup;
  const firstWarmup = new Promise(resolve => { resolveFirstWarmup = resolve; });

  const validToken = { accessToken: 'stub-token', expiresOnTimestamp: Date.now() + 3600_000, upn: 'owner@example.test' };
  handle = await startServer({
    port: reservedPort,
    paths,
    botAppId,
    daemonClient: null,
    tokenSourceFactory: () => ({
      async getToken() { return validToken; },
      async ensureToken() { return validToken; },
      async clearCache() {},
    }),
    onLocalOrchestratorReady: (orch) => {
      orch.warmRecentSessions = async () => {
        warmupCalls += 1;
        resolveFirstWarmup();
        return { selected: 0, warmed: 0, failed: 0, skipped: 0 };
      };
    },
    relayClientFactory: (clientOpts) => {
      capturedCallbacks = clientOpts;
      return {
        async start() {},
        stop() {},
        isConnected: () => connected,
        isReconnecting: () => !connected,
        setBotState() {},
        sendActivity: async () => ({}),
        updateActivity: async () => ({}),
        deleteActivity: async () => ({}),
        sendTyping: async () => ({}),
        readMembers: async () => ({ members: [] }),
        getPeerNetworkEligibility: async () => ({ ok: true, eligible: false }),
        request: async () => ({}),
        sendPeerMessage: async () => ({}),
      };
    },
  });

  const base = `http://127.0.0.1:${handle.port}`;
  let health;
  for (let i = 0; i < 60; i++) {
    health = await (await fetch(`${base}/api/healthz`)).json();
    if (health.uiMounted && !health.relayStarting) break;
    await new Promise(resolve => setTimeout(resolve, 25));
  }
  assert.equal(health.uiMounted, true);
  assert.equal(health.relayConnected, false);
  assert.equal(warmupCalls, 0, 'warmRecentSessions must not run while offline at startup');

  // Once Relay later connects, deferred startup warmup executes exactly once.
  connected = true;
  capturedCallbacks.onConnected();
  await Promise.race([
    firstWarmup,
    new Promise((_, reject) => setTimeout(() => reject(new Error('timed out waiting for deferred warmup')), 3_000)),
  ]);
  assert.equal(warmupCalls, 1, 'deferred startup warmup must run once after Relay connects');

  // Subsequent reconnects do not re-trigger the one-shot deferred startup warmup.
  capturedCallbacks.onDisconnected('transport close');
  connected = false;
  connected = true;
  capturedCallbacks.onConnected();
  await new Promise(resolve => setTimeout(resolve, 100));
  assert.equal(warmupCalls, 1, 'subsequent reconnects must not duplicate deferred startup warmup');
});
