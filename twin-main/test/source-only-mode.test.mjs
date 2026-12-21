// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { execFile } from 'node:child_process';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:http';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';
import test from 'node:test';
import { agentCapabilities, hasCapability, isSelfUpdateDisabled } from '../dist/capabilities.js';
import { resolveConfigPaths, writeConfig } from '../dist/config.js';
import { startServer } from '../dist/server.js';

const execFileAsync = promisify(execFile);

test('source-only mode disables self-update by default and allows explicit opt-in', () => {
  assert.equal(isSelfUpdateDisabled({}), true);
  assert.equal(hasCapability('update', {}), false);
  assert.equal(agentCapabilities({}).includes('update'), false);
  assert.equal(hasCapability('workload', {}), true);

  for (const val of ['0', 'false', ' FALSE ']) {
    const env = { TWIN_DISABLE_SELF_UPDATE: val };
    assert.equal(isSelfUpdateDisabled(env), false);
    assert.equal(hasCapability('update', env), true);
    assert.ok(agentCapabilities(env).includes('update'));
  }

  for (const val of ['1', 'true', ' TRUE ']) {
    const env = { TWIN_DISABLE_SELF_UPDATE: val };
    assert.equal(isSelfUpdateDisabled(env), true);
    assert.equal(hasCapability('update', env), false);
    assert.equal(agentCapabilities(env).includes('update'), false);
    assert.equal(hasCapability('workload', env), true);
  }
});

test('source-only mode disables update status fetches, update endpoints, and twin update CLI', async (t) => {
  const root = mkdtempSync(join(tmpdir(), 'twin-source-only-'));
  t.after(() => rmSync(root, { recursive: true, force: true }));

  let relayHits = 0;
  const fakeRelay = createServer((_req, res) => {
    relayHits++;
    res.writeHead(200, { 'content-type': 'application/json' });
    res.end(JSON.stringify({ stable: { version: '9.9.9' }, preview: null, errors: {} }));
  });
  await new Promise(resolve => fakeRelay.listen(0, '127.0.0.1', resolve));
  t.after(() => new Promise(resolve => fakeRelay.close(resolve)));
  const relayPort = fakeRelay.address().port;

  const paths = resolveConfigPaths(root);
  await writeConfig(paths, {
    version: 1,
    ownerOid: 'aaaaaaaa-bbbb-4ccc-8ddd-eeeeeeeeeeee',
    ownerUpn: 'owner@contoso.example',
    displayName: 'Source Only Bot',
    botAppId: '22222222-3333-4444-8555-666666666666',
    relayUrl: `ws://127.0.0.1:${relayPort}`,
    relayPublicBaseUrl: `http://127.0.0.1:${relayPort}`,
    aadTenantId: '99999999-8888-4777-8666-555555555555',
    aadAudience: '77777777-6666-4555-8444-333333333333',
    aadScope: 'api://77777777-6666-4555-8444-333333333333/twin.connect',
    createdAt: 1700000000000,
    importedAt: 1700000001000,
  });
  writeFileSync(paths.overridesPath, JSON.stringify({ shortcutsBootstrappedAt: 1700000000000 }), 'utf8');

  const prevFlag = process.env.TWIN_DISABLE_SELF_UPDATE;
  process.env.TWIN_DISABLE_SELF_UPDATE = '1';
  t.after(() => {
    if (prevFlag === undefined) delete process.env.TWIN_DISABLE_SELF_UPDATE;
    else process.env.TWIN_DISABLE_SELF_UPDATE = prevFlag;
  });

  const probe = createServer();
  await new Promise(resolve => probe.listen(0, '127.0.0.1', resolve));
  const reservedPort = probe.address().port;
  await new Promise(resolve => probe.close(resolve));

  const handle = await startServer({
    port: reservedPort,
    paths,
    onboarding: false,
    tokenSourceFactory: () => ({
      lastPath: 'none',
      getToken: async () => { throw new Error('offline test'); },
      ensureToken: async () => { throw new Error('offline test'); },
    }),
  });
  t.after(async () => {
    await handle.close();
  });
  const baseUrl = `http://127.0.0.1:${handle.port}`;

  const statusRes = await fetch(`${baseUrl}/api/update/status`);
  assert.equal(statusRes.status, 200);
  const status = await statusRes.json();
  assert.equal(status.supported, false);
  assert.equal(status.updateAvailable, false);
  assert.equal(status.capabilities.includes('update'), false);
  assert.equal(status.automatic.enabled, false);
  assert.equal(status.automatic.phase, 'disabled');
  assert.match(status.automatic.reason, /source-only/i);
  assert.equal(relayHits, 0, 'source-only mode must not poll Relay update metadata');

  for (const endpoint of ['/api/update', '/api/update/check']) {
    const res = await fetch(`${baseUrl}${endpoint}`, {
      method: 'POST',
      headers: { accept: 'application/json' },
    });
    assert.equal(res.status, 409);
    const body = await res.json();
    assert.equal(body.error, 'SELF_UPDATE_DISABLED');
  }

  const enableAuto = await fetch(`${baseUrl}/api/update/automatic`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ enabled: true, channel: 'stable' }),
  });
  assert.equal(enableAuto.status, 409);
  assert.equal((await enableAuto.json()).error, 'SELF_UPDATE_DISABLED');

  // Disabling auto-update while switching channel still works without starting polling
  const setChannel = await fetch(`${baseUrl}/api/update/automatic`, {
    method: 'POST',
    headers: { 'content-type': 'application/json' },
    body: JSON.stringify({ enabled: false, channel: 'preview' }),
  });
  assert.equal(setChannel.status, 200);
  assert.equal(relayHits, 0);

  // CLI `twin update` fails closed with clear guidance
  const cliEntry = fileURLToPath(new URL('../dist/index.js', import.meta.url));
  await assert.rejects(
    execFileAsync(process.execPath, [cliEntry, 'update'], {
      env: { ...process.env, TWIN_DISABLE_SELF_UPDATE: '1' },
    }),
    err => err.code !== 0 && /source-only|TWIN_DISABLE_SELF_UPDATE/i.test(err.stderr ?? ''),
  );
});
