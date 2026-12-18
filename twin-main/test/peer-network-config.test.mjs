import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { createServer } from 'node:http';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import {
  initializeTwinPeerNetwork,
  patchLocalOverridesTwinPeerNetwork,
  readTwinPeerNetworkConfig,
  resolveTwinPeerNetworkEnabled,
  resolveConfigPaths,
  writeConfig,
} from '../dist/config.js';

async function fixture(t, overrides) {
  const dataDir = await mkdtemp(join(tmpdir(), 'twinx-peer-config-'));
  t.after(() => rm(dataDir, { recursive: true, force: true }));
  const paths = { dataDir, overridesPath: join(dataDir, 'local-overrides.json') };
  if (overrides) await writeFile(paths.overridesPath, JSON.stringify(overrides));
  return paths;
}

test('new clients stay off through eligibility changes and reconnects until explicitly enabled', async t => {
  const paths = await fixture(t);
  for (const eligible of [false, true, true, false, true]) {
    assert.equal(await initializeTwinPeerNetwork(paths, eligible), false);
    const config = await readTwinPeerNetworkConfig(paths);
    assert.equal(config.eligible, eligible);
    assert.equal(resolveTwinPeerNetworkEnabled(config.enabled), false);
    assert.equal(Object.hasOwn(config, 'enabled'), false);
  }
  await patchLocalOverridesTwinPeerNetwork(paths, true);
  assert.equal(await initializeTwinPeerNetwork(paths, true), true);
});

test('eligibility refresh preserves an explicit opt-out and unrelated settings', async t => {
  const paths = await fixture(t, {
    twinPeerNetwork: { enabled: false, eligible: false },
    autoUpdate: false,
  });
  assert.equal(await initializeTwinPeerNetwork(paths, true), false);
  assert.equal(await initializeTwinPeerNetwork(paths, true), false);
  assert.deepEqual(JSON.parse(await readFile(paths.overridesPath, 'utf8')), {
    twinPeerNetwork: { enabled: false, eligible: true },
    autoUpdate: false,
  });
});

test('an explicit opt-in survives temporary ineligibility without granting access', async t => {
  const paths = await fixture(t, { twinPeerNetwork: { enabled: true } });
  assert.equal(await initializeTwinPeerNetwork(paths, true), true);
  assert.equal(await initializeTwinPeerNetwork(paths, false), false);
  assert.deepEqual(await readTwinPeerNetworkConfig(paths), { enabled: true, eligible: false });
  assert.equal(await initializeTwinPeerNetwork(paths, true), true);
});

test('startup restores an eligible cache without enabling a client that never opted in', async t => {
  const { startServer } = await import('../dist/server.js');
  const { dataDir } = await fixture(t, {
    autoUpdate: false,
    shortcutsBootstrappedAt: Date.now(),
    terminus: { enabled: false },
  });
  const paths = resolveConfigPaths(dataDir);
  assert.equal(await initializeTwinPeerNetwork(paths, true), false);
  const relay = createServer((_req, res) => res.writeHead(503).end());
  await new Promise(resolve => relay.listen(0, '127.0.0.1', resolve));
  t.after(() => new Promise(resolve => {
    relay.closeAllConnections();
    relay.close(resolve);
  }));
  const relayBase = `http://127.0.0.1:${relay.address().port}`;
  await writeConfig(paths, {
    version: 1,
    botAppId: '11111111-1111-4111-8111-111111111111',
    displayName: 'Peer Startup Fixture',
    ownerOid: '22222222-2222-4222-8222-222222222222',
    ownerUpn: 'owner@example.test',
    aadTenantId: '33333333-3333-4333-8333-333333333333',
    aadAudience: 'api://44444444-4444-4444-8444-444444444444',
    aadScope: 'api://44444444-4444-4444-8444-444444444444/twin.connect',
    relayUrl: relayBase,
    relayPublicBaseUrl: relayBase,
    createdAt: 1700000000000,
    importedAt: 1700000001000,
  });
  const token = { accessToken: 'stub-token', expiresOnTimestamp: Date.now() + 3600_000 };
  const restored = Promise.withResolvers();
  const handle = await startServer({
    port: 0,
    paths,
    tokenSourceFactory: () => ({
      async getToken() { return token; },
      async ensureToken() { return token; },
      async clearCache() {},
    }),
    onLocalOrchestratorReady: orchestrator => restored.resolve({
      eligible: orchestrator.getTwinPeerNetworkEligible(),
      enabled: orchestrator.getTwinPeerNetworkEnabled(),
    }),
  });
  const timer = setTimeout(() => restored.reject(new Error('Peer startup observer was not called')), 10_000);
  try {
    assert.deepEqual(await restored.promise, { eligible: true, enabled: false });
  } finally {
    clearTimeout(timer);
    await handle.close();
  }
});
