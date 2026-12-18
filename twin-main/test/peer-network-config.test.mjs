import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import {
  initializeTwinPeerNetwork,
  patchLocalOverridesTwinPeerNetwork,
  readTwinPeerNetworkConfig,
  resolveTwinPeerNetworkEnabled,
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
