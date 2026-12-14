import test from 'node:test';
import assert from 'node:assert/strict';
import express from 'express';
import { existsSync } from 'node:fs';
import { execFileSync, spawnSync } from 'node:child_process';
import { mkdtemp, writeFile, readFile, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import { createHash } from 'node:crypto';
import { fileURLToPath } from 'node:url';
import { INSTALLER_RELAY_PLACEHOLDER, classifyAgentVersion, compareAgentVersions, mountAgentVersions, renderInstallScript } from '../dist/agent-versions.js';
import { resolveAgentDistributionUrl } from '../dist/config.js';
import { renderAdminBots, renderBotDetail, renderBotsList, renderRegisterForm } from '../dist/portal/pages.js';

test('agent distribution is local by default and only follows an explicit TWIN_AGENT_DISTRIBUTION_URL', () => {
  const shared = 'https://releases.example.test';
  for (const env of [
    {},
    { TWIN_ENVIRONMENT: 'prod', TWIN_INSTANCE_ID: '1' },
    { TWIN_ENVIRONMENT: 'test', TWIN_INSTANCE_ID: '0' },
    { TWIN_ENVIRONMENT: 'test', TWIN_INSTANCE_ID: '1' },
    { TWIN_ENVIRONMENT: 'test', TWIN_INSTANCE_ID: '2' },
    { TWIN_ENVIRONMENT: 'test', TWIN_INSTANCE_ID: '1', TWIN_AGENT_DISTRIBUTION_URL: 'local' },
  ]) {
    assert.equal(resolveAgentDistributionUrl(env), undefined);
  }
  assert.equal(resolveAgentDistributionUrl({ TWIN_AGENT_DISTRIBUTION_URL: ' https://releases.example.test/ ' }),
    shared);
  for (const source of ['not a URL', 'http://releases.example.test', 'https://user:password@releases.example.test',
    'https://releases.example.test/agent', 'https://releases.example.test/?token=secret', 'https://releases.example.test/#fragment']) {
    assert.throws(() => resolveAgentDistributionUrl({ TWIN_AGENT_DISTRIBUTION_URL: source }), /TWIN_AGENT_DISTRIBUTION_URL/);
  }
  assert.throws(() => resolveAgentDistributionUrl({
    TWIN_AGENT_DISTRIBUTION_URL: shared, TWIN_PUBLIC_BASE_URL: `${shared}/`,
  }), /TWIN_AGENT_DISTRIBUTION_URL/);
});

test('renderInstallScript binds deployment publicBaseUrl and leaves legacy scripts intact', () => {
  const rendered = renderInstallScript(`url='${INSTALLER_RELAY_PLACEHOLDER}'`, 'https://twin.contoso.example/');
  assert.equal(rendered, "url='https://twin.contoso.example'");
  assert.equal(renderInstallScript('no placeholder here', 'https://twin.contoso.example'), 'no placeholder here');
  for (const bad of ['', 'not-a-url', 'ftp://twin.contoso.example', 'https://u:p@twin.contoso.example', 'https://twin.contoso.example/?a=1']) {
    assert.throws(() => renderInstallScript(INSTALLER_RELAY_PLACEHOLDER, bad), /Invalid relay publicBaseUrl/);
  }
});

test('portal setup and register pages use deployment publicBaseUrl', () => {
  const prev = process.env.TWIN_PUBLIC_BASE_URL;
  delete process.env.TWIN_PUBLIC_BASE_URL;
  try {
    const session = { oid: 'owner-1', upn: 'owner@contoso.example', name: 'Owner', exp: 9999999999, csrfToken: 'csrf' };
    const bot = {
      botAppId: '11111111-1111-1111-1111-111111111111',
      displayName: 'Contoso Twin',
      ownerOid: 'owner-1',
      ownerUpn: 'owner@contoso.example',
      ownerDisplayName: 'Owner',
      status: 'active',
      createdAt: 1,
      revision: 'rev-1',
    };
    const detail = renderBotDetail({
      session, bot, isOwner: true, canDeprovision: true, isAdmin: false, role: 'creator',
      connection: null, publicBaseUrl: 'https://twin.contoso.example/',
    });
    assert.match(detail, /https:\/\/twin\.contoso\.example/);
    assert.match(detail, /node dist\/index\.js start/);
    assert.doesNotMatch(detail, /\/install\.ps1|\/install\.sh/);

    const fallbackDetail = renderBotDetail({
      session, bot, isOwner: true, canDeprovision: true, isAdmin: false, role: 'creator', connection: null,
    });
    assert.ok(fallbackDetail.includes('Contoso Twin'));

    const reg = renderRegisterForm({
      session, role: 'creator', publicBaseUrl: 'https://twin.contoso.example', azureResourceGroup: 'rg-contoso-twin', presets: [],
    });
    assert.match(reg, /<code>rg-contoso-twin<\/code>/);
  } finally {
    if (prev !== undefined) process.env.TWIN_PUBLIC_BASE_URL = prev;
  }
});

test('shared distribution follows new previews and downloads matching bytes without local fallback', async t => {
  const metadata = (version, bytes) => ({
    version, bundle: `twin-main-${version}.zip`, sha256: createHash('sha256').update(bytes).digest('hex'),
    size: Buffer.byteLength(bytes), platform: 'win32-x64',
  });
  const stable = metadata('0.7.12', 'stable bytes');
  let bytes = 'preview bytes';
  let preview = metadata('0.7.16', bytes);
  let unavailable = false;
  const upstream = express();
  upstream.use((_req, res, next) => unavailable ? res.status(503).send('source unavailable') : next());
  upstream.get('/api/agent/versions', (_req, res) => res.json({ stable, preview, errors: {} }));
  upstream.get('/agent/version.json', (_req, res) => res.json(stable));
  upstream.get('/agent/prerelease.json', (_req, res) => res.json(preview));
  upstream.get('/agent/:name', (req, res) => {
    if (req.params.name === preview.bundle) res.send(bytes);
    else if (req.params.name === `twin-main-${preview.version}.json`) res.json(preview);
    else res.sendStatus(404);
  });
  for (const path of ['/install.ps1', '/install.sh', '/uninstall.ps1', '/install-voice-devagent.ps1']) {
    upstream.get(path, (_req, res) => res.type('text/plain').send(`shared ${path}`));
  }
  const sourceServer = await new Promise(resolve => {
    const server = upstream.listen(0, '127.0.0.1', () => resolve(server));
  });
  t.after(() => new Promise(resolve => sourceServer.close(resolve)));
  const source = `http://127.0.0.1:${sourceServer.address().port}`;
  const relay = express();
  mountAgentVersions(relay, () => { throw new Error('Stale local metadata must not be read'); }, source);
  relay.get('/install.ps1', (_req, res) => res.send('stale installer'));
  relay.use('/agent', (_req, res) => res.json({ version: '0.6.8' }));
  relay.get('/api/health', (_req, res) => res.json({ status: 'ok' }));
  const relayServer = await new Promise(resolve => {
    const server = relay.listen(0, '127.0.0.1', () => resolve(server));
  });
  t.after(() => new Promise(resolve => relayServer.close(resolve)));
  const base = `http://127.0.0.1:${relayServer.address().port}`;

  const redirect = await fetch(`${base}/api/agent/versions?private=not-forwarded`, { redirect: 'manual' });
  assert.equal(redirect.status, 307);
  assert.equal(redirect.headers.get('cache-control'), 'no-store');
  assert.equal(redirect.headers.get('location'), `${source}/api/agent/versions`);
  assert.deepEqual(await (await fetch(`${base}/api/agent/versions`)).json(), { stable, preview, errors: {} });
  assert.deepEqual(await (await fetch(`${base}/agent/version.json`)).json(), stable);
  assert.deepEqual(await (await fetch(`${base}/agent/prerelease.json`)).json(), preview);
  for (const path of ['/install.ps1', '/install.sh', '/uninstall.ps1', '/install-voice-devagent.ps1']) {
    assert.equal(await (await fetch(`${base}${path}`)).text(), `shared ${path}`);
  }

  bytes = 'next preview bytes';
  preview = metadata('0.7.17', bytes);
  const updated = await (await fetch(`${base}/api/agent/versions`)).json();
  assert.deepEqual(updated, { stable, preview, errors: {} });
  assert.deepEqual(await (await fetch(`${base}/agent/twin-main-${preview.version}.json`)).json(), preview);
  const bundle = await fetch(`${base}/agent/${updated.preview.bundle}`);
  const downloaded = Buffer.from(await bundle.arrayBuffer());
  assert.equal(downloaded.length, updated.preview.size);
  assert.equal(createHash('sha256').update(downloaded).digest('hex'), updated.preview.sha256);
  assert.equal((await fetch(`${base}/agent/${preview.bundle}`, { method: 'HEAD' })).status, 200);
  assert.equal((await fetch(`${base}/agent/missing.zip`)).status, 404);
  unavailable = true;
  assert.equal((await fetch(`${base}/api/agent/versions`)).status, 503);
  assert.equal((await fetch(`${base}/agent/version.json`)).status, 503);
  assert.deepEqual(await (await fetch(`${base}/api/health`)).json(), { status: 'ok' });
});

test('version API exposes ordinary stable/preview pointers and promotion does not change artifact bytes', async () => {
  const root = await mkdtemp(join(tmpdir(), 'twin-version-api-'));
  const stable = { version: '1.0.0', bundle: 'twin-main-1.0.0.zip', sha256: 'a'.repeat(64), size: 5, platform: 'win32-x64' };
  const preview = { ...stable, version: '1.0.1', bundle: 'twin-main-1.0.1.zip', sha256: 'b'.repeat(64) };
  await writeFile(join(root, 'version.json'), JSON.stringify(stable));
  await writeFile(join(root, preview.bundle), 'bytes');
  const app = express();
  mountAgentVersions(app, name => existsSync(join(root, name)) ? join(root, name) : null);
  const server = await new Promise(resolve => { const server = app.listen(0, '127.0.0.1', () => resolve(server)); });
  const url = `http://127.0.0.1:${server.address().port}/api/agent/versions`;
  try {
    const initial = await (await fetch(url)).json();
    assert.equal(initial.stable.version, '1.0.0');
    assert.equal(initial.preview, null);
    await writeFile(join(root, 'prerelease.json'), JSON.stringify(preview));
    const staged = await (await fetch(url)).json();
    assert.deepEqual(staged.stable, stable);
    assert.deepEqual(staged.preview, preview);
    await writeFile(join(root, 'version.json'), JSON.stringify(preview));
    const promoted = await (await fetch(url)).json();
    assert.deepEqual(promoted.stable, promoted.preview);
    assert.equal(await readFile(join(root, preview.bundle), 'utf8'), 'bytes');
    await writeFile(join(root, 'twin-main-1.0.1.json'), JSON.stringify(preview));
    await writeFile(join(root, 'version.json'), JSON.stringify({ version: preview.version, bundle: preview.bundle }));
    const legacyPromoted = await (await fetch(url)).json();
    assert.deepEqual(legacyPromoted.stable, preview, 'unchanged minimal Promote pointer can reuse staged integrity metadata');
    await writeFile(join(root, 'prerelease.json'), '{broken');
    const partial = await (await fetch(url)).json();
    assert.deepEqual(partial.stable, preview);
    assert.equal(partial.preview, null);
    assert.equal(typeof partial.errors.preview, 'string');
  } finally {
    await new Promise(resolve => server.close(resolve));
    await rm(root, { recursive: true });
  }
});

test('portal version classification never prompts Preview bots to downgrade to older Stable', () => {
  assert.equal(compareAgentVersions('0.8.15', '0.8.5'), 1);
  assert.equal(classifyAgentVersion('0.8.15', '0.8.5', '0.8.27').kind, 'preview_outdated');
  assert.equal(classifyAgentVersion('0.8.27', '0.8.5', '0.8.27').kind, 'preview_current');
  assert.equal(classifyAgentVersion('0.8.27', '0.8.27', '0.8.27').kind, 'up_to_date');
  assert.equal(classifyAgentVersion('0.8.4', '0.8.5', '0.8.27').kind, 'update_available');

  const session = { oid: 'owner-1', upn: 'owner@contoso.example', name: 'Owner', exp: 9999999999, csrfToken: 'csrf' };
  const bot = {
    botAppId: '11111111-1111-1111-1111-111111111111',
    displayName: 'Preview Bot',
    ownerOid: 'owner-1',
    ownerUpn: 'owner@contoso.example',
    ownerDisplayName: 'Owner',
    status: 'active',
    createdAt: 1,
    revision: 'rev-1',
  };
  const conn = { connected: true, connectedSince: Date.now() - 1000, ownerUpn: 'owner@contoso.example', agentVersion: '0.8.15', caps: ['update'], lastSeenAt: Date.now() };

  const ownerList = renderBotsList({
    session, myBots: [bot], myBotsConnections: { [bot.botAppId]: conn },
    canCreate: true, isAdmin: false, role: 'creator',
    latestAgentVersion: '0.8.5', latestPreviewVersion: '0.8.27',
  });
  assert.ok(ownerList.includes('class="badge preview"'));
  assert.ok(ownerList.includes('v0.8.27 in Console'));
  assert.ok(!ownerList.includes('aria-label="Update to v0.8.5"'));
  assert.ok(!ownerList.includes('data-current="'));

  const detail = renderBotDetail({
    session, bot, isOwner: true, canDeprovision: true, isAdmin: false, role: 'creator',
    connection: conn, latestAgentVersion: '0.8.5', latestPreviewVersion: '0.8.27',
  });
  assert.ok(detail.includes('class="badge preview"'));
  assert.ok(!detail.includes('Update available — '));

  const adminList = renderAdminBots({
    session, bots: [bot], fleetConnections: { [bot.botAppId]: conn },
    list: { q: '', sort: 'created', order: 'desc', page: 1, pageSize: 25, total: 1, sortOptions: [{ value: 'created', label: 'Created' }] },
    latestAgentVersion: '0.8.5', latestPreviewVersion: '0.8.27',
  });
  assert.ok(adminList.includes('class="badge preview"'));
  assert.ok(!adminList.includes('v0.8.15 ⬆'));
});
