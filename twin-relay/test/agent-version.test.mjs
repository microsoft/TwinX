// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Headless tests for the agent-version / last-online portal feature.
//
// Dependency-free: uses Node's built-in test runner (node:test) + node:assert
// against the COMPILED output in dist/. No Azure, no AAD, no live socket — this
// exercises the state plumbing (state.ts) and the portal rendering (pages.ts)
// directly. Run with `npm test` (which builds first) or, after a build,
// `node --test test/`.
//
// Covers:
//   - relay state round-trip: ws.ts-style writes surface via getBotConnectionInfo
//   - last-known agentVersion survives disconnect
//   - unknown bot returns null fields
//   - renderBotDetail update nudges (outdated / up-to-date / old-build / never-seen)
//   - renderAdminBots version column + update pill

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { createHmac } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { mkdtemp, rm } from 'node:fs/promises';
import { join } from 'node:path';
import express from 'express';
import { classifyAgentVersion, compareAgentVersions } from '../dist/agent-versions.js';
import { AdminSettingsStore } from '../dist/portal/admin-settings.js';
import { buildAuth } from '../dist/portal/auth.js';
import { buildPortalRouter, readAgentReleaseVersions } from '../dist/portal/routes.js';
import { getBotState, getBotConnectionInfo, parseReportedMachineName } from '../dist/relay/state.js';
import { renderBotDetail, renderAdminBots, renderBotsList } from '../dist/portal/pages.js';
import { csrfHeaders, generation, sessionStore } from './fixtures/portal-session.mjs';

const session = { oid: 'oid-1', upn: 'xiao@contoso.com', name: 'Xiao P' };

test('compareAgentVersions and classifyAgentVersion use numeric semver and never treat Preview as behind Stable', () => {
  assert.equal(compareAgentVersions('0.8.15', '0.8.5'), 1);
  assert.equal(compareAgentVersions('0.8.5', '0.8.15'), -1);
  assert.equal(compareAgentVersions('0.8.5', '0.8.5'), 0);
  assert.equal(compareAgentVersions('0.8.15-dev', '0.8.5'), null);

  assert.deepEqual(classifyAgentVersion('0.8.4', '0.8.5', '0.8.27'), { kind: 'update_available', running: '0.8.4', stable: '0.8.5' });
  assert.deepEqual(classifyAgentVersion('0.8.5', '0.8.5', '0.8.27'), { kind: 'up_to_date', running: '0.8.5', stable: '0.8.5' });
  assert.deepEqual(classifyAgentVersion('0.8.27', '0.8.27', '0.8.27'), { kind: 'up_to_date', running: '0.8.27', stable: '0.8.27' });
  assert.deepEqual(classifyAgentVersion('0.8.27', '0.8.5', '0.8.27'), { kind: 'preview_current', running: '0.8.27', stable: '0.8.5', preview: '0.8.27' });
  assert.deepEqual(classifyAgentVersion('0.8.15', '0.8.5', '0.8.27'), { kind: 'preview_outdated', running: '0.8.15', stable: '0.8.5', preview: '0.8.27' });
  assert.deepEqual(classifyAgentVersion('0.8.15', '0.8.5', null), { kind: 'ahead_of_stable', running: '0.8.15', stable: '0.8.5' });
  assert.deepEqual(classifyAgentVersion('0.8.28', '0.8.5', '0.8.27'), { kind: 'ahead_of_stable', running: '0.8.28', stable: '0.8.5' });
  assert.deepEqual(classifyAgentVersion('0.8.15-dev', '0.8.5', '0.8.27'), { kind: 'unknown_latest', running: '0.8.15-dev' });
  assert.deepEqual(classifyAgentVersion('0.8.15', null, '0.8.27'), { kind: 'unknown_latest', running: '0.8.15' });
  assert.deepEqual(classifyAgentVersion(null, '0.8.5', '0.8.27'), { kind: 'unreported' });
});

test('Portal owner list renders Preview states server-side and never prompts a downgrade to older Stable', () => {
  const bots = [
    botRec('older-preview'),
    botRec('current-preview'),
    botRec('outdated-stable'),
    botRec('current-stable'),
  ];
  const page = renderBotsList({
    session,
    myBots: bots,
    myBotsConnections: {
      'older-preview': { connected: true, agentVersion: '0.8.15', caps: ['update'] },
      'current-preview': { connected: true, agentVersion: '0.8.27', caps: ['update'] },
      'outdated-stable': { connected: true, agentVersion: '0.8.4', caps: ['update'] },
      'current-stable': { connected: true, agentVersion: '0.8.5', caps: ['update'] },
    },
    canCreate: true,
    isAdmin: false,
    role: 'creator',
    latestAgentVersion: '0.8.5',
    latestPreviewVersion: '0.8.27',
  });
  assert.ok(!page.includes('var previewRows ='), 'legacy client-side preview script removed');

  const tbodyStart = page.indexOf('<tbody>');
  assert.ok(tbodyStart > 0, 'list table body exists');
  const rowFor = (id) => {
    const start = page.indexOf(`/portal/bots/${id}`, tbodyStart);
    assert.ok(start > 0, `row for ${id} exists`);
    const trStart = page.lastIndexOf('<tr', start);
    const trEnd = page.indexOf('</tr>', start);
    return page.slice(trStart, trEnd);
  };

  const olderPreview = rowFor('older-preview');
  assert.ok(olderPreview.includes('v0.8.15'), 'shows running version');
  assert.ok(olderPreview.includes('class="badge preview"'), 'marks older Preview with Preview badge');
  assert.ok(!olderPreview.includes('upd-arrow'), 'no downgrade arrow on older Preview');
  assert.ok(!olderPreview.includes('aria-label="Update to v0.8.5"'), 'no downgrade button to Stable');
  assert.ok(!olderPreview.includes('data-update-form'), 'no remote-update form on older Preview');
  assert.ok(olderPreview.includes('v0.8.27 in Console'), 'guides user to update Preview in Console');

  const currentPreview = rowFor('current-preview');
  assert.ok(currentPreview.includes('v0.8.27'));
  assert.ok(currentPreview.includes('class="badge preview"'));
  assert.ok(currentPreview.includes('✓ up to date'));
  assert.ok(!currentPreview.includes('data-update-form'));

  const outdatedStable = rowFor('outdated-stable');
  assert.ok(outdatedStable.includes('v0.8.4'));
  assert.ok(outdatedStable.includes('upd-arrow'));
  assert.ok(outdatedStable.includes('aria-label="Update to v0.8.5"'));

  const currentStable = rowFor('current-stable');
  assert.ok(currentStable.includes('v0.8.5'));
  assert.ok(currentStable.includes('✓ up to date'));
  assert.ok(!currentStable.includes('class="badge preview"'));

  // Even when preview metadata is unavailable, a version newer than Stable never prompts a downgrade.
  const noPreviewMeta = renderBotsList({
    session,
    myBots: [botRec('ahead')],
    myBotsConnections: { ahead: { connected: true, agentVersion: '0.8.15', caps: ['update'] } },
    canCreate: true,
    isAdmin: false,
    role: 'creator',
    latestAgentVersion: '0.8.5',
    latestPreviewVersion: null,
  });
  assert.ok(noPreviewMeta.includes('class="badge preview"'));
  assert.ok(noPreviewMeta.includes('newer than stable'));
  assert.ok(!noPreviewMeta.includes('aria-label="Update to v0.8.5"'));
  assert.ok(!noPreviewMeta.includes('data-current="'));

  // After promotion (stable === preview === running), bot is regular up-to-date Stable (no Preview badge).
  const promoted = renderBotsList({
    session,
    myBots: [botRec('promoted')],
    myBotsConnections: { promoted: { connected: true, agentVersion: '0.8.27', caps: ['update'] } },
    canCreate: true,
    isAdmin: false,
    role: 'creator',
    latestAgentVersion: '0.8.27',
    latestPreviewVersion: '0.8.27',
  });
  assert.ok(promoted.includes('✓ up to date'));
  assert.ok(!promoted.includes('class="badge preview"'));
});

test('renderBotDetail and renderAdminBots mark Preview bots without downgrade nudges', () => {
  const olderDetail = renderBotDetail({
    session,
    bot: botRec('detail-preview-old'),
    isOwner: true,
    canDeprovision: false,
    isAdmin: true,
    role: 'creator',
    connection: { connected: true, connectedSince: Date.now() - 1000, ownerUpn: 'x@c.com', agentVersion: '0.8.15', lastSeenAt: Date.now() },
    latestAgentVersion: '0.8.5',
    latestPreviewVersion: '0.8.27',
  });
  assert.ok(olderDetail.includes('class="badge preview"'));
  assert.ok(!olderDetail.includes('Update available — '), 'no Stable downgrade flash on detail page');
  assert.ok(olderDetail.includes('Newer Preview version <code>v0.8.27</code> is available'));
  assert.ok(olderDetail.includes('preview <code>v0.8.27</code>'));

  const currentDetail = renderBotDetail({
    session,
    bot: botRec('detail-preview-cur'),
    isOwner: true,
    canDeprovision: false,
    isAdmin: true,
    role: 'creator',
    connection: { connected: true, connectedSince: Date.now() - 1000, ownerUpn: 'x@c.com', agentVersion: '0.8.27', lastSeenAt: Date.now() },
    latestAgentVersion: '0.8.5',
    latestPreviewVersion: '0.8.27',
  });
  assert.ok(currentDetail.includes('class="badge preview"'));
  assert.ok(!currentDetail.includes('Update available — '));
  assert.ok(currentDetail.includes('running the latest published Preview bundle'));

  const previewBot = botRec('admin-preview');
  const adminHtml = renderAdminBots({
    session,
    bots: [previewBot],
    list: { q: '', sort: 'created', order: 'desc', page: 1, pageSize: 25, total: 1, sortOptions: [{ value: 'created', label: 'Created' }] },
    fleetConnections: {
      [previewBot.botAppId]: { connected: true, connectedSince: Date.now() - 1000, ownerUpn: 'x@c.com', agentVersion: '0.8.15', lastSeenAt: Date.now() },
    },
    latestAgentVersion: '0.8.5',
    latestPreviewVersion: '0.8.27',
  });
  assert.ok(adminHtml.includes('v0.8.15'));
  assert.ok(!adminHtml.includes('v0.8.15 ⬆'), 'admin fleet never flags Preview as behind Stable');
  assert.ok(adminHtml.includes('class="badge preview"'));
  assert.ok(adminHtml.includes('Preview: <code>v0.8.27</code>'));
});

test('portal /version and /update routes read stable+preview catalog and block downgrading Preview to older Stable', async (t) => {
  const distApp = express();
  let serveCatalog = true;
  distApp.get('/api/agent/versions', (_req, res) => {
    if (!serveCatalog) { res.sendStatus(404); return; }
    res.json({ stable: { version: '0.8.5' }, preview: { version: '0.8.27' }, errors: {} });
  });
  distApp.get('/agent/version.json', (_req, res) => res.json({ version: '0.8.5' }));
  const distServer = await new Promise((resolve) => {
    const s = distApp.listen(0, '127.0.0.1', () => resolve(s));
  });
  t.after(() => new Promise((resolve) => distServer.close(() => resolve())));
  const distBase = `http://127.0.0.1:${distServer.address().port}`;

  assert.deepEqual(await readAgentReleaseVersions(distBase, { bypassCache: true }), { stable: '0.8.5', preview: '0.8.27' });
  serveCatalog = false;
  assert.deepEqual(await readAgentReleaseVersions(distBase, { bypassCache: true }), { stable: '0.8.5', preview: null });
  serveCatalog = true;
  await readAgentReleaseVersions(distBase, { bypassCache: true });

  const dir = await mkdtemp(join(process.cwd(), '.twin-preview-route-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const adminSettings = AdminSettingsStore.local(join(dir, 'portal-settings.json'));
  await adminSettings.init(async () => false);

  const OWNER = '00000000-0000-4000-8000-000000000010';
  const BOT_ID = '22222222-2222-4222-8222-222222222222';
  const COOKIE_SECRET = 'preview-route-test-secret';
  let runningVersion = '0.8.15';
  const commands = [];

  const cfg = {
    port: 0, tenantId: 'tenant', appRegClientId: 'app', twinScope: 'twin.connect',
    publicBaseUrl: 'http://127.0.0.1',
    agentDistributionUrl: distBase,
    azureSubscriptionId: 'sub', azureResourceGroup: 'rg', azureRegion: 'eastus2',
    runningOnAzure: false, registryDbPath: '', cookieSecret: COOKIE_SECRET,
    uamiClientId: '', admins: [], creatorBootstrap: ['owner@example.com'], settingsPath: '', offlineNotice: true,
  };
  const app = express();
  app.use(express.json());
  app.use('/portal', buildPortalRouter({
    authFactory: (config, hooks) => buildAuth(config, { ...hooks, sessionStore }),
    cfg,
    repo: {
      getByBotAppId: (id) => (id === BOT_ID ? {
        botAppId: BOT_ID, displayName: 'Preview Bot', ownerOid: OWNER,
        ownerUpn: 'owner@example.com', ownerDisplayName: 'Owner', status: 'active', createdAt: 1,
      } : undefined),
      listAll: () => [],
      listByOwner: () => [],
    },
    settings: { get: () => ({ allowedCreators: ['*@example.com'], dbAdmins: [] }) },
    adminSettings,
    users: { upsertSignIn: async () => {}, listAll: () => [] },
    notes: { list: () => [], get: () => null },
    onRegistryChange: () => {},
    getConnectionInfo: () => ({
      connected: true, connectedSince: Date.now() - 1000, ownerUpn: 'owner@example.com',
      agentVersion: runningVersion, caps: ['update'], lastSeenAt: Date.now(),
    }),
    kickBot: () => false,
    sendCommand: (botAppId, cmd) => { commands.push({ botAppId, cmd }); return true; },
  }));

  const server = await new Promise((resolve) => {
    const s = app.listen(0, '127.0.0.1', () => resolve(s));
  });
  t.after(() => new Promise((resolve) => server.close(() => resolve())));
  const base = `http://127.0.0.1:${server.address().port}`;
  cfg.publicBaseUrl = base;

  const payload = Buffer.from(JSON.stringify({
    oid: OWNER, upn: 'owner@example.com', name: 'Owner', exp: Date.now() + 60_000, authMode: 'browser', generation,
  }), 'utf8').toString('base64url');
  const mac = createHmac('sha256', COOKIE_SECRET).update(`portal-session-v2:${payload}`).digest('base64url');
  const cookie = `twin_portal_session=${payload}.${mac}`;
  const headers = {
    ...csrfHeaders(cookie, COOKIE_SECRET),
    cookie,
    origin: base,
    'sec-fetch-site': 'same-origin',
    accept: 'application/json',
  };

  // Running older Preview 0.8.15 (ahead of Stable 0.8.5, behind Preview 0.8.27):
  const previewVer = await (await fetch(`${base}/portal/bots/${BOT_ID}/version`, { headers })).json();
  assert.equal(previewVer.version, '0.8.15');
  assert.equal(previewVer.latest, '0.8.5');
  assert.equal(previewVer.previewLatest, '0.8.27');
  assert.equal(previewVer.updateAvailable, false);

  const blockedUpdate = await fetch(`${base}/portal/bots/${BOT_ID}/update`, { method: 'POST', headers });
  assert.equal(blockedUpdate.status, 409);
  const blockedBody = await blockedUpdate.json();
  assert.equal(blockedBody.ok, false);
  assert.match(blockedBody.error, /newer than Stable v0\.8\.5/);
  assert.equal(commands.length, 0, 'must not send downgrade command to Preview bot');

  // Running outdated Stable 0.8.4:
  runningVersion = '0.8.4';
  const outdatedVer = await (await fetch(`${base}/portal/bots/${BOT_ID}/version`, { headers })).json();
  assert.equal(outdatedVer.updateAvailable, true);

  const allowedUpdate = await fetch(`${base}/portal/bots/${BOT_ID}/update`, { method: 'POST', headers });
  assert.equal(allowedUpdate.status, 202);
  assert.deepEqual(commands, [{ botAppId: BOT_ID, cmd: 'update' }]);
});

test('hosting names are bounded metadata and render escaped in owner, admin and detail pages', () => {
  assert.equal(parseReportedMachineName(' fixture-devbox '), 'fixture-devbox');
  assert.equal(parseReportedMachineName('x'.repeat(128)), 'x'.repeat(128));
  for (const value of [undefined, null, 123, {}, '', '   ', 'x'.repeat(129), 'name\ninjected', 'name\u0000', 'name\u007f', 'name\u0085'])
    assert.equal(parseReportedMachineName(value), null);
  const bot = botRec('machine-bot');
  const state = getBotState(bot.botAppId);
  state.socket = { connected: true };
  state.machineName = '<img src=x onerror=alert(1)>';
  function pages(connection) {
    return [
      renderBotsList({ session, myBots: [bot], myBotsConnections: { [bot.botAppId]: connection }, canCreate: true, isAdmin: false, role: 'creator' }),
      renderAdminBots({
        session, bots: [bot], fleetConnections: { [bot.botAppId]: connection },
        list: { q: '', sort: 'created', order: 'desc', page: 1, pageSize: 25, total: 1, sortOptions: [{ value: 'created', label: 'Created' }] },
      }),
      renderBotDetail({ session, bot, connection, isAdmin: false, isOwner: true, canDeprovision: true, role: 'creator' }),
    ];
  }
  for (const online of [true, false]) {
    state.socket = online ? { connected: true } : null;
    const rendered = pages(getBotConnectionInfo(bot.botAppId));
    for (const html of rendered) {
      assert.ok(html.includes('&lt;img src=x onerror=alert(1)&gt;'));
      assert.ok(!html.includes('<img src=x onerror=alert(1)>'));
    }
    const label = online ? 'Hosting machine' : 'Last reported hosting machine';
    for (const html of rendered) {
      assert.ok(html.includes(`<span role="img" aria-label="${label}" title="${label}">🖥️</span>`));
      assert.ok(!html.includes('Machine:') && !html.includes('Last machine:'));
    }
  }
  state.machineName = parseReportedMachineName(undefined);
  const olderClient = getBotConnectionInfo(bot.botAppId);
  assert.equal(olderClient.machineName, null);
  assert.match(pages(olderClient)[2], /Not reported by client/);
  for (const html of pages(olderClient).slice(0, 2)) assert.ok(!html.includes('🖥️'), 'no empty hosting icon in lists');
  assert.equal(getBotConnectionInfo('unknown-hosting-bot').machineName, null);
});

function botRec(botAppId) {
  return {
    botAppId,
    displayName: "Xiao's Twin",
    ownerOid: 'oid-1',
    ownerDisplayName: 'Xiao P',
    ownerUpn: 'xiao@contoso.com',
    status: 'active',
    provisioningMode: 'auto',
    createdAt: Date.now() - 86_400_000,
  };
}

function detail(connection, latest) {
  return renderBotDetail({
    session,
    bot: botRec('bot-' + Math.random().toString(36).slice(2)),
    isOwner: true,
    canDeprovision: false,
    isAdmin: true,
    role: 'creator',
    connection,
    latestAgentVersion: latest,
  });
}

test('relay state round-trips agentVersion + lastSeenAt on connect', () => {
  const id = 'rt-connect';
  const s = getBotState(id);
  s.socket = { connected: true, id: 'sock1' };
  s.connectedSince = Date.now() - 3_600_000;
  s.ownerUpn = 'xiao@contoso.com';
  s.lastSeenAt = Date.now();
  s.agentVersion = '0.3.5';

  const info = getBotConnectionInfo(id);
  assert.equal(info.connected, true);
  assert.equal(info.agentVersion, '0.3.5');
  assert.equal(typeof info.lastSeenAt, 'number');
});

test('relay state keeps last-known agentVersion after disconnect', () => {
  const id = 'rt-disconnect';
  const s = getBotState(id);
  s.socket = { connected: true, id: 'sock1' };
  s.agentVersion = '0.3.5';
  s.lastSeenAt = Date.now();
  // ws.ts disconnect handler: drop socket, keep agentVersion, stamp lastSeenAt
  s.socket = null;
  s.connectedSince = null;
  s.lastSeenAt = Date.now();

  const info = getBotConnectionInfo(id);
  assert.equal(info.connected, false);
  assert.equal(info.agentVersion, '0.3.5', 'version survives disconnect');
});

test('getBotConnectionInfo for an unknown bot returns null fields', () => {
  const info = getBotConnectionInfo('never-existed-bot');
  assert.equal(info.connected, false);
  assert.equal(info.agentVersion, null);
  assert.equal(info.lastSeenAt, null);
});

test('renderBotDetail: outdated online agent shows Update available', () => {
  const html = detail(
    { connected: true, connectedSince: Date.now() - 3_600_000, ownerUpn: 'x@c.com', agentVersion: '0.3.5', lastSeenAt: Date.now() },
    '0.3.9',
  );
  assert.ok(html.includes('Agent version'), 'version rows present');
  assert.ok(html.includes('Update available — '), 'expected update block');
});

test('renderBotDetail: up-to-date agent shows no update block', () => {
  const html = detail(
    { connected: true, connectedSince: Date.now() - 3_600_000, ownerUpn: 'x@c.com', agentVersion: '0.3.9', lastSeenAt: Date.now() },
    '0.3.9',
  );
  assert.ok(!html.includes('Update available — '));
  assert.ok(!html.includes('Old build'));
});

test('renderBotDetail: no-version agent that has connected is flagged old build', () => {
  const html = detail(
    { connected: true, connectedSince: Date.now() - 1000, ownerUpn: 'x@c.com', agentVersion: null, lastSeenAt: Date.now() },
    '0.3.9',
  );
  assert.ok(html.includes('old build · update recommended'), 'expected old-build nudge');
});

test('renderBotDetail: never-connected bot is NOT flagged old build', () => {
  const html = detail(
    { connected: false, connectedSince: null, ownerUpn: null, agentVersion: null, lastSeenAt: null },
    '0.3.9',
  );
  assert.ok(!html.includes('old build · update recommended'));
  assert.ok(!html.includes('Old build — update recommended'));
});

test('renderBotDetail: latest unknown → no nudge even if version reported', () => {
  const html = detail(
    { connected: true, connectedSince: Date.now() - 1000, ownerUpn: 'x@c.com', agentVersion: '0.3.9', lastSeenAt: Date.now() },
    null,
  );
  assert.ok(!html.includes('Update available — '));
  assert.ok(!html.includes('Old build'));
});

test('renderAdminBots: fleet table consolidates version + dev tunnel into the Agent column', () => {
  const bot = botRec('admin-1');
  const html = renderAdminBots({
    session,
    bots: [bot],
    list: { q: '', sort: 'created', order: 'desc', page: 1, pageSize: 25, total: 1, sortOptions: [{ value: 'created', label: 'Created' }] },
    fleetConnections: {
      [bot.botAppId]: { connected: true, connectedSince: Date.now() - 1000, ownerUpn: 'x@c.com', agentVersion: '0.3.5', lastSeenAt: Date.now() },
    },
    latestAgentVersion: '0.3.9',
  });
  assert.ok(html.includes('<th class="nowrap">Agent'), 'consolidated Agent column');
  assert.ok(!html.includes('<th>Version</th>'), 'Version column folded into Agent');
  assert.ok(!html.includes('<th>Dev tunnel</th>'), 'Dev tunnel column folded into Agent');
  assert.ok(html.includes('v0.3.5 ⬆'), 'outdated agent still flagged with the compact update arrow');
});
