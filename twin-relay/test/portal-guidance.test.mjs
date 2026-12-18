import assert from 'node:assert/strict';
import { createHash, createHmac } from 'node:crypto';
import { readFileSync } from 'node:fs';
import test from 'node:test';
import express from 'express';

import {
  renderBotsList,
  renderBotDetail,
  renderCollaborationGuidePage,
  renderDevWorkspaceGuidePage,
  shell,
} from '../dist/portal/pages.js';
import { renderAddToTeamsGuide } from '../dist/portal/guidance-pages.js';
import { buildPortalRouter } from '../dist/portal/routes.js';
import { buildAuth } from '../dist/portal/auth.js';
import { loadHandbook, serveHandbookHome } from '../dist/portal/handbook.js';
import { generation, sessionStore } from './fixtures/portal-session.mjs';

const OID = '00000000-0000-4000-8000-000000000123';
const SECRET = 'portal-guidance-test-secret';
const session = { oid: OID, upn: 'owner@example.test', name: 'Portal owner', exp: Date.now() + 60_000, generation };
const bot = {
  ownerOid: OID,
  ownerUpn: session.upn,
  ownerDisplayName: session.name,
  botAppId: 'bot-1',
  uamiName: 'uami',
  uamiResourceId: '/uami',
  azureBotName: 'azure-bot',
  displayName: 'Owner Twin',
  manifestId: 'manifest',
  iconColor: null,
  iconOutline: null,
  presetSlug: null,
  status: 'active',
  provisioningMode: 'auto',
  adminEnabled: null,
  revision: 'r1',
  createdAt: 1,
  updatedAt: 1,
};

function cookie() {
  const body = Buffer.from(JSON.stringify(session)).toString('base64url');
  const mac = createHmac('sha256', SECRET).update('portal-session-v2:' + body).digest('base64url');
  return `twin_portal_session=${body}.${mac}`;
}

function page(render) {
  return render({ session, isAdmin: true, role: 'admin' });
}

test('Home and handbook have New corner badges for every signed-in role', () => {
  for (const role of ['viewer', 'creator', 'admin']) {
    const html = shell('Test', session, '', { role, isAdmin: role === 'admin' });
    assert.equal((html.match(/class="nav-new" aria-hidden="true">New<\/span>/g) ?? []).length, 2);
    assert.ok(html.includes('href="/">home<span class="nav-new" aria-hidden="true">New</span>'));
    assert.ok(html.includes('href="/portal/guides">handbook<span class="nav-new" aria-hidden="true">New</span>'));
    assert.equal((html.match(/aria-description="New content"/g) ?? []).length, 2);
    assert.match(html, /\.portal-guide-link \{ position: relative; \}/);
    assert.match(html, /\.nav-new \{ position: absolute;/);
    assert.match(html, /\.nav-new \{[^}]*font-size: 8px;/);
    assert.match(html, /pointer-events: none;/);
    assert.doesNotMatch(html, /body > header \{ flex-wrap|header \.me a\.portal-guide-link \{ display/);
  }
});

test('add guide pairs each caption with the correct screenshot and lightbox source in order', () => {
  const expected = [
    ['1. Open Manage your apps', 'open-manage-apps.png', '30ad4c523156a32c20a73266460d7e8a9bf40d3aafca1b20dd2cd829e0bfe847'],
    ['2. Click Upload an app', 'click-upload-app.png', 'd9ff8350979ee04d6e604694bad8f72fd1b906cb0e33e45f3cde284004b063de'],
    ['3. Upload a custom app', 'upload-custom-app.png', '6c196c86b2a5594bf4b266f5479154993be8b2fb511cad5f72ff0e8e2677fd5d'],
    ['4. Add the bot', 'add-bot-app.png', 'd27edfb3fab865a8d285217370aefafccd4e02d4d5f8b47aa9ea48c6d6f5419c'],
    ['5. Choose where to start', 'choose-chat-channel.png', 'a56f3aacc43117a08091d1d66db0865c62850011c9de5d1057f14fb3dd47179c'],
    ['Add directly from a Team', 'add-to-standard-channel.png', 'b7daf09ad2526cb11165b272c9f48eb53ba899015575f209383933305519d3e9'],
  ];
  const figures = [...renderAddToTeamsGuide().matchAll(/<figure>([\s\S]*?)<\/figure>/g)];
  assert.equal(figures.length, expected.length);
  for (const [index, [caption, file, hash]] of expected.entries()) {
    const html = figures[index][1];
    const src = `/portal/guidance-assets/${file}`;
    assert.equal(html.match(/<figcaption><b>([^<]+)<\/b>/)?.[1], caption);
    assert.equal(html.match(/<img src="([^"]+)"/)?.[1], src);
    assert.equal(html.match(/data-src="([^"]+)"/)?.[1], src);
    assert.equal(html.match(/data-caption="([^"]+)"/)?.[1], caption);
    // The filenames previously matched while the PNG contents were swapped.
    for (const directory of ['public', 'dist/public']) {
      const bytes = readFileSync(new URL(`../${directory}/portal/guidance/${file}`, import.meta.url));
      assert.equal(createHash('sha256').update(bytes).digest('hex'), hash, `${directory}/${file}: correct visual`);
    }
  }
});

test('bots page links to the handbook without duplicate usage sections or a TSG header entry', () => {
  const html = renderBotsList({
    session,
    myBots: [],
    canCreate: true,
    isAdmin: true,
    role: 'admin',
  });
  assert.ok(html.includes('No bots yet'));
  assert.ok(html.includes('href="/portal/guides"'));
  assert.doesNotMatch(html, /Two ways to use Twin|One Twin, where you need it|class="tg-paths"/);
  assert.doesNotMatch(html, /href="\/portal\/troubleshooting/);
});

test('devbox guide adds exactly three setup steps and keeps desktop plus iPhone views', () => {
  const html = page(renderDevWorkspaceGuidePage);
  assert.ok(html.includes('Run development agents in parallel, from Teams.'));
  assert.ok(html.includes('Channels hold context'));
  assert.ok(html.includes('Posts isolate tasks'));
  assert.ok(html.includes('Dev agents run in parallel'));
  assert.ok(html.includes('Alex’s dev workspace'));
  assert.ok(html.includes('Private · Owner'));
  assert.ok(html.includes('tg-teams'));
  assert.ok(html.includes('tg-phone-shell'));
  assert.ok(html.includes('Code Agent added an update'));
  const steps = html.match(/<ol class="tg-dev-steps">([\s\S]*?)<\/ol>/);
  assert.ok(steps, 'setup steps are present near the hero');
  assert.equal((steps[1].match(/<li>/g) ?? []).length, 3);
  assert.ok(steps[1].includes('Create a Team in Microsoft Teams as your workspace.'));
  assert.ok(steps[1].includes('Create and configure your bots on their devboxes.'));
  assert.ok(steps[1].includes('Add the bots to the Team’s Standard channels.'));
  assert.ok(html.includes('tg-add-guide'));
  assert.equal((html.match(/Team owner/g) ?? []).length, 1);
});

test('collaboration guide renders named Twins, toggle, chart, and shared add guide', () => {
  const html = page(renderCollaborationGuidePage);
  assert.ok(html.includes('Delegate to the right person’s Twin.'));
  assert.match(html, /id="tg-chat" checked/);
  assert.ok(html.includes('id="tg-channel"'));
  assert.ok(html.includes('for="tg-chat">Chat'));
  assert.ok(html.includes('for="tg-channel">Channel'));
  assert.ok(html.includes('@Maya’s Twin'));
  assert.ok(html.includes('Maya’s Twin <span class="tg-bot-tag">Bot'));
  assert.ok(html.includes('@Sam’s Twin'));
  assert.ok(html.includes('Sam’s Twin <span class="tg-bot-tag">Bot'));
  assert.ok(html.includes('Release health · 7-day trend'));
  assert.ok(html.includes('Sep 2 deploy'));
  assert.ok(html.includes('latency +42%'));
  assert.ok(html.includes('aria-labelledby="tg-chart-title tg-chart-desc"'));
  assert.ok(html.includes('aria-label="Start video call"'));
  assert.ok(html.includes('aria-label="View participants"'));
  assert.ok(html.includes('class="tg-chatmsg tg-consecutive"'));
  assert.ok(html.includes('Seen by 4'));
  assert.ok(html.includes('class="tg-compose-tools"'));
  assert.ok(html.includes('<pre class="tg-code" aria-label="Proposed rollout guard code">'));
  assert.ok(html.includes('<table class="tg-rich-table">'));
  assert.ok(html.includes('<caption class="tg-visually-hidden">Datacenter rollout checks and owners</caption>'));
  assert.equal((html.match(/class="tg-thread"/g) ?? []).length, 1);
  assert.ok(html.includes('href="#add-to-teams"'));
  assert.ok(html.includes('id="add-to-teams" tabindex="-1"'));
  assert.ok(html.includes('1. Open Manage your apps'));
  assert.ok(html.includes('3. Upload a custom app'));
  assert.ok(html.includes('5. Choose where to start'));
  assert.ok(html.includes('Add directly from a Team'));
  assert.ok(html.includes('tg-add-guide'));
  assert.equal((html.match(/Team owner/g) ?? []).length, 1);
  assert.ok(html.includes('@media(prefers-reduced-motion:reduce){html{scroll-behavior:auto}}'));
  assert.ok(!/Wikimedia|Carl Lender|datacenter-server-racks|https?:\/\/[^"]+\.(?:jpg|png)/i.test(html));
  assert.ok(!/Choose a bot|Needs input|status dashboard/i.test(html));
});

test('original colleague illustrations stay focused on people asking their colleagues Twins', () => {
  const html = page(renderCollaborationGuidePage);
  assert.match(html, /Jordan Lee[\s\S]*?@Maya’s Twin/);
  assert.match(html, /Priya Rao[\s\S]*?@Sam’s Twin/);
  assert.doesNotMatch(html, /hb-peer|Final summary · no bot mentions|ask Sam’s Twin to cross-check/);
});

test('shared add guide has accessible lightbox triggers and one channel requirement note', () => {
  const html = renderAddToTeamsGuide();
  for (const [file, alt] of [
    ['open-manage-apps.png', 'Teams Store showing the Apps icon on the left rail'],
    ['click-upload-app.png', 'Teams Manage your apps page highlighting Upload an app'],
    ['upload-custom-app.png', 'Teams Upload an app dialog highlighting Upload under Upload a custom app'],
    ['add-bot-app.png', 'Teams app preview dialog showing the Add button'],
    ['choose-chat-channel.png', 'Teams Added successfully dialog showing Open for a personal chat'],
    ['add-to-standard-channel.png', 'Teams Manage team Apps tab showing Upload an app'],
  ]) {
    assert.ok(html.includes(`/portal/guidance-assets/${file}`));
    assert.ok(html.includes(`alt="${alt}`));
  }
  assert.equal((html.match(/data-tg-lightbox/g) ?? []).length, 6);
  assert.equal((html.match(/type="button"/g) ?? []).length, 6);
  assert.equal((html.match(/aria-haspopup="dialog"/g) ?? []).length, 6);
  assert.equal((html.match(/aria-controls="tg-lightbox"/g) ?? []).length, 6);
  assert.equal((html.match(/Click to enlarge/g) ?? []).length, 6);
  assert.doesNotMatch(html, /<a[^>]+guidance-assets/);
  assert.equal((html.match(/Team owner/g) ?? []).length, 1);
  assert.equal((html.match(/Standard channel/g) ?? []).length, 1);
  const twice = renderAddToTeamsGuide() + renderAddToTeamsGuide();
  assert.equal((twice.match(/data-tg-lightbox/g) ?? []).length, 12);
  assert.doesNotMatch(twice, /id="add-to-teams"/);
});

test('portal shell provides one accessible shared lightbox with close and focus-return hooks', () => {
  const html = page(renderDevWorkspaceGuidePage);
  assert.equal((html.match(/id="tg-lightbox"/g) ?? []).length, 1);
  assert.ok(html.includes('<dialog id="tg-lightbox"'));
  assert.ok(html.includes('aria-label="Close enlarged image"'));
  assert.ok(html.includes("dlg.showModal()"));
  assert.ok(html.includes("close.addEventListener('click', function(){ dlg.close(); })"));
  assert.ok(html.includes("if (e.target === dlg) dlg.close()"));
  assert.ok(html.includes("if (opener) opener.focus()"));
  assert.ok(html.includes("image.alt = trigger.getAttribute('data-alt')"));
  assert.ok(html.includes('@media (prefers-reduced-motion: reduce)'));
});

test('all production guide surfaces omit disclaimer copy', () => {
  const botDetail = renderBotDetail({
    session,
    bot,
    isOwner: true,
    canDeprovision: true,
    isAdmin: true,
    role: 'admin',
    connection: null,
  });
  for (const html of [
    page(renderDevWorkspaceGuidePage),
    page(renderCollaborationGuidePage),
    botDetail,
  ]) {
    assert.doesNotMatch(html, /Illustrative UI|not a real Teams screenshot|Illustrative preview|Illustrative product/i);
  }
});

test('bot details reuse screenshot guide and remove the setup video', () => {
  const html = renderBotDetail({
    session,
    bot,
    isOwner: true,
    canDeprovision: true,
    isAdmin: true,
    role: 'admin',
    connection: null,
  });
  assert.ok(html.includes('tg-add-guide'));
  assert.ok(html.includes('/portal/guidance-assets/upload-custom-app.png'));
  assert.ok(html.includes('/portal/guides/security-and-privacy'));
  assert.ok(html.includes('/portal/guides/troubleshooting'));
  assert.doesNotMatch(html, /href="\/portal\/troubleshooting/);
  assert.equal((html.match(/Team owner/g) ?? []).length, 1);
  assert.doesNotMatch(html, /<video|import-demo\.mp4|Download the video/i);
});

test('guidance routes require auth and render through the real portal shell', async (t) => {
  const cfg = {
    port: 0,
    tenantId: 'tenant',
    appRegClientId: 'app',
    twinScope: 'twin.connect',
    publicBaseUrl: 'http://127.0.0.1',
    azureSubscriptionId: 'subscription',
    azureResourceGroup: 'resource-group',
    azureRegion: 'eastus2',
    runningOnAzure: false,
    registryDbPath: '',
    cookieSecret: SECRET,
    uamiClientId: '',
    admins: [OID],
    creatorBootstrap: [],
    settingsPath: '',
    offlineNotice: true,
  };
  const app = express();
  app.get('/', serveHandbookHome);
  app.use('/portal', buildPortalRouter({
    authFactory: (c, h) => buildAuth(c, { ...h, sessionStore }),
    cfg,
    repo: {
      getByBotAppId: () => null,
      listByOwnerOid: () => [],
      listAll: () => [],
      listActive: () => [],
      refreshOwnerOnSignIn: async () => {},
    },
    settings: { get: () => ({ allowedCreators: [], dbAdmins: [] }) },
    adminSettings: { get: () => ({}) },
    users: { upsertSignIn: async () => {}, listAll: () => [] },
    onRegistryChange() {},
    getConnectionInfo: () => ({ connected: false, connectedSince: null, ownerUpn: null, caps: [] }),
    kickBot: () => false,
    sendCommand: () => false,
  }));
  const server = await new Promise((resolve) => {
    const listener = app.listen(0, '127.0.0.1', () => resolve(listener));
  });
  t.after(() => new Promise((resolve) => server.close(resolve)));
  const base = `http://127.0.0.1:${server.address().port}`;
  assert.equal((await fetch(`${base}/portal/troubleshooting`, { redirect: 'manual' })).status, 401);
  const oldTsg = await fetch(`${base}/portal/troubleshooting`, { redirect: 'manual', headers: { cookie: cookie() } });
  assert.equal(oldTsg.status, 302);
  assert.equal(oldTsg.headers.get('location'), '/portal/guides/troubleshooting');

  const { book, revision } = loadHandbook();
  assert.equal((await fetch(base + '/')).status, 200);
  for (const path of ['/portal/guides', ...book.chapters.map(c => `/portal/guides/${c.slug}`)]) {
    const unauth = await fetch(base + path, { redirect: 'manual' });
    assert.equal(unauth.status, 401);
    const response = await fetch(base + path, { headers: { cookie: cookie() } });
    assert.equal(response.status, 200);
    const html = await response.text();
    assert.ok(html.includes('<meta name="viewport" content="width=device-width, initial-scale=1">'));
    assert.ok(html.includes('TwinX Portal'));
    assert.doesNotMatch(html, /href="\/portal\/troubleshooting/);
    assert.equal(response.headers.get('x-handbook-revision'), revision);
  }
  assert.equal((await fetch(base + '/portal/guides/not-a-chapter', { headers: { cookie: cookie() } })).status, 404);
  assert.equal((await fetch(base + '/handbook/book.json')).status, 404, 'raw book is not public');
  for (const file of Object.keys(book.assets)) {
    const path = `${base}/portal/handbook-assets/${revision}/${file}`;
    assert.equal((await fetch(path)).status, 401);
    const response = await fetch(path, { headers: { cookie: cookie() } });
    assert.equal(response.status, 200);
    assert.equal(response.headers.get('content-type'), 'image/png');
    assert.ok(Buffer.from(await response.arrayBuffer()).equals(Buffer.from(book.assets[file], 'base64')));
  }

  for (const file of [
    'open-manage-apps.png',
    'click-upload-app.png',
    'upload-custom-app.png',
    'add-bot-app.png',
    'choose-chat-channel.png',
    'add-to-standard-channel.png',
  ]) {
    const unauth = await fetch(`${base}/portal/guidance-assets/${file}`);
    assert.equal(unauth.status, 401);
    const response = await fetch(`${base}/portal/guidance-assets/${file}`, {
      headers: { cookie: cookie() },
    });
    assert.equal(response.status, 200);
    assert.equal(response.headers.get('content-type'), 'image/png');
    const png = Buffer.from(await response.arrayBuffer());
    assert.ok(png.byteLength > 20_000, `${file} should be a non-trivial PNG`);
    assert.deepEqual(png.subarray(0, 8), Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]));
  }
});
