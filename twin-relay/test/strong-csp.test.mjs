import assert from 'node:assert/strict';
import { createHmac } from 'node:crypto';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import express from 'express';
import {
  applyRelayCsp,
  buildRelayCspHeaders,
  configureRelayHttp,
  injectScriptNonces,
  mountRelayNotFound,
  PORTAL_CSP,
  PORTAL_TRUSTED_TYPES,
  RELAY_DEFAULT_CSP,
  RELAY_STRONG_DEFAULT_CSP,
  WHATS_NEW_CSP,
} from '../dist/http.js';
import {
  AdminSettingsStore,
  AdminSettingsValidationError,
  normalizeCspReportUri,
  normalizeStrongCspMode,
} from '../dist/portal/admin-settings.js';
import { buildAuth } from '../dist/portal/auth.js';
import { buildPortalRouter } from '../dist/portal/routes.js';
import { csrfHeaders, generation, sessionStore } from './fixtures/portal-session.mjs';

const REPORT_URI = 'https://csp-reports.contoso.example/report/00000000-0000-4000-8000-000000000001/twin-relay-sample';

test('injectScriptNonces adds nonce to executable scripts only and ignores strings inside script bodies', () => {
  const html = [
    '<!doctype html><html><head>',
    '<script src="/a.js"></script>',
    '<script nonce="already">ok()</script>',
    '<script id="data" type="application/json">{"x":"<script>nope</script>"}</script>',
    '<script>var s = "<script>literal"; console.log(s);</script>',
    '</head><body><p>hi</p></body></html>',
  ].join('');
  const out = injectScriptNonces(html, 'N0NC3==');
  assert.match(out, /<script nonce="N0NC3==" src="\/a\.js"><\/script>/);
  assert.match(out, /<script nonce="already">ok\(\)<\/script>/);
  assert.match(out, /<script id="data" type="application\/json">\{"x":"<script>nope<\/script>"\}<\/script>/);
  assert.match(out, /<script nonce="N0NC3==">var s = "<script>literal"; console\.log\(s\);<\/script>/);
});

test('buildRelayCspHeaders produces expected M1/M2/M3 headers', () => {
  assert.deepEqual(buildRelayCspHeaders('portal', { mode: 'off', nonce: 'abc', reportUri: REPORT_URI }), {
    csp: PORTAL_CSP,
  });
  assert.deepEqual(buildRelayCspHeaders('default', { mode: 'off', reportUri: REPORT_URI }), {
    csp: RELAY_DEFAULT_CSP,
  });
  assert.deepEqual(buildRelayCspHeaders('default', { mode: 'report-only', reportUri: REPORT_URI }), {
    csp: `${RELAY_STRONG_DEFAULT_CSP}; report-uri ${REPORT_URI}`,
  });

  // M1: report-only
  const m1 = buildRelayCspHeaders('portal', { mode: 'report-only', nonce: 'abc', reportUri: REPORT_URI });
  assert.equal(m1.csp, PORTAL_CSP);
  assert.ok(m1.reportOnly?.includes("script-src 'nonce-abc' 'strict-dynamic'"));
  assert.ok(m1.reportOnly?.includes("base-uri 'none'"));
  assert.ok(m1.reportOnly?.includes("require-trusted-types-for 'script'"));
  assert.ok(m1.reportOnly?.includes(`trusted-types ${PORTAL_TRUSTED_TYPES}`));
  assert.ok(m1.reportOnly?.includes(`report-uri ${REPORT_URI}`));

  // M2: enforce-nonce + TT report-only
  const m2 = buildRelayCspHeaders('portal', { mode: 'enforce-nonce', nonce: 'abc', reportUri: REPORT_URI });
  assert.ok(m2.csp.includes("script-src 'nonce-abc' 'strict-dynamic'"));
  assert.ok(!m2.csp.includes("require-trusted-types-for 'script'"));
  assert.ok(m2.csp.includes(`report-uri ${REPORT_URI}`));
  assert.ok(m2.reportOnly?.includes("require-trusted-types-for 'script'"));
  assert.ok(m2.reportOnly?.includes(`trusted-types ${PORTAL_TRUSTED_TYPES}`));

  // M2 + M3: enforce-all
  const m3 = buildRelayCspHeaders('portal', { mode: 'enforce-all', nonce: 'abc', reportUri: REPORT_URI });
  assert.ok(m3.csp.includes("script-src 'nonce-abc' 'strict-dynamic'"));
  assert.ok(m3.csp.includes("require-trusted-types-for 'script'"));
  assert.ok(m3.csp.includes(`trusted-types ${PORTAL_TRUSTED_TYPES}`));
  assert.ok(m3.csp.includes(`report-uri ${REPORT_URI}`));
  assert.equal(m3.reportOnly, undefined);

  // /whats-new stays script-src 'none' and enforces TT under enforce-all
  const wn = buildRelayCspHeaders('whats-new', { mode: 'enforce-all', nonce: 'abc', reportUri: REPORT_URI });
  assert.ok(wn.csp.includes("script-src 'none'"));
  assert.ok(wn.csp.includes("require-trusted-types-for 'script'"));
  assert.equal(buildRelayCspHeaders('whats-new', { mode: 'off' }).csp, WHATS_NEW_CSP);
});

test('configureRelayHttp switches Strong CSP mode dynamically without restart and injects per-request nonces', async t => {
  let config = { mode: 'report-only', reportUri: REPORT_URI };
  const app = express();
  configureRelayHttp(app, { getStrongCspConfig: () => config });
  app.get('/api/health', (_req, res) => res.json({ ok: true }));
  app.get('/portal', (_req, res) => res.type('html').send('<!doctype html><html><body><script>1+1</script></body></html>'));
  app.get('/portal/auth/logout', (_req, res) => {
    applyRelayCsp(res, 'portal');
    res.type('html').send('<!doctype html><html><body><script>2+2</script></body></html>');
  });
  mountRelayNotFound(app);

  const server = app.listen(0, '127.0.0.1');
  await new Promise(resolve => server.once('listening', resolve));
  t.after(() => new Promise(resolve => server.close(resolve)));
  const base = `http://127.0.0.1:${server.address().port}`;

  // API gets sandbox + report-uri when Strong CSP != off
  const apiRes = await fetch(`${base}/api/health`);
  assert.equal(apiRes.headers.get('content-security-policy'), `${RELAY_STRONG_DEFAULT_CSP}; report-uri ${REPORT_URI}`);

  // M1: report-only header + matching nonce in HTML
  const r1 = await fetch(`${base}/portal`);
  const html1 = await r1.text();
  const ro1 = r1.headers.get('content-security-policy-report-only') ?? '';
  const m1 = ro1.match(/'nonce-([^']+)'/);
  assert.ok(m1, `expected nonce in report-only header: ${ro1}`);
  assert.ok(html1.includes(`<script nonce="${m1[1]}">1+1</script>`));

  // Online mode switch -> M3 enforce-all with fresh per-request nonce
  config = { mode: 'enforce-all', reportUri: REPORT_URI };
  const r2 = await fetch(`${base}/portal`);
  const html2 = await r2.text();
  const csp2 = r2.headers.get('content-security-policy') ?? '';
  const m2 = csp2.match(/'nonce-([^']+)'/);
  assert.ok(m2, `expected nonce in enforce CSP: ${csp2}`);
  assert.notEqual(m2[1], m1[1], 'each request must get a distinct nonce');
  assert.ok(csp2.includes("require-trusted-types-for 'script'"));
  assert.equal(r2.headers.get('content-security-policy-report-only'), null);
  assert.ok(html2.includes(`<script nonce="${m2[1]}">1+1</script>`));

  // /portal/auth/logout enforces Strong CSP with frame-ancestors 'self'
  const rLogout = await fetch(`${base}/portal/auth/logout`);
  const logoutCsp = rLogout.headers.get('content-security-policy') ?? '';
  assert.ok(logoutCsp.split('; ').includes("frame-ancestors 'self'"));
  assert.ok(logoutCsp.split('; ').includes("require-trusted-types-for 'script'"));
});

test('AdminSettingsStore persists strongCspMode and validates cspReportUri', async t => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-strong-csp-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const store = AdminSettingsStore.local(join(dir, 'portal-settings.json'));
  await store.init(async () => false);

  assert.equal(store.getCached().strongCspMode, 'off');
  assert.equal(store.getCached().cspReportUri, undefined);
  assert.deepEqual(store.getStrongCspConfig(), { mode: 'off' });

  const saved = await store.update({
    agentAuthMode: 'legacy',
    botOfflineAutoReply: store.getCached().botOfflineAutoReply,
    strongCspMode: 'enforce-all',
    cspReportUri: REPORT_URI,
  }, store.getCached().revision);
  assert.equal(saved.strongCspMode, 'enforce-all');
  assert.equal(saved.cspReportUri, REPORT_URI);
  assert.deepEqual(store.getStrongCspConfig(), { mode: 'enforce-all', reportUri: REPORT_URI });

  // Omitting strongCspMode/cspReportUri preserves existing persisted values; empty string clears URI
  const preserved = await store.update({
    agentAuthMode: 'legacy',
    botOfflineAutoReply: saved.botOfflineAutoReply,
  }, saved.revision);
  assert.equal(preserved.strongCspMode, 'enforce-all');
  assert.equal(preserved.cspReportUri, REPORT_URI);

  const cleared = await store.update({
    agentAuthMode: 'legacy',
    botOfflineAutoReply: preserved.botOfflineAutoReply,
    cspReportUri: '',
  }, preserved.revision);
  assert.equal(cleared.cspReportUri, undefined);

  assert.throws(() => normalizeStrongCspMode('invalid'), AdminSettingsValidationError);
  assert.throws(() => normalizeCspReportUri('http://insecure.example/report'), AdminSettingsValidationError);
  assert.throws(() => normalizeCspReportUri('https://example.com/a;b'), AdminSettingsValidationError);
  assert.equal(normalizeCspReportUri(''), '');
});

test('POST /portal/admin/settings hot-switches Strong CSP mode and report-uri without restart', async t => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-strong-csp-route-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const adminOid = '00000000-0000-4000-8000-000000000009';
  const secret = 'strong-csp-route-test-secret';
  const cfg = {
    port: 0, tenantId: 'tenant', appRegClientId: 'app', twinScope: 'twin.connect',
    publicBaseUrl: 'https://relay.example.test', azureSubscriptionId: 'sub',
    azureResourceGroup: 'rg', azureRegion: 'eastus2', runningOnAzure: false,
    registryDbPath: join(dir, 'registry.json'), cookieSecret: secret,
    uamiClientId: '', admins: [adminOid], creatorBootstrap: [],
    settingsPath: join(dir, 'portal-settings.json'), offlineNotice: true,
  };
  const adminSettings = AdminSettingsStore.local(cfg.settingsPath);
  await adminSettings.init();
  const app = express();
  configureRelayHttp(app, { getStrongCspConfig: () => adminSettings.getStrongCspConfig() });
  const repo = {
    reload: async () => {},
    getByBotAppId: () => null,
    listByOwnerOid: () => [],
    listAll: () => [],
    listActive: () => [],
    refreshOwnerOnSignIn: async () => {},
  };
  app.use('/portal', buildPortalRouter({
    cfg, repo, adminSettings,
    authFactory: (c, hooks) => buildAuth(c, { ...hooks, sessionStore }),
    settings: { get: () => ({ allowedCreators: [], dbAdmins: [], networkUsers: [] }) },
    users: { upsertSignIn: async () => {}, listAll: () => [] },
    notes: { reload: async () => {}, recentPublished: () => [], list: () => [], get: () => null },
    getConnectionInfo: () => ({ connected: false, caps: [] }),
    kickBot: () => false,
    onRegistryChange: () => {},
  }));
  const server = app.listen(0, '127.0.0.1');
  await new Promise(resolve => server.once('listening', resolve));
  t.after(() => new Promise(resolve => server.close(resolve)));
  const base = `http://127.0.0.1:${server.address().port}`;
  const body = Buffer.from(JSON.stringify({
    oid: adminOid, upn: 'admin@example.test', name: 'Admin', exp: Date.now() + 60_000, authMode: 'browser', generation,
  })).toString('base64url');
  const cookie = `twin_portal_session=${body}.${createHmac('sha256', secret).update('portal-session-v2:' + body).digest('base64url')}`;
  const headers = {
    cookie,
    origin: cfg.publicBaseUrl,
    'sec-fetch-site': 'same-origin',
    accept: 'application/json',
    'content-type': 'application/json',
    ...csrfHeaders(cookie, secret),
  };

  // Before toggle: baseline CSP
  const before = await fetch(`${base}/portal/admin/settings`, { headers: { cookie, accept: 'text/html' } });
  assert.equal(before.status, 200);
  assert.equal(before.headers.get('content-security-policy'), PORTAL_CSP);
  const beforeHtml = await before.text();
  assert.doesNotMatch(beforeHtml, /\son(?:click|change|submit|error)=/i, 'Portal HTML must not contain inline event handlers');

  // Save enforce-all + report-uri online via JSON API
  const current = await (await fetch(`${base}/portal/admin/settings`, { headers: { cookie, accept: 'application/json' } })).json();
  const post = await fetch(`${base}/portal/admin/settings`, {
    method: 'POST',
    headers,
    body: JSON.stringify({
      agentAuthMode: current.agentAuthMode,
      botOfflineAutoReply: current.botOfflineAutoReply,
      strongCspMode: 'enforce-all',
      cspReportUri: REPORT_URI,
      revision: current.revision,
    }),
  });
  assert.equal(post.status, 200);

  // Immediately enforced on next HTML render without restart, with matching nonces
  const after = await fetch(`${base}/portal/admin/settings`, { headers: { cookie, accept: 'text/html' } });
  assert.equal(after.status, 200);
  const csp = after.headers.get('content-security-policy') ?? '';
  const match = csp.match(/'nonce-([^']+)'/);
  assert.ok(match, `expected enforced nonce in CSP: ${csp}`);
  assert.ok(csp.includes("require-trusted-types-for 'script'"));
  assert.ok(csp.includes(`report-uri ${REPORT_URI}`));
  const afterHtml = await after.text();
  assert.ok(afterHtml.includes(`<script nonce="${match[1]}">`), 'all executable scripts must carry the per-request nonce');
});
