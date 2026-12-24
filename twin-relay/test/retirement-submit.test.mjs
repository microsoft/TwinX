// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { createHmac } from 'node:crypto';
import test from 'node:test';
import vm from 'node:vm';
import express from 'express';
import { configureRelayHttp } from '../dist/http.js';
import { buildAuth } from '../dist/portal/auth.js';
import { shell } from '../dist/portal/pages.js';
import { retirementForm } from '../dist/portal/retirement.js';
import { buildPortalRouter } from '../dist/portal/routes.js';
import { csrfHeaders, generation, sessionStore } from './fixtures/portal-session.mjs';

const ownerSession = {
  oid: '11111111-1111-4111-8111-111111111111',
  upn: 'owner@example.test',
  name: 'Owner',
  exp: Date.now() + 60_000,
  csrfToken: 'csrf-token',
};

const adminSession = {
  oid: '99999999-9999-4999-8999-999999999999',
  upn: 'admin@example.test',
  name: 'Admin',
  exp: Date.now() + 60_000,
  csrfToken: 'csrf-token',
};

const sampleBot = {
  botAppId: '22222222-2222-4222-8222-222222222222',
  displayName: 'Test Twin',
  ownerOid: ownerSession.oid,
  ownerUpn: ownerSession.upn,
  ownerDisplayName: ownerSession.name,
  uamiName: 'uami-test',
  uamiResourceId: '/uami-test',
  azureBotName: 'bot-test',
  manifestId: '33333333-3333-4333-8333-333333333333',
  iconColor: null,
  iconOutline: null,
  presetSlug: null,
  status: 'active',
  provisioningMode: 'auto',
  adminEnabled: null,
  revision: 'rev-1',
  createdAt: 1,
  updatedAt: 1,
};

function extractRetireScript(html) {
  const open = '<script>';
  const close = '</script>';
  const start = html.indexOf(open);
  assert.ok(start >= 0, 'expected inline retirement script opening tag');
  const end = html.indexOf(close, start + open.length);
  assert.ok(end > start, 'expected inline retirement script closing tag');
  return html.slice(start + open.length, end);
}

function makeElement({ textContent = '', attrs = {} } = {}) {
  const attrMap = new Map(Object.entries(attrs));
  const classes = new Set();
  return {
    disabled: false,
    textContent,
    style: { marginTop: '' },
    classList: {
      add(name) { classes.add(name); },
      remove(name) { classes.delete(name); },
      contains(name) { return classes.has(name); },
    },
    getAttribute(name) { return attrMap.has(name) ? attrMap.get(name) : null; },
    setAttribute(name, value) { attrMap.set(name, String(value)); },
    removeAttribute(name) { attrMap.delete(name); },
    closest(selector) {
      if (selector === 'button[name="step"]' && attrMap.get('name') === 'step') return this;
      return null;
    },
  };
}

function setupScriptHarness({ checks = { personal: 'removed', teams: 'absent', chats: 'removed' }, valid = true } = {}) {
  const html = retirementForm(sampleBot, ownerSession, 'confirm', checks);
  const source = extractRetireScript(html);

  const retireBtn = makeElement({
    textContent: 'Permanently deprovision',
    attrs: { name: 'step', value: 'retire', 'data-loading-label': 'Deprovisioning…' },
  });
  const editBtn = makeElement({
    textContent: 'Retry or edit checks',
    attrs: { name: 'step', value: 'edit' },
  });
  const statusEl = makeElement({ textContent: '' });

  const formAttrs = new Map();
  const formListeners = new Map();
  const windowListeners = new Map();
  const timers = [];
  let nextTimerId = 1;
  let formValid = valid;

  const form = {
    contains: el => el === retireBtn || el === editBtn || el === statusEl,
    checkValidity: () => formValid,
    getAttribute: name => formAttrs.has(name) ? formAttrs.get(name) : null,
    setAttribute: (name, value) => formAttrs.set(name, String(value)),
    removeAttribute: name => formAttrs.delete(name),
    querySelector: selector => {
      if (selector === 'button[data-retire-submit]') return retireBtn;
      if (selector === 'button[name="step"][value="edit"]') return editBtn;
      if (selector === '[data-retire-status]') return statusEl;
      return null;
    },
    addEventListener(type, fn) {
      formListeners.set(type, fn);
    },
  };

  const context = {
    document: {
      querySelector: selector => selector === 'form[data-retire-form]' ? form : null,
    },
    window: {
      addEventListener(type, fn) {
        windowListeners.set(type, fn);
      },
    },
    setTimeout(fn, ms) {
      const entry = { id: nextTimerId++, fn, ms, cleared: false };
      timers.push(entry);
      return entry.id;
    },
    clearTimeout(id) {
      const entry = timers.find(t => t.id === id);
      if (entry) entry.cleared = true;
    },
  };

  vm.runInNewContext(source, context);

  const fire = (targetMap, type, event = {}) => {
    const fn = targetMap.get(type);
    assert.ok(fn, `expected ${type} listener`);
    const evt = {
      defaultPrevented: false,
      preventDefault() { this.defaultPrevented = true; },
      ...event,
    };
    fn(evt);
    return evt;
  };

  const flushTimers = () => {
    for (const entry of timers) {
      if (!entry.cleared) {
        entry.cleared = true;
        entry.fn();
      }
    }
  };

  return {
    html,
    form,
    retireBtn,
    editBtn,
    statusEl,
    timers,
    setValid(next) { formValid = next; },
    click(target) { return fire(formListeners, 'click', { target }); },
    submit(opts = {}) { return fire(formListeners, 'submit', opts); },
    pageshow(persisted) { return fire(windowListeners, 'pageshow', { persisted }); },
    flushTimers,
  };
}

test('retirementForm renders loading hooks and shell CSS on confirm step only', () => {
  const checks = { personal: 'removed', teams: 'absent', chats: 'removed' };
  const confirmBody = retirementForm(sampleBot, ownerSession, 'confirm', checks);
  assert.ok(confirmBody.includes(`<form method="post" action="/portal/bots/${sampleBot.botAppId}/retire" data-retire-form>`));
  assert.ok(confirmBody.includes('<button type="submit" class="btn-danger" name="step" value="retire" data-retire-submit data-loading-label="Deprovisioning…">Permanently deprovision</button>'));
  assert.ok(confirmBody.includes('role="status" aria-live="polite" data-retire-status'));
  const scriptBody = extractRetireScript(confirmBody);
  assert.ok(scriptBody.includes('data-retire-form'));
  assert.doesNotMatch(confirmBody, /\son(?:click|change|submit|error)=/i, 'must remain Strong CSP compliant');
  assert.doesNotMatch(confirmBody, /innerHTML/, 'must remain Trusted Types compliant');

  const fullHtml = shell('Retire bot', ownerSession, confirmBody, { role: 'creator' });
  assert.match(fullHtml, /button\.btn-loading\s*\{/);
  assert.match(fullHtml, /\.owner-ui button\.btn-loading,\s*\.owner-ui button\.btn-loading:disabled\s*\{/);
  assert.match(fullHtml, /@keyframes btn-spin/);

  const checkBody = retirementForm(sampleBot, ownerSession, 'check');
  for (const forbidden of ['data-retire-form', 'data-retire-submit', '<script']) {
    assert.equal(checkBody.toLowerCase().includes(forbidden), false, `check step must not include ${forbidden}`);
  }

  const blockedAdminConfirm = retirementForm(
    sampleBot,
    adminSession,
    'confirm',
    { personal: 'unknown', teams: 'removed', chats: 'removed' },
  );
  for (const forbidden of ['data-retire-form', 'data-retire-submit', '<script']) {
    assert.equal(blockedAdminConfirm.toLowerCase().includes(forbidden), false, `blocked admin confirm must not include ${forbidden}`);
  }
});

test('valid Permanently deprovision submit shows loading immediately, preserves step=retire, and blocks duplicate submits', () => {
  const h = setupScriptHarness({ valid: true });

  const firstClick = h.click(h.retireBtn);
  assert.equal(firstClick.defaultPrevented, false);

  const firstSubmit = h.submit({ submitter: h.retireBtn });
  assert.equal(firstSubmit.defaultPrevented, false, 'first valid submit must proceed');
  assert.equal(h.retireBtn.classList.contains('btn-loading'), true);
  assert.equal(h.retireBtn.textContent, 'Deprovisioning…');
  assert.equal(h.retireBtn.getAttribute('aria-disabled'), 'true');
  assert.equal(h.retireBtn.getAttribute('aria-busy'), 'true');
  assert.equal(h.form.getAttribute('aria-busy'), null, 'form must not mark the live status region subtree busy');
  assert.match(h.statusEl.textContent, /Deprovisioning bot/);
  // Must stay enabled synchronously so the browser includes name="step" value="retire" in form data.
  assert.equal(h.retireBtn.disabled, false);
  assert.equal(h.editBtn.disabled, false);

  // Rapid duplicate click/submit before the 0ms timer fires must be blocked.
  const rapidClick = h.click(h.retireBtn);
  assert.equal(rapidClick.defaultPrevented, true);
  const rapidSubmit = h.submit({ submitter: h.retireBtn });
  assert.equal(rapidSubmit.defaultPrevented, true);
  const rapidEditClick = h.click(h.editBtn);
  assert.equal(rapidEditClick.defaultPrevented, true);

  // Next tick natively disables buttons after payload construction.
  assert.equal(h.timers.length, 1);
  assert.equal(h.timers[0].ms, 0);
  h.flushTimers();
  assert.equal(h.retireBtn.disabled, true);
  assert.equal(h.editBtn.disabled, true);
});

test('client-side validation failure does not enter loading state', () => {
  const h = setupScriptHarness({
    checks: { personal: 'unknown', teams: 'removed', chats: 'removed' },
    valid: false,
  });

  h.click(h.retireBtn);
  const invalidSubmit = h.submit({ submitter: h.retireBtn });
  assert.equal(invalidSubmit.defaultPrevented, false);
  assert.equal(h.retireBtn.classList.contains('btn-loading'), false);
  assert.equal(h.retireBtn.textContent, 'Permanently deprovision');
  assert.equal(h.retireBtn.disabled, false);
  assert.equal(h.statusEl.textContent, '');
  assert.equal(h.timers.length, 0);

  // Fixing validation allows a clean submission afterward.
  h.setValid(true);
  const validSubmit = h.submit({ submitter: h.retireBtn });
  assert.equal(validSubmit.defaultPrevented, false);
  assert.equal(h.retireBtn.classList.contains('btn-loading'), true);
});

test('Retry or edit checks does not trigger deprovisioning loading state', () => {
  const h = setupScriptHarness({ valid: false });

  const editClick = h.click(h.editBtn);
  assert.equal(editClick.defaultPrevented, false);
  const editSubmit = h.submit({ submitter: h.editBtn });
  assert.equal(editSubmit.defaultPrevented, false);
  assert.equal(h.retireBtn.classList.contains('btn-loading'), false);
  assert.equal(h.retireBtn.textContent, 'Permanently deprovision');
  assert.equal(h.retireBtn.disabled, false);
  assert.equal(h.editBtn.disabled, false);
  assert.equal(h.timers.length, 0);

  // Also works when synthetic submit lacks e.submitter and relies on clicked button tracking.
  h.click(h.editBtn);
  const fallbackSubmit = h.submit({});
  assert.equal(fallbackSubmit.defaultPrevented, false);
  assert.equal(h.retireBtn.classList.contains('btn-loading'), false);
});

test('bfcache pageshow resets loading state and cancels pending disable timer', () => {
  const h = setupScriptHarness({ valid: true });

  h.click(h.retireBtn);
  h.submit({ submitter: h.retireBtn });
  // Non-persisted pageshow while submitting must not wipe active loading state.
  h.pageshow(false);
  assert.equal(h.retireBtn.classList.contains('btn-loading'), true);

  h.flushTimers();
  assert.equal(h.retireBtn.disabled, true);
  assert.equal(h.editBtn.disabled, true);

  // Returning via browser history / bfcache restores normal interactive state.
  h.pageshow(true);
  assert.equal(h.retireBtn.disabled, false);
  assert.equal(h.editBtn.disabled, false);
  assert.equal(h.retireBtn.classList.contains('btn-loading'), false);
  assert.equal(h.retireBtn.getAttribute('aria-disabled'), null);
  assert.equal(h.retireBtn.getAttribute('aria-busy'), null);
  assert.equal(h.form.getAttribute('aria-busy'), null);
  assert.equal(h.retireBtn.textContent, 'Permanently deprovision');
  assert.equal(h.statusEl.textContent, '');

  // Re-submitting after bfcache restore works again, and early pageshow cancels pending timer.
  const retrySubmit = h.submit({ submitter: h.retireBtn });
  assert.equal(retrySubmit.defaultPrevented, false);
  assert.equal(h.retireBtn.classList.contains('btn-loading'), true);
  h.pageshow(true);
  h.flushTimers();
  assert.equal(h.retireBtn.disabled, false, 'cancelled timer must not re-disable after pageshow');
});

test('POST /portal/bots/:id/retire renders nonce-signed loading script under Strong CSP enforce-all and preserves step transitions', async t => {
  const secret = 'retire-submit-test-secret';
  const cfg = {
    port: 0, tenantId: 'tenant', appRegClientId: 'app', twinScope: 'twin.connect',
    publicBaseUrl: 'https://relay.example.test', azureSubscriptionId: 'sub',
    azureResourceGroup: 'rg', azureRegion: 'eastus2', runningOnAzure: false,
    registryDbPath: '', cookieSecret: secret,
    uamiClientId: '', admins: [], creatorBootstrap: [ownerSession.upn],
    settingsPath: '', offlineNotice: true,
  };
  let deprovisionCalls = 0;
  const repo = {
    reload: async () => {},
    getRetirement: () => null,
    getByBotAppId: id => id === sampleBot.botAppId ? sampleBot : null,
    listByOwnerOid: () => [sampleBot],
    listAll: () => [sampleBot],
    listActive: () => [sampleBot],
    refreshOwnerOnSignIn: async () => {},
    setStatus: async () => { deprovisionCalls++; return null; },
  };
  const app = express();
  configureRelayHttp(app, {
    getStrongCspConfig: () => ({ mode: 'enforce-all' }),
  });
  app.use('/portal', buildPortalRouter({
    cfg,
    repo,
    adminSettings: { getCached: () => ({ peerMessagesEnabled: false }) },
    authFactory: (c, hooks) => buildAuth(c, { ...hooks, sessionStore }),
    settings: { get: () => ({ allowedCreators: [ownerSession.upn], dbAdmins: [], networkUsers: [] }) },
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
    oid: ownerSession.oid, upn: ownerSession.upn, name: ownerSession.name,
    exp: Date.now() + 60_000, authMode: 'browser', generation,
  })).toString('base64url');
  const cookie = `twin_portal_session=${body}.${createHmac('sha256', secret).update('portal-session-v2:' + body).digest('base64url')}`;
  const csrf = csrfHeaders(cookie, secret);

  const postStep = async params => fetch(`${base}/portal/bots/${sampleBot.botAppId}/retire`, {
    method: 'POST',
    headers: {
      cookie,
      origin: cfg.publicBaseUrl,
      'sec-fetch-site': 'same-origin',
      'content-type': 'application/x-www-form-urlencoded',
      ...csrf,
    },
    body: new URLSearchParams({
      _csrf: csrf['x-csrf-token'],
      revision: sampleBot.revision,
      botAppId: sampleBot.botAppId,
      personal: 'removed',
      teams: 'absent',
      chats: 'removed',
      ...params,
    }),
  });

  // Step 1 -> Step 2 (confirm): includes nonced script and loading styles under Strong CSP enforce-all
  const confirmRes = await postStep({ step: 'review' });
  assert.equal(confirmRes.status, 200);
  const csp = confirmRes.headers.get('content-security-policy') ?? '';
  const nonceMatch = csp.match(/'nonce-([^']+)'/);
  assert.ok(nonceMatch, `expected CSP nonce, got: ${csp}`);
  const confirmHtml = await confirmRes.text();
  assert.ok(confirmHtml.includes('data-retire-form'));
  assert.ok(confirmHtml.includes(`<script nonce="${nonceMatch[1]}">`));
  assert.doesNotMatch(confirmHtml, /\son(?:click|change|submit|error)=/i);

  // Step 2 -> Edit checks still returns step 1 cleanly
  const editRes = await postStep({ step: 'edit' });
  assert.equal(editRes.status, 200);
  const editHtml = await editRes.text();
  assert.ok(editHtml.includes('1 · Remove the app in Teams first'));
  assert.ok(!editHtml.includes('data-retire-form'));

  // Step 2 -> Wrong confirmName returns 400 confirm page without deprovisioning
  const badNameRes = await postStep({ step: 'retire', confirmName: 'Wrong Name' });
  assert.equal(badNameRes.status, 400);
  const badNameHtml = await badNameRes.text();
  assert.ok(badNameHtml.includes('Enter the exact bot name to confirm removal.'));
  assert.ok(badNameHtml.includes('data-retire-form'));
  assert.equal(deprovisionCalls, 0);
});
