// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import vm from 'node:vm';
import { renderRegisterForm, renderBotDetail } from '../dist/portal/pages.js';

function fixture(fetchImpl) {
  const html = renderRegisterForm({
    session: { oid: 'owner', upn: 'owner@example.test', name: 'Owner' },
    role: 'creator', publicBaseUrl: 'https://relay.example.test', presets: [],
  });
  const start = html.indexOf('var registrationBusy = false;');
  const end = html.indexOf("attachSubmitFeedback('autoForm', 'Creating bot…');", start);
  assert.ok(start >= 0 && end > start);
  const source = html.slice(start, end) + "attachSubmitFeedback('autoForm', 'Creating bot…');";
  const calls = [], timers = [], nodes = [];
  const attrs = new Map();
  const button = {
    disabled: false,
    textContent: 'Create bot',
    classList: { add() {}, remove() {} },
  };
  const consent = { checked: false };
  const form = {
    action: '/portal/register',
    getAttribute: name => attrs.get(name),
    removeAttribute: name => attrs.delete(name),
    appendChild: node => nodes.push(node),
    querySelector: selector => selector === 'input[name=consent]' ? consent :
      selector === 'input[name=requestId]'
        ? { value: '11111111-1111-4111-8111-111111111111' }
        : button,
    querySelectorAll: () => [],
    addEventListener: (_name, listener) => { form.submit = listener; },
  };
  const context = {
    document: {
      getElementById: id => id === 'autoForm' ? form : id === 'cf-dialog' ? { showModal() {} } : null,
      createElement: () => ({ setAttribute() {}, appendChild() {} }),
    },
    DOMParser: class {
      parseFromString() { return { querySelector: () => ({ textContent: 'Invalid input' }) }; }
    },
    crypto: { randomUUID: () => '11111111-1111-4111-8111-111111111111' },
    FormData: class {},
    AbortSignal: { timeout: () => undefined },
    fetch: (...args) => { calls.push(args); return fetchImpl ? fetchImpl(...args) : new Promise(() => {}); },
    setTimeout: (fn, ms) => { timers.push({ fn, ms }); return 1; },
    clearTimeout() {},
    window: { location: { assign() {} } },
    Date,
  };
  vm.runInNewContext(source, context);
  return { html, attrs, button, consent, form, calls, timers, nodes };
}

test('consent cancel leaves form usable; confirmed rapid submits cause exactly one POST', () => {
  const f = fixture();
  const event = () => ({ preventDefault() {} });
  f.form.submit(event());
  f.form.submit(event());
  assert.equal(f.calls.length, 0);
  assert.equal(f.button.disabled, false);
  f.attrs.set('data-cf-confirmed', '1');
  f.consent.checked = true;
  f.form.submit(event());
  f.form.submit(event());
  assert.equal(f.calls.length, 1);
  assert.equal(f.button.disabled, true);
  assert.equal(f.calls[0][1].headers['X-Twin-Registration'], 'async');
  assert.ok(!f.nodes.some(node => /patient/.test(node.textContent ?? '')));
  const waitingTimer = f.timers.find(timer => timer.ms === 60_000);
  assert.ok(waitingTimer);
  waitingTimer.fn();
  assert.ok(f.nodes.some(node => /Please be patient, provisioning/.test(node.textContent ?? '')));
});

test('confirmation re-enters submit guards instead of bypassing them', () => {
  const { html } = fixture();
  assert.ok(html.includes('form.requestSubmit();'));
  assert.ok(!/[^.]form\.submit\(\);/.test(html));
  assert.ok(html.includes("form.getAttribute('data-cf-pending') === '1'"));
});

test('register form hides Connect existing bot UI even when mode=manual is passed, and restores Create bot on 4xx', async () => {
  const manualModeHtml = renderRegisterForm({
    session: { oid: 'owner', upn: 'owner@example.test', name: 'Owner' },
    role: 'creator', publicBaseUrl: 'https://relay.example.test', presets: [], mode: 'manual',
  });
  assert.doesNotMatch(manualModeHtml, /Connect existing bot|tabManual|paneManual|manualForm|value="manual"/);
  assert.ok(manualModeHtml.includes('id="autoForm"'));

  const f = fixture(async () => ({
    ok: false,
    status: 400,
    headers: new Headers({ 'content-type': 'text/html' }),
    text: async () => '<div class="flash error">Invalid input</div>',
  }));
  f.attrs.set('data-cf-confirmed', '1');
  f.consent.checked = true;
  let prevented = false;
  f.form.submit({ preventDefault() { prevented = true; } });
  assert.equal(prevented, true);
  assert.equal(f.calls.length, 1);
  assert.equal(f.calls[0][1].method, 'POST');
  assert.equal(f.calls[0][1].headers['X-Twin-Registration'], 'async');
  assert.equal(f.nodes[0].textContent, 'Creating your bot...');
  await new Promise(resolve => setImmediate(resolve));
  assert.equal(f.button.disabled, false);
  assert.equal(f.button.textContent, 'Create bot');
});

test('registration form omits internal Azure ops copy for owners while admin bot details keep the configured resource group', () => {
  const previous = process.env.TWIN_AZURE_RESOURCE_GROUP;
  process.env.TWIN_AZURE_RESOURCE_GROUP = 'rg-contoso-ops';
  try {
    assert.doesNotMatch(fixture().html, /rg-contoso-ops|What gets created|managed identity/);
  } finally {
    if (previous === undefined) delete process.env.TWIN_AZURE_RESOURCE_GROUP;
    else process.env.TWIN_AZURE_RESOURCE_GROUP = previous;
  }
});

test('register form and bot details render external deployment values without internal fallbacks', () => {
  const prevUrl = process.env.TWIN_PUBLIC_BASE_URL;
  const prevRg = process.env.TWIN_AZURE_RESOURCE_GROUP;
  delete process.env.TWIN_PUBLIC_BASE_URL;
  delete process.env.TWIN_AZURE_RESOURCE_GROUP;
  try {
    const session = { oid: 'owner', upn: 'owner@contoso.test', name: 'Owner', exp: Date.now() + 60_000 };
    const bot = {
      ownerOid: 'owner',
      ownerUpn: 'owner@contoso.test',
      ownerDisplayName: 'Owner',
      botAppId: '11111111-2222-4333-8444-555555555555',
      displayName: 'Contoso Twin',
      status: 'active',
      createdAt: Date.now(),
      provisioningMode: 'auto',
      revision: '1',
    };

    const registerHtml = renderRegisterForm({
      session,
      role: 'creator',
      publicBaseUrl: 'https://contoso-twin-relay.azurewebsites.net',
      azureResourceGroup: 'rg-contoso-twin',
      presets: [],
    });
    assert.doesNotMatch(registerHtml, /rg-contoso-twin/);

    const detailHtml = renderBotDetail({
      session,
      bot,
      isOwner: true,
      canDeprovision: true,
      isAdmin: false,
      role: 'creator',
      connection: null,
      publicBaseUrl: 'https://contoso-twin-relay.azurewebsites.net',
      azureResourceGroup: 'rg-contoso-twin',
    });
    assert.ok(detailHtml.includes('<code>https://contoso-twin-relay.azurewebsites.net</code>'));
    assert.ok(detailHtml.includes('node dist/index.js start'));
    assert.ok(!detailHtml.includes('/install.ps1'));
    assert.ok(!detailHtml.includes('rg-contoso-twin'));

    const adminDetailHtml = renderBotDetail({
      session,
      bot,
      isOwner: false,
      canDeprovision: true,
      isAdmin: true,
      role: 'admin',
      connection: null,
      publicBaseUrl: 'https://contoso-twin-relay.azurewebsites.net',
      azureResourceGroup: 'rg-contoso-twin',
    });
    assert.ok(adminDetailHtml.includes('rg-contoso-twin'));

    const fallbackDetailHtml = renderBotDetail({
      session,
      bot,
      isOwner: true,
      canDeprovision: true,
      isAdmin: false,
      role: 'creator',
      connection: null,
    });
    assert.ok(fallbackDetailHtml.includes('Contoso Twin'));
  } finally {
    if (prevUrl === undefined) delete process.env.TWIN_PUBLIC_BASE_URL;
    else process.env.TWIN_PUBLIC_BASE_URL = prevUrl;
    if (prevRg === undefined) delete process.env.TWIN_AZURE_RESOURCE_GROUP;
    else process.env.TWIN_AZURE_RESOURCE_GROUP = prevRg;
  }
});
