// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { renderRoutingAdminPage } from '../dist/portal/routing-admin-page.js';

const session = { oid: 'current-user', name: 'Current Admin', upn: 'current@example.test', exp: Date.now() + 60_000 };
const data = {
  instanceId: '1',
  settings: { enabled: true, defaultInstanceId: '0', revision: 'r1' },
  instances: [{ instanceId: '0', baseUrl: 'https://zero.example.test' }, { instanceId: '1', baseUrl: 'https://one.example.test' }],
  routes: [
    { key: 'route-current', userOid: 'current-user', displayName: 'Current Admin', userUpn: 'current@example.test', instanceId: '0', revision: 'route-r1', bypassed: true, isAdmin: true },
    { key: 'route-other', displayName: 'Other User', userUpn: 'other@example.test', instanceId: '1', revision: 'route-r2' },
  ],
  bypass: [
    { key: 'bypass-current', userOid: 'current-user', displayName: 'Current Admin', userUpn: 'current@example.test', revision: 'bypass-r1' },
  ],
  filters: { q: '', instanceId: '' },
  pagination: { page: 1, total: 2, totalPages: 1 },
  bypassPagination: { page: 1, total: 1, totalPages: 1 },
  currentUserOid: session.oid,
};

function page(input = data) {
  return renderRoutingAdminPage(session, input).split('<div id="routing-page">')[1];
}

test('two independent compact tables show a user in both lists with an ordinary destination', () => {
  const main = page().split('<dialog')[0];
  assert.equal((main.match(/<table /g) || []).length, 2);
  assert.match(main, /id="routing-users-title">User routes/);
  assert.match(main, /id="routing-bypass-title">Bypass/);
  assert.match(main, /id="routing-add"[^>]*>Add route/);
  assert.match(main, /id="routing-add-bypass"[^>]*>Add bypass/);
  assert.equal((main.match(/class="btn-neutral routing-edit"/g) || []).length, 2);
  assert.equal((main.match(/class="btn-neutral routing-remove"/g) || []).length, 1);
  assert.equal((main.match(/class="btn-neutral routing-delete"/g) || []).length, 2);
  const tables = [...main.matchAll(/<table [\s\S]*?<\/table>/g)].map(match => match[0]);
  for (const table of tables) assert.match(table, /current@example.test/);
  assert.match(tables[0], /<td class="nowrap">Instance 0<\/td>/);
  assert.match(tables[0], /<td class="nowrap">Instance 1<\/td>/);
  assert.doesNotMatch(tables[1], /Destination|Instance 0|routing-edit/);
  let visible = main;
  for (let prev = ''; visible !== prev; ) { prev = visible; visible = visible.replace(/<[^>]*>/g, ''); }
  assert.doesNotMatch(visible, /current-user|route-current|route-r1|https:|object ID/i);
});

test('the page has no exclusive mode, third user list or obsolete destination guidance', () => {
  const html = page();
  assert.doesNotMatch(html, /Known users|Saved:|Saved destination|immutable|migration|review.{0,10}bots|routing-mode|name="mode"|<th[^>]*>Mode/i);
  assert.match(html, /Applies to subsequent portal requests\./);
  assert.match(html, /'Remove bypass for ' \+ button\.dataset\.email \+ '\?'/);
});

test('native dialog supports manual identities, optional lookup and editable destinations', () => {
  const html = page();
  assert.match(html, /<dialog id="routing-dialog" aria-labelledby="routing-dialog-title">/);
  assert.match(html, /<form id="routing-rule-form">/);
  assert.match(html, /<input id="routing-name" name="displayName" type="text"[^>]*required>/);
  assert.match(html, /<input id="routing-email" name="userUpn" type="email"[^>]*required>/);
  assert.match(html, /<input id="routing-user-oid" type="hidden">/);
  assert.match(html, /<summary>Find existing user.*\(optional\)/);
  assert.match(html, /<select id="routing-target">/);
  assert.match(html, /target\.value = route\.instanceId/);
  assert.match(html, /body\.instanceId = target\.value/);
  assert.match(html, /get\('email'\)\.readOnly = true/);
  assert.match(html, /dialog\.showModal\(\)/);
  assert.match(html, /opener\?\.focus\(\)/);
  assert.match(html, /event\.key === 'Escape'/);
  assert.match(html, /role="status" aria-live="polite"/);
  assert.match(html, /id !== requestId/);
});

test('independent endpoint payloads preserve revisions and duplicate errors offer editing', () => {
  const html = page();
  assert.match(html, /\/portal\/admin\/routing\/users\?/);
  assert.match(html, /\/portal\/admin\/routing\/route\?/);
  assert.doesNotMatch(html, /\/portal\/admin\/routing\/rule/);
  assert.match(html, /credentials:'same-origin', redirect:'error'/);
  assert.match(html, /body\.key = selected\.key; body\.revision = selected\.revision/);
  assert.match(html, /isRemoval\(operation\) \? \{key:selected\.key, revision:selected\.revision\}/);
  assert.match(html, /operation === 'delete' \? 'route\/delete' : operation === 'remove' \? 'bypass\/remove' : operation/);
  assert.match(html, /e\.status === 409/);
  assert.match(html, /A route already exists for this user\./);
  assert.match(html, /e\.body\.route\?\.key/);
  assert.match(html, /e\.body\.existing\?\.key/);
  assert.match(html, /get\('edit-existing'\)\.addEventListener\('click', \(\) => loadRoute\(existingKey, existingUpn\)\)/);
  assert.match(html, /new URLSearchParams\(key \? \{key\} : \{userUpn\}\)/);
  assert.match(html, /existingUpn = body\.userUpn\.toLowerCase\(\)/);
  assert.doesNotMatch(html, /changed === false/);
});

test('empty state disables both add operations and escapes untrusted fields', () => {
  const html = page({ ...data, settings: null, routes: [], bypass: [], filters: { q: '"><script>alert(1)</script>', instanceId: '' } });
  assert.match(html, /Routing is not available yet/);
  assert.match(html, /aria-haspopup="dialog" disabled>Add route/);
  assert.match(html, /aria-haspopup="dialog" disabled>Add bypass/);
  assert.match(html, /&quot;&gt;&lt;script&gt;alert\(1\)&lt;\/script&gt;/);
  assert.match(html, /No matching routes/);
  assert.match(html, /No matching bypass entries/);
  const malicious = { ...data.routes[0], displayName: '<img src=x onerror=alert(1)>', userUpn: '"><script>bad()</script>' };
  const escaped = page({ ...data, routes: [malicious], bypass: [malicious] }).split('<dialog')[0];
  assert.doesNotMatch(escaped, /<img|<script/);
  assert.match(escaped, /&lt;img/);
});

test('independent pagination keeps shared filters without carrying forceRouting to normal navigation', () => {
  const input = { ...data, filters: { q: 'Other User', instanceId: '0', forceRouting: 'true' },
    pagination: { page: 2, total: 120, totalPages: 3 }, bypassPagination: { page: 2, total: 100, totalPages: 4 } };
  const html = renderRoutingAdminPage(session, input);
  const main = html.split('<div id="routing-page">')[1].split('<dialog')[0];
  assert.match(main, /q=Other\+User&amp;instanceId=0&amp;page=1&amp;bypassPage=2/);
  assert.match(main, /q=Other\+User&amp;instanceId=0&amp;page=3&amp;bypassPage=2/);
  assert.match(main, /q=Other\+User&amp;instanceId=0&amp;page=2&amp;bypassPage=1/);
  assert.match(main, /q=Other\+User&amp;instanceId=0&amp;page=2&amp;bypassPage=3/);
  const forcedLinks = [...html.matchAll(/href="([^"]*forceRouting[^"]*)"/g)].map(match => match[1]);
  assert.deepEqual(forcedLinks, ['https://one.example.test/portal?forceRouting=true']);
});

test('compact global settings stay available and all emitted JavaScript parses', () => {
  const html = page();
  assert.match(html, /id="routing-settings" class="routing-bar" method="POST"/);
  assert.match(html, /name="revision" value="r1"/);
  assert.match(html, /name="defaultInstanceId" required/);
  for (const match of html.matchAll(/<script>([\s\S]*?)<\/script>/gi)) {
    assert.doesNotThrow(() => new Function(match[1]), 'client script must parse');
  }
});

test('exactly three divided sections place search under User routes and test routing under settings', () => {
  const main = page().split('<dialog')[0];
  assert.equal((main.match(/<section /g) ?? []).length, 3);
  assert.equal((main.match(/<section class="card" /g) ?? []).length, 3);
  assert.match(main, /<h2 id="routing-settings-title">Routing settings<\/h2>/);
  assert.doesNotMatch(main, /<h2>Instance routing/);
  assert.ok(main.indexOf('routing-users-title') < main.indexOf('id="routing-filters"'));
  assert.ok(main.indexOf('id="routing-test-link"') < main.indexOf('routing-users-title'));
  assert.match(main, /target="_blank" rel="noopener noreferrer"/);
  const routeTable = main.match(/<table class="dense-admin" aria-labelledby="routing-users-title">[\s\S]*?<\/table>/)[0];
  assert.doesNotMatch(routeTable, /Test routing/);
  assert.match(main, /Admins bypass routing automatically/);
  assert.doesNotMatch(page(), /#routing-settings \{[^}]*border:/);
  assert.match(page(), /new URL|const instanceUrls/);
});

test('new route uses configured default, edit retains its target, and only Cancel dismisses the dialog', () => {
  const html = page();
  const target = html.match(/<select id="routing-target">([\s\S]*?)<\/select>/)[1];
  assert.match(target, /value="0" selected>Instance 0/);
  assert.doesNotMatch(target, /value="1" selected/);
  assert.match(html, /target\.value = defaultInstanceId/);
  assert.match(html, /target\.value = route\.instanceId/);
  assert.match(html, /defaultInstanceId = instanceUrls\[response\.settings\.defaultInstanceId\]/);
  assert.doesNotMatch(html, /id="routing-close"|get\('close'\)/);
  assert.match(html, /id="routing-cancel"/);
  assert.match(html, /event\.key === 'Escape'/);
  const missing = page({ ...data, settings: { ...data.settings, defaultInstanceId: '99' } });
  const missingTarget = missing.match(/<select id="routing-target">([\s\S]*?)<\/select>/)[1];
  assert.doesNotMatch(missingTarget, /value="[01]" selected/);
  assert.match(missing, /let defaultInstanceId = ""/);
  assert.match(missing, /default instance is unavailable/);
});

test('delete confirmation uses key and revision without altering bypass payloads', () => {
  const html = page();
  assert.match(html, /Delete route for/);
  assert.match(html, /Next routed visit will use the default instance/);
  assert.match(html, /data-revision="route-r1"/);
  assert.match(html, /operation === 'delete' \? 'route\/delete'/);
});
