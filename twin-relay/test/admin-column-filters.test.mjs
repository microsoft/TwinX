// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { renderAdminBots, renderUsersList } from '../dist/portal/pages.js';
import { COLUMN_FILTER_SCRIPT } from '../dist/portal/column-filters.js';
import { runInNewContext } from 'node:vm';

const session = { oid: 'admin', upn: 'admin@example.test', name: 'Admin', exp: 0 };
const base = { q: 'owner@example.test', sort: 'created', order: 'desc', page: 2, pageSize: 10, total: 30, sortOptions: [] };
const facet = (key, label, values, selected = []) => ({ key, label, options: values.map(value => ({ value, label: value })), selected });
test('bot columns expose only version/status/connection filters, preserve query and page state', () => {
  const html = renderAdminBots({
    session, bots: [], fleetConnections: {},
    list: { ...base, facets: [
      facet('version', 'Version', ['1.2.3', '1.3.0'], ['1.2.3']),
      facet('status', 'Registry status', ['active', 'disabled'], ['active']),
      facet('connection', 'Connection', ['online', 'offline']),
    ] },
  });
  assert.equal((html.match(/data-column-filter data-selected=/g) ?? []).length, 3);
  assert.match(html, /aria-label="Filter Version \(1 selected\)"/);
  assert.match(html, /aria-haspopup="dialog" aria-expanded="false"/);
  assert.match(html, /aria-label="Search versions"/);
  assert.doesNotMatch(html, /column-filter-owner|column-filter-botCount/);
  assert.match(html, /name="version" value="1.2.3" checked/);
  assert.match(html, /q=owner%40example.test[^"]*version=1.2.3[^"]*status=active[^"]*page=3/);
  assert.match(html, /No bots match these filters/);
  const versionForm = html.match(/<dialog id="column-filter-version"[\s\S]*?<\/dialog>/)[0];
  assert.doesNotMatch(versionForm, /name="page"/, 'Apply starts at page one');
  assert.match(versionForm, /name="status" value="active"/);
  assert.match(versionForm, /name="q" value="owner@example.test"/);
});

test('users show signed-in scope and role filter, preserve All view and escape labels', () => {
  const opts = {
    session, rows: [], patterns: [{ pattern: '*@example.test', grants: ['creator'] }],
    list: { ...base, signedInOnly: true, facets: [facet('role', 'Roles', ['admin', '<img onerror=alert(1)>'], ['admin'])] },
  };
  const html = renderUsersList(opts);
  assert.match(html, /name="signedIn" value="1" checked/);
  assert.doesNotMatch(html, /Wildcard patterns/);
  assert.match(html, /&lt;img onerror=alert\(1\)&gt;/);
  assert.doesNotMatch(html, /<img onerror=|column-filter-botCount/);
  assert.match(html, /name="role" value="admin"/);
  const all = renderUsersList({ ...opts, list: { ...opts.list, signedInOnly: false } });
  assert.match(all, /href="\/portal\/admin\/users\?signedIn=0">Clear/);
  assert.match(all, /Wildcard patterns/);
  assert.match(all, /signedIn=0[^"]*role=admin[^"]*page=3/);
});

test('filter popover fits narrow viewport and Escape cancels searched checkbox drafts', () => {
  const target = (extra = {}) => ({
    listeners: {}, attributes: {}, hidden: false,
    addEventListener(name, fn) { this.listeners[name] = fn; },
    setAttribute(name, value) { this.attributes[name] = value; },
    focus() { this.focused = true; }, ...extra,
  });
  const button = target({ getAttribute: () => 'filter', getBoundingClientRect: () => ({ left: 350, bottom: 810 }) });
  const options = [target({ textContent: '1.0' }), target({ textContent: 'Unknown' })];
  const search = target({ value: '' }), cancel = target(), empty = target();
  let reset = 0;
  const dialog = target({
    style: {}, showModal() { this.open = true; },
    close() { this.open = false; this.listeners.close(); },
    getBoundingClientRect: () => ({ width: 320, height: 350, left: 58, right: 378, top: 482, bottom: 832 }),
    querySelector: selector => selector === 'form' ? { reset: () => { reset++; search.value = ''; } }
      : selector.includes('search') ? search : selector === '[data-filter-cancel]' ? cancel : empty,
    querySelectorAll: () => options,
  });
  runInNewContext(COLUMN_FILTER_SCRIPT.replace(/^<script>|<\/script>$/gi, ''), {
    document: { querySelectorAll: () => [button], getElementById: () => dialog },
    innerWidth: 390, innerHeight: 844, Math,
  });
  button.listeners.click();
  assert.equal(dialog.style.left, '58px');
  assert.equal(dialog.style.top, '482px');
  assert.equal(button.attributes['aria-expanded'], 'true');
  assert.equal(search.focused, true);
  search.value = 'unknown';
  search.listeners.input();
  assert.equal(options[0].hidden, true);
  assert.equal(options[1].hidden, false);
  let prevented = false;
  dialog.listeners.keydown({ key: 'Escape', preventDefault() { prevented = true; } });
  assert.equal(prevented, true);
  assert.equal(dialog.open, false);
  assert.equal(reset, 1);
  assert.equal(button.focused, true);
  assert.equal(options[0].hidden, false);
  assert.equal(button.attributes['aria-expanded'], 'false');
});
