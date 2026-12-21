// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { runInNewContext } from 'node:vm';
import { PRESENCE_PANEL_SCRIPT } from '../dist/portal/presence-panel.js';
import { build } from 'esbuild';
import { fileURLToPath } from 'node:url';

class Element {
  textContent = ''; hidden = false; disabled = false; checked = true;
  children = []; listeners = {};
  attributes = {};
  classList = new Set();
  setAttribute(name, value) { this.attributes[name] = value; }
  removeAttribute(name) { delete this.attributes[name]; }
  append(...children) { this.children.push(...children); }
  addEventListener(event, callback) { this.listeners[event] = callback; }
}
async function fixture(fetch, adminEnabled = true, script = PRESENCE_PANEL_SCRIPT, listOnly = false) {
  const elements = Object.fromEntries(['toggle','bell','save-status','disabled','events','history-status','more'].map(k => [k, new Element()]));
  elements.bell.classList.remove = elements.bell.classList.delete;
  const panel = {
    dataset: { botName: 'Test bot', preferenceUrl: '/preference', historyUrl: '/history', revision: 'r1', canEdit: 'true', adminEnabled: String(adminEnabled) },
    querySelector: selector => elements[selector.replace('[data-presence-', '').replaceAll(']', '')],
  };
  if (listOnly) { delete panel.dataset.historyUrl; delete elements.more; }
  elements.availabilityButton = new Element();
  elements.availabilityRevision = { value: 'r1' };
  const availability = new Element();
  availability.querySelector = selector => selector === 'button' ? elements.availabilityButton : elements.availabilityRevision;
  elements.availability = availability;
  elements.toggle.disabled = !adminEnabled;
  elements.toast = new Element();
  elements.timers = new Map();
  let timerId = 0;
  runInNewContext(script, {
    document: { querySelectorAll: () => [panel], querySelector: selector => selector === '[data-presence-toast]' ? elements.toast : listOnly ? null : availability, createElement: () => new Element() },
    setTimeout: (callback, delay) => { elements.timers.set(++timerId, { callback, delay }); return timerId; },
    clearTimeout: id => elements.timers.delete(id),
    fetch, Intl, Date, Set, Number, Error, JSON, encodeURIComponent,
  });
  await new Promise(resolve => setImmediate(resolve));
  return elements;
}
const response = (data, status = 200) => ({ ok: status < 400, status, json: async () => data });
const event = (id, state = 'online') => ({ id, state, confirmedAt: 1789261388214 });

test('production keepNames bundle formats dynamic history with shared browser-local formatter', async () => {
  const result = await build({
    entryPoints: [fileURLToPath(new URL('../dist/portal/presence-panel.js', import.meta.url))],
    bundle: true, platform: 'node', format: 'esm', target: 'node20', keepNames: true, write: false,
  });
  const bundled = await import('data:text/javascript;base64,' + Buffer.from(result.outputFiles[0].text).toString('base64'));
  const e = await fixture(async () => response({ events: [event('one')] }), false, bundled.PRESENCE_PANEL_SCRIPT);
  assert.equal(e.events.children.length, 1);
  const time = e.events.children[0].children[1];
  assert.match(time.textContent, /^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2} \(UTC[+-]\d{2}:\d{2}\)$/);
  assert.equal(time.dateTime, new Date(event('one').confirmedAt).toISOString());
  assert.equal(e['history-status'].textContent, '');
});

test('history loads while admin off; empty/loading/error/retry states are explicit', async () => {
  let finish;
  const e = await fixture(() => new Promise(resolve => { finish = resolve; }), false);
  assert.equal(e['history-status'].textContent, 'Loading…');
  assert.equal(e.toggle.disabled, true);
  finish(response({ message: 'Unavailable' }, 503));
  await new Promise(resolve => setImmediate(resolve));
  assert.match(e['history-status'].textContent, /Could not load history/);
  assert.equal(e.more.textContent, 'Retry');
  const retry = e.more.listeners.click();
  finish(response({ events: [] }));
  await retry;
  assert.equal(e['history-status'].textContent, 'No online/offline records yet.');
  assert.equal(e.more.hidden, true);
});

test('history pages deduplicate and reject repeated cursors without HTML insertion', async () => {
  let calls = 0;
  const e = await fixture(async () => response(++calls === 1
    ? { events: [event('<img src=x onerror=alert(1)>')], cursor: 'next' }
    : calls === 2 ? { events: [event('<img src=x onerror=alert(1)>'), event('2', 'offline')], cursor: 'last' }
    : { events: [], cursor: 'last' }));
  assert.equal(e.events.children.length, 1);
  assert.equal(e.events.children[0].children[0].textContent, 'Online');
  assert.match(e.events.children[0].children[1].textContent, /UTC/);
  await e.more.listeners.click();
  assert.equal(e.events.children.length, 2);
  await e.more.listeners.click();
  assert.match(e['history-status'].textContent, /History changed/);
  assert.equal(e.events.children.length, 2);
});

test('toggle autosaves with revision and disables during pending save', async () => {
  let finish, payload;
  const e = await fixture(async (url, options) => {
    if (url.startsWith('/history')) return response({ events: [] });
    payload = JSON.parse(options.body);
    return new Promise(resolve => { finish = resolve; });
  });
  e.toggle.checked = false;
  const save = e.toggle.listeners.change();
  assert.equal(e.toggle.disabled, true);
  assert.deepEqual(payload, { enabled: false, revision: 'r1' });
  assert.equal(e.availabilityButton.disabled, true);
  let prevented = false;
  e.availability.listeners.submit({ preventDefault: () => { prevented = true; } });
  assert.equal(prevented, true);
  finish(response({ enabled: false, adminEnabled: true, revision: 'r2' }));
  await save;
  assert.equal(e.toggle.checked, false);
  assert.equal(e.toggle.disabled, false);
  assert.equal(e['save-status'].textContent, '');
  assert.equal(e.toast.textContent, 'Test bot · Notifications off.');
  assert.equal(e.toast.attributes['data-visible'], 'true');
  assert.match(e.bell.title, /off. Click to turn on/);
  assert.equal(e.bell.classList.has('presence-animate'), true);
  assert.equal(e.availabilityRevision.value, 'r2');
  assert.equal(e.availabilityButton.disabled, false);
});

test('list bell skips history and keeps saved state while saving; repeated clicks do not duplicate requests', async () => {
  let finish, calls = 0;
  const e = await fixture((url, options) => {
    calls++;
    assert.equal(url, '/preference');
    assert.deepEqual(JSON.parse(options.body), { enabled: false, revision: 'r1' });
    return new Promise(resolve => { finish = resolve; });
  }, true, PRESENCE_PANEL_SCRIPT, true);
  assert.equal(calls, 0);
  e.toggle.checked = false;
  const save = e.toggle.listeners.change();
  assert.equal(e.toggle.checked, true);
  assert.equal(e.bell.attributes['aria-busy'], 'true');
  await e.toggle.listeners.change();
  assert.equal(calls, 1);
  finish(response({ enabled: false, adminEnabled: true, revision: 'r2' }));
  await save;
  assert.equal(e.toggle.checked, false);
  assert.equal(e.bell.attributes['aria-busy'], undefined);
});

test('failed save reads authoritative preference and admin off disables retained checked value', async () => {
  const e = await fixture(async (url, options) => url.startsWith('/history') ? response({ events: [] })
    : options?.method === 'POST' ? response({ message: 'Disabled by administrator.' }, 403)
    : response({ enabled: true, adminEnabled: false, revision: 'r3' }));
  e.toggle.checked = false;
  await e.toggle.listeners.change();
  assert.equal(e.toggle.checked, true);
  assert.equal(e.toggle.disabled, true);
  assert.equal(e.disabled.hidden, false);
  assert.equal(e['save-status'].textContent, 'Disabled by administrator.');
  assert.equal(e.toast.attributes['data-kind'], 'error');
  const timer = [...e.timers.values()][0];
  assert.equal(timer.delay, 8000);
  timer.callback();
  assert.equal(e.toast.attributes['data-visible'], 'false');
  assert.equal(e['save-status'].textContent, 'Disabled by administrator.', 'errors remain available after the toast fades');
});

test('success toast replaces its timer on another save and fades without adding row text', async () => {
  let revision = 1;
  const e = await fixture(async (_url, options) => response({
    enabled: JSON.parse(options.body).enabled, adminEnabled: true, revision: `r${++revision}`,
  }), true, PRESENCE_PANEL_SCRIPT, true);
  e.toggle.checked = false;
  await e.toggle.listeners.change();
  assert.equal(e.toast.textContent, 'Test bot · Notifications off.');
  const firstTimer = [...e.timers.keys()][0];
  e.toggle.checked = true;
  await e.toggle.listeners.change();
  assert.equal(e.timers.has(firstTimer), false);
  assert.equal(e.timers.size, 1);
  assert.equal(e.toast.textContent, 'Test bot · Notifications on.');
  const timer = [...e.timers.values()][0];
  assert.equal(timer.delay, 3200);
  timer.callback();
  assert.equal(e.toast.attributes['data-visible'], 'false');
  assert.equal(e['save-status'].textContent, '');
});

test('unknown save outcome fails closed and asks reload instead of pretending saved', async () => {
  const e = await fixture(async url => {
    if (url.startsWith('/history')) return response({ events: [] });
    throw new Error('Network interrupted');
  });
  e.toggle.checked = false;
  await e.toggle.listeners.change();
  assert.equal(e.toggle.checked, true);
  assert.equal(e.toggle.disabled, true);
  assert.equal(e['save-status'].textContent, 'Could not confirm settings. Reload this page.');
  assert.equal(e.availabilityButton.disabled, true);
});
