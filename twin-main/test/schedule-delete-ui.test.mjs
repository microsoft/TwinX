// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { createSchedulesView } from '../dist/web/static/schedules-view.js';
import express from 'express';
import { openDb, migrate } from '../dist/db.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { SchedulesRepo } from '../dist/schedule/repo.js';
import { registerWebRoutes } from '../dist/web/server.js';

const staticDir = join(import.meta.dirname, '..', 'dist', 'web', 'static');

function createSchedulesHarness(t, deps) {
  class FakeNode {
    constructor() {
      this.parentElement = null;
      this.childNodes = [];
    }
    get isConnected() { return true; }
  }
  class FakeText extends FakeNode {
    constructor(text) {
      super();
      this.textContent = String(text);
    }
  }
  class FakeElement extends FakeNode {
    constructor(tagName) {
      super();
      this.tagName = tagName.toUpperCase();
      this.className = '';
      this.attributes = new Map();
      this.listeners = new Map();
      this.style = {};
      this.disabled = false;
      this.checked = false;
      this._value = '';
    }
    set innerHTML(val) {
      if (val === '') this.childNodes = [];
    }
    get textContent() {
      return this.childNodes.map((n) => n.textContent).join('');
    }
    set textContent(val) {
      this.childNodes = val === '' ? [] : [new FakeText(val)];
    }
    get value() {
      if (this.tagName === 'SELECT' && !this._value) {
        const selected = this.querySelectorAll('option').find((o) => o.attributes.has('selected'))
          || this.querySelectorAll('option')[0];
        return selected ? selected.value : '';
      }
      if (this.tagName === 'TEXTAREA' && !this._value) return this.textContent;
      return this._value;
    }
    set value(v) { this._value = String(v); }
    setAttribute(name, value) {
      this.attributes.set(name, String(value));
      if (name === 'value') this._value = String(value);
      if (name === 'checked') this.checked = true;
      if (name === 'disabled') this.disabled = true;
    }
    getAttribute(name) { return this.attributes.get(name) ?? null; }
    addEventListener(type, fn) {
      const list = this.listeners.get(type) || [];
      list.push(fn);
      this.listeners.set(type, list);
    }
    async click() {
      if (this.disabled) return;
      for (const fn of this.listeners.get('click') || []) {
        await fn({ target: this, preventDefault() {}, stopPropagation() {} });
      }
    }
    appendChild(child) {
      child.parentElement = this;
      this.childNodes.push(child);
      return child;
    }
    replaceChildren(...nodes) {
      this.childNodes = [];
      for (const n of nodes) this.appendChild(n instanceof FakeNode ? n : new FakeText(n));
    }
    matches(selector) {
      return selector.split(',').map((s) => s.trim()).some((part) => {
        if (part.startsWith('.')) return this.className.split(/\s+/).includes(part.slice(1));
        const attrMatch = /^\[([^=\]]+)=([^\]]+)\]$/.exec(part);
        if (attrMatch) return this.getAttribute(attrMatch[1]) === attrMatch[2].replace(/^['"]|['"]$/g, '');
        return this.tagName === part.toUpperCase();
      });
    }
    querySelectorAll(selector) {
      const out = [];
      const walk = (node) => {
        for (const c of node.childNodes) {
          if (c instanceof FakeElement) {
            if (c.matches(selector)) out.push(c);
            walk(c);
          }
        }
      };
      walk(this);
      return out;
    }
    querySelector(selector) { return this.querySelectorAll(selector)[0] || null; }
  }

  const main = new FakeElement('main');
  const win = { location: { hash: '#/schedules' } };
  const doc = {
    createElement: (tag) => new FakeElement(tag),
    createTextNode: (text) => new FakeText(text),
  };
  const makeField = (_label, control) => {
    const wrap = doc.createElement('div');
    wrap.className = 'field';
    wrap.appendChild(control);
    return wrap;
  };
  for (const [key, value] of Object.entries({ Node: FakeNode, document: doc, window: win })) {
    const previous = Object.getOwnPropertyDescriptor(globalThis, key);
    Object.defineProperty(globalThis, key, { value, configurable: true });
    t.after(() => {
      if (previous) Object.defineProperty(globalThis, key, previous);
      else delete globalThis[key];
    });
  }
  const view = createSchedulesView({
    main,
    field: makeField,
    channelScopeIdOf: (id) => (typeof id === 'string' && id.includes(';messageid=') ? id.split(';messageid=')[0] : null),
    ...deps,
  });
  return { main, window: win, ...view };
}

const sampleSchedule = {
  id: 'sched-1',
  displayName: 'Morning digest',
  conversationId: 'conv-1',
  agentId: 'agent.default',
  cron: '0 9 * * 1-5',
  prompt: 'Summarize today',
  script: '',
  scriptShell: 'pwsh',
  scriptCwd: '',
  scriptTimeoutMs: 30000,
  skipIfEmpty: 1,
  skipIfFailed: 1,
  coalesceLatest: 0,
  enabled: 1,
  postMode: 'default',
  toolAuthorizationVersion: 'v1',
};

test('timeline groups frequent schedules and opens a single day from the week', async t => {
  const view = createSchedulesHarness(t, {
    get: async path => path === '/api/twin/schedules' ? [
      { ...sampleSchedule, cron: '0 9 * * *' },
      { ...sampleSchedule, id: 'frequent', cron: '*/15 * * * *' },
    ] : [],
    confirmDialog: async () => false,
  });
  await view.renderSchedulesList();
  await view.main.querySelectorAll('button').find(btn => btn.textContent.endsWith('Timeline')).click();
  assert.equal(view.main.querySelectorAll('.sched-day-col').length, 7);
  assert.equal(view.main.querySelectorAll('.sched-cal-card').length, 7);
  assert.equal(view.main.querySelectorAll('.sched-frequent-pill').length, 1);
  await view.main.querySelector('.sched-day-col-head-btn').click();
  assert.equal(view.main.querySelectorAll('.sched-hour-row').length, 24);
  assert.equal(view.main.querySelector('.sched-hour-chip').getAttribute('href'), '#/schedules/sched-1');
});

test('schedules list row Delete confirms name/ID, guards in-flight clicks, and refreshes', async t => {
  const confirms = [];
  const deletes = [];
  const posts = [];
  const patches = [];
  const toasts = [];
  let navigations = 0;
  let confirmResult = false;
  let releaseDelete;
  let deleteStarted;

  const view = createSchedulesHarness(t, {
    get: async (path) => {
      if (path === '/api/twin/schedules') {
        return [sampleSchedule, { ...sampleSchedule, id: 'sched-2', displayName: '', enabled: 0 }];
      }
      return [];
    },
    post: async (path) => { posts.push(path); return { status: 'fired' }; },
    patch: async (path, body) => { patches.push([path, body]); return {}; },
    del: async (path) => {
      deletes.push(path);
      if (releaseDelete) {
        deleteStarted();
        await releaseDelete;
      }
      return { ok: true };
    },
    navigate: () => { navigations++; },
    registerUnsavedForm: () => {},
    showToast: (msg, opts) => { toasts.push({ msg, opts: opts ? { ...opts } : undefined }); },
    confirmDialog: async (message, options) => {
      confirms.push({ message, options: options ? { ...options } : undefined });
      return confirmResult;
    },
  });

  await view.renderSchedulesList();
  const rows = view.main.querySelectorAll('tbody')[0].querySelectorAll('tr');
  assert.equal(rows.length, 2);

  const firstButtons = rows[0].querySelector('.col-actions').querySelectorAll('button');
  assert.deepEqual(firstButtons.map((b) => b.textContent), ['Test now', 'Disable', 'Delete']);
  const [testBtn, toggleBtn, deleteBtn] = firstButtons;
  assert.equal(deleteBtn.className, 'danger');

  // Cancel leaves schedule untouched
  await deleteBtn.click();
  assert.equal(confirms.length, 1);
  assert.equal(confirms[0].message, 'Delete schedule "Morning digest" (sched-1)?');
  assert.deepEqual(confirms[0].options, { title: 'Delete schedule?', confirmLabel: 'Delete', danger: true });
  assert.equal(deletes.length, 0);
  assert.equal(navigations, 0);
  assert.equal(deleteBtn.disabled, false);

  // Confirm disables all row buttons while in flight and blocks concurrent clicks
  confirmResult = true;
  let finishDelete;
  releaseDelete = new Promise((resolve) => { finishDelete = resolve; });
  const entered = new Promise((resolve) => { deleteStarted = resolve; });

  const inFlight = deleteBtn.click();
  await entered;
  assert.equal(testBtn.disabled, true);
  assert.equal(toggleBtn.disabled, true);
  assert.equal(deleteBtn.disabled, true);
  await deleteBtn.click();
  await testBtn.click();
  await toggleBtn.click();
  assert.equal(deletes.length, 1);
  assert.equal(posts.length, 0);
  assert.equal(patches.length, 0);

  finishDelete();
  await inFlight;
  assert.deepEqual(deletes, ['/api/twin/schedules/sched-1']);
  assert.equal(navigations, 1);
  assert.equal(toasts.at(-1).msg, 'Schedule deleted');
  assert.equal(toasts.at(-1).opts, undefined);

  // Unnamed schedule falls back to showing ID cleanly
  releaseDelete = null;
  const secondDeleteBtn = rows[1].querySelector('.col-actions').querySelectorAll('button')[2];
  await secondDeleteBtn.click();
  assert.equal(confirms.at(-1).message, 'Delete schedule sched-2?');
  assert.equal(deletes.at(-1), '/api/twin/schedules/sched-2');
});

test('schedules list row Delete shows error toast on failure and refreshes on concurrent 404', async t => {
  const toasts = [];
  let navigations = 0;
  let nextError = Object.assign(new Error('OWNER_CONSOLE_ONLY'), { status: 403, code: 'OWNER_CONSOLE_ONLY' });

  const view = createSchedulesHarness(t, {
    get: async () => [sampleSchedule],
    post: async () => ({}),
    patch: async () => ({}),
    del: async () => { throw nextError; },
    navigate: () => { navigations++; },
    registerUnsavedForm: () => {},
    showToast: (msg, opts) => { toasts.push({ msg, opts: opts ? { ...opts } : undefined }); },
    confirmDialog: async () => true,
  });

  await view.renderSchedulesList();
  const [testBtn, toggleBtn, deleteBtn] = view.main.querySelector('tbody').querySelector('.col-actions').querySelectorAll('button');

  // Non-404 failure: error toast, buttons re-enabled, no navigation
  await deleteBtn.click();
  assert.deepEqual(toasts.at(-1), { msg: 'OWNER_CONSOLE_ONLY', opts: { error: true } });
  assert.equal(navigations, 0);
  assert.equal(testBtn.disabled, false);
  assert.equal(toggleBtn.disabled, false);
  assert.equal(deleteBtn.disabled, false);

  // Concurrent 404 failure: error toast + list refresh
  nextError = Object.assign(new Error('NOT_FOUND'), { status: 404, code: 'NOT_FOUND' });
  await deleteBtn.click();
  assert.deepEqual(toasts.at(-1), { msg: 'NOT_FOUND', opts: { error: true } });
  assert.equal(navigations, 1);
});

test('schedule detail page retains Delete with shared confirmation, error toast, and 404 redirect', async t => {
  const confirms = [];
  const deletes = [];
  const toasts = [];
  let confirmResult = false;
  let deleteError = null;
  let dirtyCheck = null;

  const view = createSchedulesHarness(t, {
    get: async (path) => {
      if (path === '/api/twin/schedules') return [sampleSchedule];
      if (path === '/api/twin/conversations') return [{ id: 'conv-1', kind: 'personal', displayName: 'Self' }];
      if (path === '/api/twin/agents/main') return [{ slug: 'default', displayName: 'Default' }];
      return [];
    },
    post: async () => ({}),
    patch: async () => ({}),
    del: async (path) => {
      deletes.push(path);
      if (deleteError) throw deleteError;
      return { ok: true };
    },
    navigate: () => {},
    registerUnsavedForm: (_el, isDirty) => { dirtyCheck = isDirty; },
    showToast: (msg, opts) => { toasts.push({ msg, opts: opts ? { ...opts } : undefined }); },
    confirmDialog: async (message, options) => {
      confirms.push({ message, options: options ? { ...options } : undefined });
      return confirmResult;
    },
  });

  view.window.location.hash = '#/schedules/sched-1';
  await view.renderScheduleDetail('sched-1');
  await new Promise((r) => setTimeout(r, 0));

  const deleteBtn = view.main.querySelector('.form-actions').querySelectorAll('button').find((b) => b.textContent === 'Delete');
  assert.ok(deleteBtn, 'detail page must retain Delete button');
  assert.equal(deleteBtn.className, 'danger');

  // Cancel does not delete or navigate
  await deleteBtn.click();
  assert.equal(confirms.length, 1);
  assert.equal(confirms[0].message, 'Delete schedule "Morning digest" (sched-1)?');
  assert.deepEqual(confirms[0].options, { title: 'Delete schedule?', confirmLabel: 'Delete', danger: true });
  assert.equal(deletes.length, 0);
  assert.equal(view.window.location.hash, '#/schedules/sched-1');

  // Confirm deletes, clears dirty state, shows toast, and navigates back to list
  confirmResult = true;
  await deleteBtn.click();
  assert.deepEqual(deletes, ['/api/twin/schedules/sched-1']);
  assert.equal(dirtyCheck(), false);
  assert.equal(toasts.at(-1).msg, 'Schedule deleted');
  assert.equal(view.window.location.hash, '#/schedules');

  // 404 on detail delete shows error toast and redirects back to list
  view.window.location.hash = '#/schedules/sched-1';
  await view.renderScheduleDetail('sched-1');
  await new Promise((r) => setTimeout(r, 0));
  deleteError = Object.assign(new Error('NOT_FOUND'), { status: 404, code: 'NOT_FOUND' });
  const detailDeleteAgain = view.main.querySelector('.form-actions').querySelectorAll('button').find((b) => b.textContent === 'Delete');
  await detailDeleteAgain.click();
  assert.deepEqual(toasts.at(-1), { msg: 'NOT_FOUND', opts: { error: true } });
  assert.equal(view.window.location.hash, '#/schedules');
});

test('schedules-table CSS allocates room for 3 row action buttons on desktop and narrow screens', () => {
  const css = readFileSync(join(staticDir, 'styles-pages.css'), 'utf8');
  const desktopActions = css.match(/\.schedules-table \.col-actions\s*\{\s*width:\s*(\d+)%;\s*\}/);
  assert.ok(desktopActions, 'expected desktop .schedules-table .col-actions width');
  assert.ok(Number(desktopActions[1]) >= 20, `expected >= 20% width for 3 actions, got ${desktopActions[1]}%`);
  assert.match(css, /@media \(max-width: 768px\)[\s\S]*?\.schedules-table \.col-actions\s*\{\s*width:\s*26%;\s*\}[\s\S]*?\.schedules-table td\.col-actions\s*\{\s*white-space:\s*normal;/);
});

test('DELETE /api/twin/schedules/:id enforces owner console access and deletes existing schedules', async (t) => {
  async function startApp(remoteAddress) {
    const db = openDb(':memory:');
    migrate(db);
    const conversations = new ConversationsRepo(db);
    const schedules = new SchedulesRepo(db);
    const app = express();
    app.use(express.json());
    if (remoteAddress) {
      app.use((req, _res, next) => {
        Object.defineProperty(req.socket, 'remoteAddress', { value: remoteAddress, configurable: true });
        next();
      });
    }
    registerWebRoutes(app, { log: () => {}, conversations, schedules, ownerAadId: '11111111-1111-4111-8111-111111111111' });
    const server = await new Promise((resolve) => {
      const s = app.listen(0, '127.0.0.1', () => resolve(s));
    });
    return {
      db,
      schedules,
      base: `http://127.0.0.1:${server.address().port}`,
      close() {
        server.closeAllConnections();
        server.close();
        db.close();
      },
    };
  }

  const remote = await startApp('192.0.2.10');
  const local = await startApp();
  t.after(() => { remote.close(); local.close(); });

  const remoteRow = remote.schedules.insert({
    conversationId: 'conv-remote',
    cron: '0 9 * * 1-5',
    prompt: 'Do not delete',
    enabled: false,
  });
  const denied = await fetch(`${remote.base}/api/twin/schedules/${remoteRow.id}`, { method: 'DELETE' });
  assert.equal(denied.status, 403);
  assert.equal((await denied.json()).error, 'OWNER_CONSOLE_ONLY');
  assert.ok(remote.schedules.get(remoteRow.id), 'non-owner console request must not delete schedule');

  const localRow = local.schedules.insert({
    conversationId: 'conv-local',
    cron: '0 9 * * 1-5',
    prompt: 'Delete me',
    enabled: false,
  });
  const ok = await fetch(`${local.base}/api/twin/schedules/${localRow.id}`, { method: 'DELETE' });
  assert.equal(ok.status, 200);
  assert.deepEqual(await ok.json(), { ok: true });
  assert.equal(local.schedules.get(localRow.id), null);

  const missing = await fetch(`${local.base}/api/twin/schedules/${localRow.id}`, { method: 'DELETE' });
  assert.equal(missing.status, 404);
  assert.equal((await missing.json()).error, 'NOT_FOUND');
});
