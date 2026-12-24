// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { test } from 'node:test';
import {
  ESSENTIAL_SETTINGS,
  SETTINGS_ENTRIES,
  SETTINGS_GROUPS,
  matchesSetting,
  mountSettingsNavigation,
  settingsHash,
} from '../src/web/static/settings-navigation.js';

const staticDir = join(import.meta.dirname, '..', 'src', 'web', 'static');

class FakeClassList {
  constructor(owner) { this.owner = owner; this.set = new Set(); }
  add(...names) { names.forEach(n => this.set.add(n)); }
  remove(...names) { names.forEach(n => this.set.delete(n)); }
  contains(name) { return this.set.has(name); }
  toggle(name, force) {
    if (force === undefined) return this.set.has(name) ? (this.set.delete(name), false) : (this.set.add(name), true);
    if (force) this.set.add(name); else this.set.delete(name);
    return force;
  }
}

class FakeElement {
  constructor(tag) {
    this.tagName = tag.toUpperCase();
    this.attrs = {};
    this.dataset = {};
    this.style = { setProperty() {} };
    this.childNodes = [];
    this.parentElement = null;
    this.classList = new FakeClassList(this);
    this.hidden = false;
    this.open = false;
    this.value = '';
    this.listeners = new Map();
    this.focused = false;
    this.scrolled = false;
  }
  get isConnected() { return true; }
  get id() { return this.attrs.id || ''; }
  set id(v) { this.attrs.id = v; }
  get className() { return [...this.classList.set].join(' '); }
  set className(v) { this.classList.set = new Set(String(v).split(/\s+/).filter(Boolean)); this.attrs.class = String(v); }
  get textContent() {
    if (this._text !== undefined && this.childNodes.length === 0) return this._text;
    return this.childNodes.map(c => typeof c === 'string' ? c : c.textContent).join('');
  }
  set textContent(v) { this.childNodes = []; this._text = String(v); }
  set innerHTML(v) { this.childNodes = []; this._text = String(v); }
  setAttribute(k, v) {
    const val = String(v);
    this.attrs[k] = val;
    if (k === 'class') this.classList.set = new Set(val.split(/\s+/).filter(Boolean));
    else if (k.startsWith('data-')) {
      const prop = k.slice(5).replace(/-([a-z])/g, (_, c) => c.toUpperCase());
      this.dataset[prop] = val;
    } else if (k === 'hidden') this.hidden = true;
  }
  getAttribute(k) { return Object.hasOwn(this.attrs, k) ? this.attrs[k] : null; }
  removeAttribute(k) { delete this.attrs[k]; if (k === 'hidden') this.hidden = false; }
  appendChild(child) {
    if (typeof child === 'string') { this.childNodes.push(child); return child; }
    if (child.parentElement) child.remove();
    child.parentElement = this;
    this.childNodes.push(child);
    return child;
  }
  append(...items) { items.forEach(item => { if (item != null && item !== false) this.appendChild(item); }); }
  replaceChildren(...items) {
    for (const c of this.childNodes) if (typeof c !== 'string') c.parentElement = null;
    this.childNodes = [];
    this._text = undefined;
    this.append(...items);
  }
  prepend(...items) {
    const normalized = items.filter(item => item != null && item !== false);
    for (const item of normalized) {
      if (typeof item !== 'string') {
        if (item.parentElement) item.remove();
        item.parentElement = this;
      }
    }
    this.childNodes.unshift(...normalized);
  }
  remove() {
    if (!this.parentElement) return;
    const idx = this.parentElement.childNodes.indexOf(this);
    if (idx >= 0) this.parentElement.childNodes.splice(idx, 1);
    this.parentElement = null;
  }
  addEventListener(type, fn) { (this.listeners.get(type) ?? this.listeners.set(type, []).get(type)).push(fn); }
  removeEventListener(type, fn) {
    const arr = this.listeners.get(type);
    if (arr) this.listeners.set(type, arr.filter(x => x !== fn));
  }
  focus() { this.focused = true; }
  scrollIntoView() { this.scrolled = true; }
  getBoundingClientRect() { return { height: 40 }; }
  closest() { return null; }
  matches(sel) {
    return sel.split(',').map(s => s.trim()).some(part => {
      const attrEq = /^\[([^=\]]+)="([^"]*)"\]$/.exec(part);
      if (attrEq) return this.getAttribute(attrEq[1]) === attrEq[2];
      const attrHas = /^\[([^=\]]+)\]$/.exec(part);
      if (attrHas) return Object.hasOwn(this.attrs, attrHas[1]);
      if (part.startsWith('.')) return this.classList.contains(part.slice(1));
      return this.tagName === part.toUpperCase();
    });
  }
  querySelectorAll(sel) {
    const out = [];
    const walk = node => {
      for (const child of node.childNodes) {
        if (typeof child === 'string') continue;
        if (child.matches(sel)) out.push(child);
        walk(child);
      }
    };
    walk(this);
    return out;
  }
  querySelector(sel) { return this.querySelectorAll(sel)[0] || null; }
}

test('ESSENTIAL_SETTINGS, aliases, and combined search cover consolidated conversation-tools cleanly', () => {
  const essentialKeys = ESSENTIAL_SETTINGS.map(([k]) => k);
  assert.deepEqual(essentialKeys, ['model', 'agent-mode', 'message-checks', 'bot', 'updates']);
  for (const key of essentialKeys) {
    assert.ok(Object.hasOwn(SETTINGS_ENTRIES, key), `Essential setting '${key}' must exist in SETTINGS_ENTRIES`);
  }
  assert.equal(Object.hasOwn(SETTINGS_ENTRIES, 'conversation-tools'), false, 'conversation-tools stub card removed');
  assert.equal(settingsHash({ setting: 'conversation-tools' }), '#/settings?setting=workiq');
  assert.equal(settingsHash({ setting: 'main-tracker' }), '#/settings?setting=trackers');
  assert.equal(matchesSetting(SETTINGS_ENTRIES.workiq, 'MCP 频道'), true);
  assert.equal(matchesSetting(SETTINGS_ENTRIES.workiq, 'conversation tools'), true);

  const css = readFileSync(join(staticDir, 'styles-pages.css'), 'utf8');
  assert.match(css, /\.settings-page\.settings-organized \.settings-more:not\(\[open\]\) > \.settings-directory\s*\{\s*display:\s*none;\s*\}/);
});

test('mountSettingsNavigation renders Essential settings, collapsed More settings with dynamic count, and alias redirect', () => {
  const prevDoc = globalThis.document;
  const prevWin = globalThis.window;
  const prevMut = globalThis.MutationObserver;
  const prevRes = globalThis.ResizeObserver;
  const prevElem = globalThis.Element;
  const prevNode = globalThis.Node;
  const prevDomParser = globalThis.DOMParser;
  globalThis.Node = FakeElement;
  globalThis.Element = FakeElement;
  globalThis.DOMParser = class {
    parseFromString() { return { documentElement: new FakeElement('svg') }; }
  };
  globalThis.document = {
    createElement: tag => new FakeElement(tag),
    createElementNS: (_ns, tag) => new FakeElement(tag),
    createTextNode: text => String(text),
    importNode: node => node,
    body: new FakeElement('body'),
  };
  globalThis.window = { matchMedia: () => ({ matches: false }) };
  globalThis.MutationObserver = class { observe() {} disconnect() {} };
  globalThis.ResizeObserver = class { observe() {} disconnect() {} };
  try {
    const page = new FakeElement('div');
    const allKeys = SETTINGS_GROUPS.flatMap(g => g.blocks.flatMap(([, keys]) => keys));
    for (const key of allKeys) {
      const card = new FakeElement('details');
      card.setAttribute('data-setting', key);
      const summary = new FakeElement('summary');
      const title = new FakeElement('span');
      title.setAttribute('class', 'settings-title');
      summary.appendChild(title);
      card.appendChild(summary);
      page.appendChild(card);
    }

    const location = { hash: '#/settings' };
    const history = { replaceState(_s, _t, url) { location.hash = url; } };
    const nav = mountSettingsNavigation(page, location, history);

    const taskLinks = page.querySelectorAll('.settings-task');
    assert.equal(taskLinks.length, ESSENTIAL_SETTINGS.length);

    const moreDetails = page.querySelector('.settings-more');
    assert.ok(moreDetails, 'expected collapsed More settings disclosure');
    assert.equal(moreDetails.open, false);
    const moreCount = page.querySelector('.settings-more-count');
    assert.equal(moreCount.textContent, String(allKeys.length - ESSENTIAL_SETTINGS.length));

    const directoryHrefs = page.querySelector('.settings-directory').querySelectorAll('a').map(a => a.getAttribute('href'));
    for (const [essentialKey] of ESSENTIAL_SETTINGS) {
      assert.equal(
        directoryHrefs.includes(settingsHash({ setting: essentialKey })),
        false,
        `Essential setting '${essentialKey}' must not duplicate inside More settings directory`,
      );
    }

    // Legacy ?setting=conversation-tools deep link redirects to workiq card and opens it.
    location.hash = '#/settings?setting=conversation-tools';
    nav.applyLocation(true);
    const workiqCard = page.querySelectorAll('[data-setting]').find(c => c.dataset.setting === 'workiq');
    assert.equal(workiqCard.classList.contains('is-target'), true);
    assert.equal(workiqCard.open, true);

    nav.dispose();
  } finally {
    globalThis.document = prevDoc;
    globalThis.window = prevWin;
    globalThis.MutationObserver = prevMut;
    globalThis.ResizeObserver = prevRes;
    globalThis.Element = prevElem;
    globalThis.Node = prevNode;
    globalThis.DOMParser = prevDomParser;
  }
});
