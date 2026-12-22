// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { runInNewContext } from 'node:vm';

import { renderPortalNetwork } from '../dist/portal/network-page.js';

const session = { oid: '00000000-0000-4000-8000-000000000001', upn: 'owner@example.com', name: 'Owner Example', exp: Date.now() + 60_000 };

function createMockDom(html) {
  const dataJson = html.match(/<script id="network-data" type="application\/json">(.*?)<\/script>/s)[1];
  const script = html.match(/<script>\s*(\(function\(\)\{[\s\S]*?\}\)\(\);)\s*<\/script>/)[1];
  const elements = new Map();
  const makeEl = (id, extra = {}) => {
    const attrs = new Map();
    const listeners = new Map();
    const el = {
      id,
      innerHTML: '',
      textContent: '',
      value: '',
      checked: false,
      hidden: false,
      dataset: {},
      style: {},
      classList: { toggle() {}, add() {}, remove() {} },
      setAttribute(k, v) { attrs.set(k, String(v)); },
      getAttribute(k) { return attrs.get(k) ?? ''; },
      addEventListener(type, fn) {
        if (!listeners.has(type)) listeners.set(type, []);
        listeners.get(type).push(fn);
      },
      dispatch(type, ev) {
        for (const fn of listeners.get(type) ?? []) fn(ev);
      },
      getBoundingClientRect() { return { left: 0, top: 0, width: 1200, height: 500 }; },
      append() {},
      appendChild() {},
      replaceChildren() {},
      querySelector(sel) { return sel === '[data-card-editor]' ? null : makeEl('sub'); },
      querySelectorAll() { return []; },
      focus() {},
      ...extra,
    };
    if (id) elements.set(id, el);
    return el;
  };
  const layoutBtns = [
    makeEl('', { dataset: { graphLayout: 'constellation' } }),
    makeEl('', { dataset: { graphLayout: 'columns' } }),
  ];
  const canvasBtns = [
    makeEl('', { dataset: { canvasTheme: 'midnight' } }),
    makeEl('', { dataset: { canvasTheme: 'studio' } }),
  ];
  const viewBtns = [
    makeEl('', { dataset: { view: 'directory' } }),
    makeEl('', { dataset: { view: 'topology' } }),
  ];
  const storage = new Map();
  const wrap = makeEl('network-graph-wrap', { dataset: { canvas: 'midnight', layout: 'constellation' } });
  makeEl('network-data', { textContent: dataJson });

  const document = {
    getElementById(id) { return elements.get(id) ?? makeEl(id); },
    querySelectorAll(sel) {
      if (sel === '[data-graph-layout]') return layoutBtns;
      if (sel === '[data-canvas-theme]') return canvasBtns;
      if (sel === '.network-view-switch button') return viewBtns;
      return [];
    },
    createElement: () => makeEl(''),
  };
  const windowObj = {
    addEventListener() {},
    localStorage: {
      getItem: k => storage.get(k) ?? null,
      setItem: (k, v) => storage.set(k, String(v)),
    },
  };
  runInNewContext(script, {
    document,
    window: windowObj,
    matchMedia: () => ({ matches: false }),
    CSS: { escape: s => s },
    Set, Map, Math, JSON, Date, Array, Object, String, Number, Boolean,
  });
  return { elements, wrap, layoutBtns, canvasBtns, storage };
}

function assertNoBoxOverlap(graphHtml, expectedCount, label) {
  const pattern = /<g class="network-node (?:bot[^"]*|chat[^"]*)"[^>]*data-id="([^"]+)"[^>]*transform="translate\(([-\d.]+),([-\d.]+)\)"><rect x="([-\d.]+)" y="([-\d.]+)" width="([\d.]+)" height="([\d.]+)"/g;
  const boxes = [...graphHtml.matchAll(pattern)].map(m => {
    const left = Number(m[2]) + Number(m[4]);
    const top = Number(m[3]) + Number(m[5]);
    return { id: m[1], left, top, right: left + Number(m[6]), bottom: top + Number(m[7]) };
  });
  assert.equal(boxes.length, expectedCount, `${label}: expected ${expectedCount} boxes`);
  for (let i = 0; i < boxes.length; i++) {
    for (let j = i + 1; j < boxes.length; j++) {
      const a = boxes[i], b = boxes[j];
      assert.ok(
        a.right <= b.left || b.right <= a.left || a.bottom <= b.top || b.bottom <= a.top,
        `${label}: ${a.id} overlaps ${b.id}`,
      );
    }
  }
}

test('Constellation and Columns layouts both avoid overlapping bounds across 1, 34, and 80 bots', () => {
  const scopes = [0, 1, 2].map(i => ({
    scopeId: `scope-${i}`,
    displayName: `Channel ${i} with a very long Teams name`,
    kind: 'channel',
    sourceBotId: 'bot-0',
    current: true,
    reportedAt: '2026-10-11T05:00:00.000Z',
  }));
  for (const count of [1, 34, 80]) {
    const bots = Array.from({ length: count }, (_, i) => ({
      botId: `bot-${i}`,
      displayName: `Bot ${i}`,
      owned: i < Math.min(13, count),
      managedHere: i === 0,
      connection: ['online', 'offline', 'unknown'][i % 3],
      scopeIds: [scopes[i % scopes.length].scopeId],
    }));
    const html = renderPortalNetwork({
      session,
      role: 'creator',
      isAdmin: false,
      view: { ownedBots: [{ botAppId: 'bot-0' }], bots, scopes, warnings: [] },
    });
    const dom = createMockDom(html);
    assert.equal(dom.wrap.dataset.layout, 'constellation');
    assertNoBoxOverlap(dom.elements.get('network-graph').innerHTML, count + scopes.length, `constellation(${count})`);

    dom.layoutBtns[1].onclick();
    assert.equal(dom.wrap.dataset.layout, 'columns');
    assert.equal(dom.storage.get('twin.network.layout'), 'columns');
    assertNoBoxOverlap(dom.elements.get('network-graph').innerHTML, count + scopes.length, `columns(${count})`);
  }
});

test('Constellation supports canvas theme toggle, Online only filter, and two-hop owned-bot highlight', () => {
  const scopes = [
    { scopeId: 's-1', displayName: 'Engineering / Automation', kind: 'channel', sourceBotId: 'own-1', current: true, reportedAt: '2026-10-11T05:00:00.000Z' },
    { scopeId: 's-2', displayName: 'Other Chat', kind: 'group-chat', sourceBotId: 'own-2', current: true, reportedAt: '2026-10-11T05:00:00.000Z' },
  ];
  const bots = [
    { botId: 'own-1', displayName: 'Atlas', owned: true, managedHere: true, connection: 'online', scopeIds: ['s-1'] },
    { botId: 'own-2', displayName: 'Boreal', owned: true, managedHere: true, connection: 'offline', scopeIds: ['s-2'] },
    { botId: 'peer-1', displayName: 'Cedar', owned: false, managedHere: false, connection: 'online', scopeIds: ['s-1'] },
    { botId: 'peer-2', displayName: 'Offline Peer', owned: false, managedHere: false, connection: 'offline', scopeIds: ['s-2'] },
  ];
  const html = renderPortalNetwork({
    session,
    role: 'creator',
    isAdmin: false,
    focusBotId: 'own-1',
    view: { ownedBots: [{ botAppId: 'own-1' }], bots, scopes, warnings: [] },
  });
  const dom = createMockDom(html);
  const graphHtml = dom.elements.get('network-graph').innerHTML;

  // Owned bot focus marks reachable peer as two-hop while keeping direct edge contract and data-id order
  assert.match(graphHtml, /class="network-node bot peer tone-\d+ dimmed" data-id="peer-1" data-twohop="true"/);
  assert.equal((graphHtml.match(/class="network-edge selected"/g) ?? []).length, 1);

  // Canvas theme switcher updates Midnight <-> Studio Light
  dom.canvasBtns[1].onclick();
  assert.equal(dom.wrap.dataset.canvas, 'studio');
  assert.equal(dom.canvasBtns[1].getAttribute('aria-pressed'), 'true');
  assert.equal(dom.canvasBtns[0].getAttribute('aria-pressed'), 'false');

  // Online-only toggle filters out offline bots
  const onlineToggle = dom.elements.get('network-online-only');
  onlineToggle.checked = true;
  onlineToggle.onchange();
  const filteredHtml = dom.elements.get('network-graph').innerHTML;
  assert.match(filteredHtml, /data-id="own-1"/);
  assert.match(filteredHtml, /data-id="peer-1"/);
  assert.doesNotMatch(filteredHtml, /data-id="own-2"/);
  assert.doesNotMatch(filteredHtml, /data-id="peer-2"/);
});

test('Zoom out and wheel-out never shrink viewBox width after Fit in dense Constellation or Columns layouts', () => {
  const viewBoxWidth = svgEl => Number(svgEl.getAttribute('viewBox').split(' ')[2]);
  const scenarios = [
    { name: 'constellation-41x9', layout: 'constellation', bots: 41, owned: 13, scopes: 9 },
    { name: 'constellation-80x3', layout: 'constellation', bots: 80, owned: 13, scopes: 3 },
    { name: 'columns-80x2', layout: 'columns', bots: 80, owned: 2, scopes: 2 },
  ];
  for (const sc of scenarios) {
    const scopes = Array.from({ length: sc.scopes }, (_, i) => ({
      scopeId: `scope-${i}`,
      displayName: `Scope ${i}`,
      kind: 'channel',
      sourceBotId: 'bot-0',
      current: true,
      reportedAt: '2026-10-11T05:00:00.000Z',
    }));
    const bots = Array.from({ length: sc.bots }, (_, i) => ({
      botId: `bot-${i}`,
      displayName: `Bot ${i}`,
      owned: i < sc.owned,
      managedHere: i === 0,
      connection: i % 2 === 0 ? 'online' : 'offline',
      scopeIds: [scopes[i % scopes.length].scopeId],
    }));
    const html = renderPortalNetwork({
      session,
      role: 'creator',
      isAdmin: false,
      view: { ownedBots: [{ botAppId: 'bot-0' }], bots, scopes, warnings: [] },
    });
    const dom = createMockDom(html);
    if (sc.layout === 'columns') dom.layoutBtns[1].onclick();
    const svgEl = dom.elements.get('network-graph');
    const zoomOutBtn = dom.elements.get('network-zoom-out');

    const fitW = viewBoxWidth(svgEl);
    assert.ok(fitW > 2800, `${sc.name}: expected wide fit viewBox (>2800), got ${fitW}`);

    zoomOutBtn.onclick();
    const afterBtnW = viewBoxWidth(svgEl);
    assert.ok(afterBtnW > fitW, `${sc.name}: zoom-out button shrank viewBox (${fitW} -> ${afterBtnW})`);

    svgEl.dispatch('wheel', { deltaY: 120, clientX: 600, clientY: 250, preventDefault() {} });
    const afterWheelW = viewBoxWidth(svgEl);
    assert.ok(afterWheelW > afterBtnW, `${sc.name}: wheel-out shrank viewBox (${afterBtnW} -> ${afterWheelW})`);
  }
});
