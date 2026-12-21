// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import {
  DEFAULT_PANE_LAYOUT,
  LEFT_PANE_DEFAULT,
  LEFT_PANE_MAX,
  LEFT_PANE_MIN,
  MIN_MAIN_PANE_WIDTH,
  PANE_LAYOUT_STORAGE_KEY,
  RIGHT_PANE_DEFAULT,
  RIGHT_PANE_MAX,
  RIGHT_PANE_MIN,
  TABLET_LEFT_DEFAULT,
  applyExplicitPaneResize,
  computePaneWidths,
  loadPaneLayout,
  sanitizePaneLayout,
  savePaneLayout,
} from '../frontend/src/paneLayout.ts';

test('computePaneWidths preserves desktop defaults when viewport has room', () => {
  const result = computePaneWidths({
    shellWidth: 1440,
    mode: 'desktop',
    hasNavigation: true,
    prefs: DEFAULT_PANE_LAYOUT,
  });
  assert.equal(result.left, LEFT_PANE_DEFAULT);
  assert.equal(result.right, RIGHT_PANE_DEFAULT);
  assert.ok(result.left + result.right <= 1440 - MIN_MAIN_PANE_WIDTH);
});

test('computePaneWidths shrinks both sidebars proportionally on tight desktop widths without crushing main', () => {
  const result = computePaneWidths({
    shellWidth: 1280,
    mode: 'desktop',
    hasNavigation: true,
    prefs: {
      leftWidth: 420,
      rightWidth: 680,
      leftCollapsed: false,
      rightCollapsed: false,
    },
  });
  assert.ok(result.left >= LEFT_PANE_MIN);
  assert.ok(result.right >= RIGHT_PANE_MIN);
  assert.ok(1280 - result.left - result.right >= MIN_MAIN_PANE_WIDTH);
});

test('computePaneWidths collapses left, right, or both rails to 0px and expands remaining budget', () => {
  const leftClosed = computePaneWidths({
    shellWidth: 1280,
    mode: 'desktop',
    hasNavigation: true,
    prefs: { ...DEFAULT_PANE_LAYOUT, leftCollapsed: true, rightWidth: 680 },
  });
  assert.equal(leftClosed.left, 0);
  assert.equal(leftClosed.right, 680);

  const rightClosed = computePaneWidths({
    shellWidth: 1280,
    mode: 'desktop',
    hasNavigation: true,
    prefs: { ...DEFAULT_PANE_LAYOUT, rightCollapsed: true, leftWidth: 460 },
  });
  assert.equal(rightClosed.left, 460);
  assert.equal(rightClosed.right, 0);

  const bothClosed = computePaneWidths({
    shellWidth: 1280,
    mode: 'desktop',
    hasNavigation: true,
    prefs: { ...DEFAULT_PANE_LAYOUT, leftCollapsed: true, rightCollapsed: true },
  });
  assert.equal(bothClosed.left, 0);
  assert.equal(bothClosed.right, 0);

  const noNav = computePaneWidths({
    shellWidth: 1280,
    mode: 'desktop',
    hasNavigation: false,
    prefs: DEFAULT_PANE_LAYOUT,
  });
  assert.equal(noNav.left, 0);
  assert.equal(noNav.right, RIGHT_PANE_DEFAULT);
});

test('computePaneWidths supports tablet resizable/collapsible left rail and disables widths on mobile', () => {
  const tabletDefault = computePaneWidths({
    shellWidth: 1024,
    mode: 'tablet',
    hasNavigation: true,
    prefs: DEFAULT_PANE_LAYOUT,
  });
  assert.equal(tabletDefault.left, TABLET_LEFT_DEFAULT);
  assert.equal(tabletDefault.right, 0);

  const tabletCustom = computePaneWidths({
    shellWidth: 900,
    mode: 'tablet',
    hasNavigation: true,
    prefs: { ...DEFAULT_PANE_LAYOUT, leftWidth: 320 },
  });
  assert.equal(tabletCustom.left, 320);

  const tabletCollapsed = computePaneWidths({
    shellWidth: 1024,
    mode: 'tablet',
    hasNavigation: true,
    prefs: { ...DEFAULT_PANE_LAYOUT, leftCollapsed: true },
  });
  assert.equal(tabletCollapsed.left, 0);

  const mobile = computePaneWidths({
    shellWidth: 390,
    mode: 'mobile',
    hasNavigation: true,
    prefs: DEFAULT_PANE_LAYOUT,
  });
  assert.equal(mobile.left, 0);
  assert.equal(mobile.right, 0);
});

test('paneLayout persistence sanitizes corrupt and out-of-range storage values', () => {
  const store = new Map();
  const fakeStorage = {
    getItem: (k) => store.get(k) ?? null,
    setItem: (k, v) => { store.set(k, v); },
  };

  assert.deepEqual(loadPaneLayout(fakeStorage), DEFAULT_PANE_LAYOUT);

  store.set(PANE_LAYOUT_STORAGE_KEY, '{broken json');
  assert.deepEqual(loadPaneLayout(fakeStorage), DEFAULT_PANE_LAYOUT);

  savePaneLayout({
    leftWidth: 9999,
    rightWidth: 12,
    leftCollapsed: true,
    rightCollapsed: false,
  }, fakeStorage);

  assert.deepEqual(loadPaneLayout(fakeStorage), {
    leftWidth: LEFT_PANE_MAX,
    rightWidth: RIGHT_PANE_MIN,
    leftCollapsed: true,
    rightCollapsed: false,
  });

  assert.deepEqual(sanitizePaneLayout({ leftWidth: Number.NaN, rightWidth: 'bad', leftCollapsed: 1 }), {
    leftWidth: null,
    rightWidth: null,
    leftCollapsed: false,
    rightCollapsed: false,
  });
});

test('clamped wide-screen rails ignore no-op clicks, track exact keyboard resize, and preserve prefs on widen', () => {
  const widePrefs = { leftWidth: 480, rightWidth: 720, leftCollapsed: false, rightCollapsed: false };
  const clamped = computePaneWidths({ shellWidth: 1280, mode: 'desktop', hasNavigation: true, prefs: widePrefs });
  assert.deepEqual({ left: clamped.left, right: clamped.right }, { left: 376, right: 564 });

  // Click without moving (target === displayed width) or ArrowRight at ceiling: no change, wide prefs preserved
  const noOp = applyExplicitPaneResize({
    side: 'left',
    targetWidth: clamped.left,
    shellWidth: 1280,
    mode: 'desktop',
    hasNavigation: true,
    prefs: widePrefs,
  });
  assert.equal(noOp.changed, false);
  assert.equal(noOp.prefs, widePrefs);
  const widenedAfterNoOp = computePaneWidths({ shellWidth: 1920, mode: 'desktop', hasNavigation: true, prefs: noOp.prefs });
  assert.deepEqual({ left: widenedAfterNoOp.left, right: widenedAfterNoOp.right }, { left: 480, right: 720 });

  // Keyboard ArrowLeft from 376 -> exact 360 against displayed opposite 564 (not 321)
  const shrunk = applyExplicitPaneResize({
    side: 'left',
    targetWidth: clamped.left - 16,
    shellWidth: 1280,
    mode: 'desktop',
    hasNavigation: true,
    prefs: widePrefs,
  });
  assert.equal(shrunk.changed, true);
  const afterShrink = computePaneWidths({ shellWidth: 1280, mode: 'desktop', hasNavigation: true, prefs: shrunk.prefs });
  assert.deepEqual({ left: afterShrink.left, right: afterShrink.right }, { left: 360, right: 564 });

  // Widening back after explicit resize keeps the explicitly chosen widths without jumping
  const widenedAfterResize = computePaneWidths({ shellWidth: 1920, mode: 'desktop', hasNavigation: true, prefs: shrunk.prefs });
  assert.deepEqual({ left: widenedAfterResize.left, right: widenedAfterResize.right }, { left: 360, right: 564 });
});

test('tablet distinguishes unset leftWidth from explicit 280px across resize, reload, and reset', () => {
  const store = new Map();
  const fakeStorage = {
    getItem: (k) => store.get(k) ?? null,
    setItem: (k, v) => { store.set(k, v); },
  };

  for (const w of [279, 280, 281]) {
    const computed = computePaneWidths({
      shellWidth: 1024,
      mode: 'tablet',
      hasNavigation: true,
      prefs: { ...DEFAULT_PANE_LAYOUT, leftWidth: w },
    });
    assert.equal(computed.left, w, `tablet explicit width ${w}px must not snap to ${TABLET_LEFT_DEFAULT}px`);
  }

  // ArrowRight (+16) from 264 grows cleanly to 280 and persists across reload
  const resized = applyExplicitPaneResize({
    side: 'left',
    targetWidth: 264 + 16,
    shellWidth: 1024,
    mode: 'tablet',
    hasNavigation: true,
    prefs: { ...DEFAULT_PANE_LAYOUT, leftWidth: 264 },
  });
  assert.equal(resized.changed, true);
  assert.equal(resized.prefs.leftWidth, 280);
  savePaneLayout(resized.prefs, fakeStorage);

  const reloaded = loadPaneLayout(fakeStorage);
  assert.equal(reloaded.leftWidth, 280);
  const renderedAfterReload = computePaneWidths({
    shellWidth: 1024,
    mode: 'tablet',
    hasNavigation: true,
    prefs: reloaded,
  });
  assert.equal(renderedAfterReload.left, 280);

  // Double-click reset (leftWidth: null) restores tablet default 240px
  const afterReset = computePaneWidths({
    shellWidth: 1024,
    mode: 'tablet',
    hasNavigation: true,
    prefs: { ...reloaded, leftWidth: null },
  });
  assert.equal(afterReset.left, TABLET_LEFT_DEFAULT);
});

test('loadPaneLayout and savePaneLayout catch throwing window.localStorage getters', () => {
  const hadWindow = Object.hasOwn(globalThis, 'window');
  const prevWindow = globalThis.window;
  const fakeWindow = {};
  Object.defineProperty(fakeWindow, 'localStorage', {
    get() { throw new Error('SecurityError: storage blocked'); },
    configurable: true,
  });
  globalThis.window = fakeWindow;
  try {
    assert.deepEqual(loadPaneLayout(), DEFAULT_PANE_LAYOUT);
    assert.doesNotThrow(() => savePaneLayout(DEFAULT_PANE_LAYOUT));
  } finally {
    if (hadWindow) globalThis.window = prevWindow;
    else delete globalThis.window;
  }
});

test('styles-pages.css keeps desktop .chat-header sidebar toggles hidden on tablet and mobile viewports', () => {
  const css = readFileSync(new URL('../src/web/static/styles-pages.css', import.meta.url), 'utf8');
  const max1279Idx = css.indexOf('@media (max-width: 1279px)');
  assert.ok(max1279Idx >= 0, 'expected @media (max-width: 1279px) block');
  const headerFlexRule = '.chat-header > :not(.conv-title):not(.pane-toggle-btn)';
  const hideToggleRule = '.chat-header > .pane-toggle-btn { display: none; }';
  const headerFlexIdx = css.indexOf(headerFlexRule, max1279Idx);
  const hideToggleIdx = css.indexOf(hideToggleRule, max1279Idx);
  assert.ok(headerFlexIdx > max1279Idx, 'expected mobile/tablet .chat-header flex rule to exclude .pane-toggle-btn');
  assert.ok(hideToggleIdx > headerFlexIdx, 'expected .chat-header > .pane-toggle-btn { display: none; } after the .chat-header flex rule inside @media (max-width: 1279px)');
});
