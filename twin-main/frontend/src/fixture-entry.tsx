// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Deterministic layout-contract fixture — NOT part of the product build's
// route tree. Served as a standalone static page
// (conv-layout-fixture.html) so the layout contract can be exercised
// without a running backend / real conversation data:
//   1. many thread pills — the scoped sidebar must show three initially,
//      keep the active thread reachable, and offer truthful load-more.
//   2. a very long unbroken text token + URL, and a long unbroken code
//      line — MessageViewport must contain them.
//   3. oversized landscape + portrait images — ImageAttachment must
//      contain them (object-fit: contain, capped block size).
//   4. desktop vs mobile viewport widths — drive the browser viewport itself
//      (for example 1440x900 and 390x844) so the product media queries really
//      execute. Resizing only an inner div would not trigger viewport queries.
//
// `window.__twinLayoutFixture.assertContainment()` returns a structured
// pass/fail report — see the function body for exactly what it checks.
// Intended to be driven by `agent-browser`: set the desired viewport, open
// this page, then `eval
// 'JSON.stringify(window.__twinLayoutFixture.assertContainment())'`.
import { createRoot } from 'react-dom/client';
import { TwinFluentProvider } from './theme';
import { ConversationLayout } from './components/ConversationLayout';
import { createImageAttachmentElement } from './main';
import { manyThreadPills, longUnbrokenText, longCodeLine, oversizedImages } from './fixtures/sampleData';
import type { ConversationIslandProps } from './types';

function el<K extends keyof HTMLElementTagNameMap>(
  tag: K,
  props: Partial<HTMLElementTagNameMap[K]> & { className?: string } = {},
  children: (Node | string)[] = [],
): HTMLElementTagNameMap[K] {
  const node = document.createElement(tag);
  Object.assign(node, props);
  for (const c of children) node.appendChild(typeof c === 'string' ? document.createTextNode(c) : c);
  return node;
}

function buildEventsLog(): HTMLElement {
  const log = el('div', { className: 'chat-events' });

  const group1 = el('div', { className: 'msg-group role-user' }, [
    el('span', { className: 'rail-dot user' }),
    el('div', { className: 'msg-group-head' }, [
      el('span', { className: 'sender user' }, ['Fixture user']),
      el('span', { className: 'when' }, ['just now']),
    ]),
  ]);
  const row1 = el('div', { className: 'msg-row user' }, [
    el('div', { className: 'text' }, [longUnbrokenText()]),
  ]);
  group1.appendChild(row1);
  log.appendChild(group1);

  const group2 = el('div', { className: 'msg-group role-bot' }, [
    el('span', { className: 'rail-dot bot' }),
    el('div', { className: 'msg-group-head' }, [
      el('span', { className: 'sender bot' }, ['Twin']),
      el('span', { className: 'when' }, ['just now']),
    ]),
  ]);
  const pre = el('pre', {}, [el('code', {}, [longCodeLine()])]);
  const row2 = el('div', { className: 'msg-row bot' }, [el('div', { className: 'text' }, [pre])]);
  group2.appendChild(row2);
  log.appendChild(group2);

  const group3 = el('div', { className: 'msg-group role-bot' }, [
    el('span', { className: 'rail-dot bot' }),
    el('div', { className: 'msg-group-head' }, [
      el('span', { className: 'sender bot' }, ['Twin']),
      el('span', { className: 'when' }, ['just now']),
    ]),
  ]);
  const row3 = el('div', { className: 'msg-row bot' }, [createImageAttachmentElement(oversizedImages())]);
  group3.appendChild(row3);
  log.appendChild(group3);

  return log;
}

function buildComposerNode(): HTMLElement {
  return el('div', { className: 'chat-compose' }, [
    el('div', { className: 'send-meta' }, [el('span', { className: 'small muted' }, ['fixture composer'])]),
    el('textarea', {}),
  ]);
}

function buildTabBody(label: string): HTMLElement {
  return el('div', { className: 'tab-pane active' }, [el('div', { className: 'small muted' }, [`${label} (fixture)`])]);
}

function buildDateStrip(): HTMLElement {
  return el('div', { className: 'date-strip' }, [
    el('span', { className: 'strip-label' }, ['date']),
    el('span', { className: 'date-pill live' }, ['● live']),
  ]);
}

function FixtureHarness() {
  const props: ConversationIslandProps = {
    parentTitle: 'Layout-contract fixture channel',
    title: 'Layout-contract fixture conversation',
    headerActionNodes: [],
    headerMetaNode: el('span', { className: 'chat-header-meta' }, ['3 events · fixture']),
    branchPills: manyThreadPills(),
    dateStripNode: buildDateStrip(),
    main: { mode: 'events', eventsLogNode: buildEventsLog(), jumpButtonNode: el('button', { className: 'jump-to-bottom primary hidden' }, ['↓']) },
    composerNode: buildComposerNode(),
    tabs: [
      { id: 'subagents', label: 'Capabilities & behavior', bodyNode: buildTabBody('Capabilities & behavior') },
      { id: 'transcript', label: 'Execution record', bodyNode: buildTabBody('Execution record') },
      { id: 'sdk', label: 'Advanced diagnostics (SDK)', bodyNode: buildTabBody('Advanced diagnostics (SDK)') },
      { id: 'context', label: 'Conversation instructions', bodyNode: buildTabBody('Conversation instructions') },
      { id: 'members', label: 'Members', bodyNode: buildTabBody('Members') },
    ],
    initialActiveTabId: 'subagents',
    onTabChange: () => {},
  };

  return (
    <div className="fixture-page">
      <div className="fixture-toolbar">
        <strong>Conversation layout contract</strong>
        <span className="small muted">
          viewport: {window.innerWidth} × {window.innerHeight} · resize the browser to exercise breakpoints
        </span>
      </div>
      <div className="fixture-frame" data-testid="fixture-frame">
        <ConversationLayout {...props} />
      </div>
    </div>
  );
}

const rootEl = document.getElementById('twin-fixture-root');
if (rootEl) {
  createRoot(rootEl).render(
    <TwinFluentProvider style={{ height: '100%' }}>
      <FixtureHarness />
    </TwinFluentProvider>,
  );
}

// ---- Deterministic assertions for agent-browser -----------------------
function scrollOverflows(elm: Element | null): boolean {
  if (!elm) return false;
  return elm.scrollWidth > elm.clientWidth + 1;
}

function assertContainment() {
  const frame = document.querySelector('[data-testid="fixture-frame"]');
  const shell = document.querySelector('.chat-shell');
  const chatMain = document.querySelector('.chat-main');
  const rightPanel = document.querySelector('.right-panel');
  const hierarchy = document.querySelector<HTMLElement>('.thread-rail-wrap');
  const viewport = document.querySelector('.tw-message-viewport');
  const scopeItems = Array.from(document.querySelectorAll<HTMLElement>('.hierarchy-item.scope'));
  const childItems = Array.from(document.querySelectorAll<HTMLElement>('.hierarchy-item.thread'));
  const visibleItems = Array.from(document.querySelectorAll<HTMLElement>('.hierarchy-items [data-pill-id]'));
  const loadMore = document.querySelector<HTMLElement>('.hierarchy-more');
  const search = document.querySelector<HTMLInputElement>('#hierarchy-search');
  const sort = document.querySelector<HTMLSelectElement>('#hierarchy-sort');

  const rightTabs = Array.from(document.querySelectorAll<HTMLElement>('.right-tabs [role="tab"]'));
  const rightRect = rightPanel?.getBoundingClientRect();
  const allRightTabsWithinPanel = !!rightRect && rightTabs.length > 0 && rightTabs.every((tab) => {
    const r = tab.getBoundingClientRect();
    return r.width > 0 && r.left >= rightRect.left - 1 && r.right <= rightRect.right + 1;
  });

  const checks = {
    frameDoesNotOverflowItsOwnBounds: frame ? frame.scrollWidth <= frame.clientWidth + 1 : false,
    chatMainDoesNotOverflowShell: !scrollOverflows(chatMain),
    rightPanelDoesNotOverflowShell: !scrollOverflows(rightPanel),
    viewportDoesNotOverflowHorizontally: !scrollOverflows(viewport),
    hierarchyDoesNotOverflowHorizontally: !scrollOverflows(hierarchy),
    shellDoesNotOverflowFrame: shell && frame ? shell.scrollWidth <= frame.clientWidth + 1 : false,
    allRightTabsWithinPanel: rightRect && rightRect.width > 0 ? allRightTabsWithinPanel : true,
    selectedParentOnly: scopeItems.length === 1,
    initialWindowIsBounded: childItems.length === 100 && visibleItems.length === 101,
    activeChildRemainsReachable: childItems.some((item) => item.dataset.active === 'true'),
    loadMoreShowsTrueTotal: loadMore?.textContent?.includes('238 total') === true,
    hierarchyControlsPresent: !!search && sort?.value === 'recent',
    everyVisibleItemHasIcon: visibleItems.length > 0
      && visibleItems.every((item) => item.querySelector('.branch-pill-icon')),
  };
  const ok = Object.values(checks).every(Boolean);
  return { ok, checks };
}

(window as unknown as { __twinLayoutFixture: unknown }).__twinLayoutFixture = {
  assertContainment,
};
