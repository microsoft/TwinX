// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// DetailsPanel — the right-hand rail: Config / SDK / Context tabs.
//
// The TABS themselves are a real Fluent v9 `TabList` (typed, keyboard- and
// screen-reader-accessible out of the box). Each tab's BODY stays a legacy
// DOM slot (`ConversationTab.bodyNode`) — these panes hold live state
// (SDK event stream, sub-agent poll, Monaco-free context editor) that must
// survive a tab switch untouched, so they're mounted once and their
// visibility is toggled by the SAME `.tab-pane.active` class the existing
// `activateTab()` in app.js already manages (it also owns side effects
// like localStorage persistence and the on-activate sub-agents refresh —
// kept there rather than duplicated here).
import { useEffect, useId, useRef, type KeyboardEvent } from 'react';
import { Tab, TabList, type SelectTabEventHandler } from '@fluentui/react-components';
import type { ConversationTab } from '../types';

export interface DetailsPanelProps {
  tabs: ConversationTab[];
  activeTabId: string;
  onTabChange: (id: string) => void;
}

export function DetailsPanel({ tabs, activeTabId, onTabChange }: DetailsPanelProps) {
  const bodiesHostRef = useRef<HTMLDivElement | null>(null);
  const idPrefix = useId();
  const effectiveActiveId = tabs.some((t) => t.id === activeTabId) ? activeTabId : tabs[0]?.id;

  useEffect(() => {
    const host = bodiesHostRef.current;
    if (!host) return;
    for (const t of tabs) {
      t.bodyNode.id = `${idPrefix}-panel-${t.id}`;
      t.bodyNode.setAttribute('role', 'tabpanel');
      t.bodyNode.setAttribute('aria-labelledby', `${idPrefix}-tab-${t.id}`);
      host.appendChild(t.bodyNode);
    }
    return () => {
      for (const t of tabs) {
        if (t.bodyNode.parentNode === host) host.removeChild(t.bodyNode);
      }
    };
  }, [tabs, idPrefix]);

  const onSelect: SelectTabEventHandler = (_e, data) => onTabChange(String(data.value));

  // Manage WAI-ARIA roving tabindex directly instead of Tabster's Mover so
  // Tabster does not inject aria-hidden="true" tabindex="0" dummy sentinels
  // (which violate WCAG 4.1.2 / axe-core aria-hidden-focus).
  const onKeyDown = (event: KeyboardEvent<HTMLDivElement>) => {
    if (!['ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(event.key)) return;
    const items = Array.from(
      event.currentTarget.querySelectorAll<HTMLButtonElement>('[role="tab"]:not(:disabled)'),
    );
    if (items.length < 2) return;
    const currentIndex = items.indexOf(event.target as HTMLButtonElement);
    if (currentIndex < 0) return;
    event.preventDefault();
    const nextIndex = event.key === 'Home'
      ? 0
      : event.key === 'End'
        ? items.length - 1
        : (currentIndex + (event.key === 'ArrowRight' ? 1 : -1) + items.length) % items.length;
    items[nextIndex]?.focus();
  };

  return (
    <div className="right-panel">
      <TabList
        className="right-tabs"
        selectedValue={effectiveActiveId}
        onTabSelect={onSelect}
        onKeyDown={onKeyDown}
        size="small"
        data-tabster={undefined}
      >
        {tabs.map((t) => (
          <Tab
            key={t.id}
            value={t.id}
            id={`${idPrefix}-tab-${t.id}`}
            aria-controls={`${idPrefix}-panel-${t.id}`}
            tabIndex={t.id === effectiveActiveId ? 0 : -1}
            data-tabster={undefined}
          >
            {t.label}
          </Tab>
        ))}
      </TabList>
      <div ref={bodiesHostRef} className="right-bodies" />
    </div>
  );
}
