// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// ConversationLayout — the top-level shell for the Conversation detail
// route: selected-parent navigation + main pane (header, transcript, composer)
// + details rail (Config/SDK/Context tabs), plus resizable/collapsible side
// rails on desktop/tablet and the mobile one-pane-at-a-time switch.
import {
  useCallback,
  useEffect,
  useRef,
  useState,
  type CSSProperties,
  type KeyboardEvent as ReactKeyboardEvent,
  type PointerEvent as ReactPointerEvent,
} from 'react';
import { Button } from '@fluentui/react-components';
import { ThreadRail } from './ThreadRail';
import { MessageViewport, ChannelRootIntro } from './MessageViewport';
import { DetailsPanel } from './DetailsPanel';
import { NodeSlot } from './NodeSlot';
import {
  LEFT_PANE_MIN,
  RIGHT_PANE_MIN,
  applyExplicitPaneResize,
  clamp,
  computePaneWidths,
  loadPaneLayout,
  savePaneLayout,
  type PaneLayoutPrefs,
  type ViewportMode,
} from '../paneLayout';
import type { BranchPill, ConversationIslandProps } from '../types';

export interface ConversationLayoutProps extends ConversationIslandProps {}

function hasPinnedScope(pills: BranchPill[]): boolean {
  return pills.some(
    (pill) => pill.kind === 'channel-root' || pill.kind === 'chat-root' || pill.kind === 'prod',
  );
}

function detectViewportMode(): ViewportMode {
  if (typeof window === 'undefined' || !window.matchMedia) return 'desktop';
  if (window.matchMedia('(max-width: 768px)').matches) return 'mobile';
  if (window.matchMedia('(max-width: 1279px)').matches) return 'tablet';
  return 'desktop';
}

function SidebarToggleIcon({ side, open }: { side: 'left' | 'right'; open: boolean }) {
  const dividerX = side === 'left' ? 7.5 : 12.5;
  const fillX = side === 'left' ? 2.5 : 12.5;
  return (
    <svg className="pane-toggle-icon" viewBox="0 0 20 20" aria-hidden="true" focusable="false">
      {open && (
        <rect
          x={fillX}
          y="3.5"
          width="5"
          height="13"
          rx="1"
          fill="currentColor"
          fillOpacity="0.22"
          stroke="none"
        />
      )}
      <rect x="2.5" y="3.5" width="15" height="13" rx="2" />
      <line x1={dividerX} y1="3.5" x2={dividerX} y2="16.5" />
    </svg>
  );
}

export function ConversationLayout(props: ConversationLayoutProps) {
  const [mobilePane, setMobilePane] = useState<'navigation' | 'chat' | 'details'>('chat');
  const [activeTabId, setActiveTabId] = useState(props.initialActiveTabId);
  const [viewportMode, setViewportMode] = useState<ViewportMode>(detectViewportMode);
  const [shellWidth, setShellWidth] = useState(0);
  const [prefs, setPrefs] = useState<PaneLayoutPrefs>(() => loadPaneLayout());
  const [resizingSide, setResizingSide] = useState<'left' | 'right' | null>(null);

  const shellRef = useRef<HTMLDivElement | null>(null);
  const dragRef = useRef<{
    side: 'left' | 'right';
    startX: number;
    startWidth: number;
    min: number;
    max: number;
    latestWidth: number;
    startPrefs: PaneLayoutPrefs;
    latestPrefs: PaneLayoutPrefs;
    changed: boolean;
  } | null>(null);

  const hasNavigation = hasPinnedScope(props.branchPills);

  // The island root persists across selections, so picking a session from the
  // one-pane Navigation view must bring its transcript into view.
  const activePillId = props.branchPills.find((pill) => pill.active)?.id;
  useEffect(() => {
    setMobilePane('chat');
  }, [activePillId]);
  useEffect(() => {
    setActiveTabId(props.initialActiveTabId);
  }, [props.initialActiveTabId, props.tabs]);

  useEffect(() => {
    if (typeof window === 'undefined' || !window.matchMedia) return;
    const mqMobile = window.matchMedia('(max-width: 768px)');
    const mqTablet = window.matchMedia('(max-width: 1279px)');
    const syncMode = () => setViewportMode(detectViewportMode());
    syncMode();
    mqMobile.addEventListener('change', syncMode);
    mqTablet.addEventListener('change', syncMode);
    return () => {
      mqMobile.removeEventListener('change', syncMode);
      mqTablet.removeEventListener('change', syncMode);
    };
  }, []);

  useEffect(() => {
    const el = shellRef.current;
    if (!el) return;
    const updateWidth = () => {
      const next = Math.round(el.getBoundingClientRect().width);
      if (next > 0) setShellWidth(next);
    };
    updateWidth();
    if (typeof ResizeObserver === 'undefined') return;
    const observer = new ResizeObserver((entries) => {
      const width = Math.round(entries[0]?.contentRect.width ?? el.getBoundingClientRect().width);
      if (width > 0) setShellWidth(width);
    });
    observer.observe(el);
    return () => observer.disconnect();
  }, []);

  const commitPrefs = useCallback((updater: (prev: PaneLayoutPrefs) => PaneLayoutPrefs) => {
    setPrefs((prev) => {
      const next = updater(prev);
      savePaneLayout(next);
      return next;
    });
  }, []);

  const toggleLeft = useCallback(() => {
    commitPrefs((prev) => ({ ...prev, leftCollapsed: !prev.leftCollapsed }));
  }, [commitPrefs]);

  const toggleRight = useCallback(() => {
    commitPrefs((prev) => ({ ...prev, rightCollapsed: !prev.rightCollapsed }));
  }, [commitPrefs]);

  const widths = computePaneWidths({
    shellWidth,
    mode: viewportMode,
    hasNavigation,
    prefs,
  });

  const handleResizerPointerDown = (side: 'left' | 'right') => (event: ReactPointerEvent<HTMLDivElement>) => {
    if (event.button !== 0) return;
    event.preventDefault();
    event.currentTarget.setPointerCapture(event.pointerId);
    const startWidth = side === 'left' ? widths.left : widths.right;
    const min = side === 'left' ? LEFT_PANE_MIN : RIGHT_PANE_MIN;
    const max = side === 'left' ? widths.leftMax : widths.rightMax;
    dragRef.current = {
      side,
      startX: event.clientX,
      startWidth,
      min,
      max,
      latestWidth: startWidth,
      startPrefs: prefs,
      latestPrefs: prefs,
      changed: false,
    };
    setResizingSide(side);
  };

  const handleResizerPointerMove = (event: ReactPointerEvent<HTMLDivElement>) => {
    const drag = dragRef.current;
    if (!drag) return;
    const delta = drag.side === 'left'
      ? event.clientX - drag.startX
      : drag.startX - event.clientX;
    const nextWidth = clamp(drag.startWidth + delta, drag.min, drag.max);
    if (nextWidth === drag.latestWidth) return;
    drag.latestWidth = nextWidth;
    const result = applyExplicitPaneResize({
      side: drag.side,
      targetWidth: nextWidth,
      shellWidth,
      mode: viewportMode,
      hasNavigation,
      prefs: drag.startPrefs,
    });
    drag.latestPrefs = result.prefs;
    drag.changed = result.changed;
    setPrefs(result.prefs);
  };

  const finishResize = (event: ReactPointerEvent<HTMLDivElement>) => {
    const drag = dragRef.current;
    if (!drag) return;
    if (event.currentTarget.hasPointerCapture?.(event.pointerId)) {
      event.currentTarget.releasePointerCapture(event.pointerId);
    }
    dragRef.current = null;
    setResizingSide(null);
    if (!drag.changed) return;
    setPrefs(drag.latestPrefs);
    savePaneLayout(drag.latestPrefs);
  };

  const handleResizerDoubleClick = (side: 'left' | 'right') => () => {
    commitPrefs((prev) => {
      const current = side === 'left' ? prev.leftWidth : prev.rightWidth;
      if (current === null) return prev;
      return side === 'left'
        ? { ...prev, leftWidth: null }
        : { ...prev, rightWidth: null };
    });
  };

  const handleResizerKeyDown = (side: 'left' | 'right') => (event: ReactKeyboardEvent<HTMLDivElement>) => {
    if (!['ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(event.key)) return;
    event.preventDefault();
    const min = side === 'left' ? LEFT_PANE_MIN : RIGHT_PANE_MIN;
    const max = side === 'left' ? widths.leftMax : widths.rightMax;
    const current = side === 'left' ? widths.left : widths.right;
    const step = event.shiftKey ? 48 : 16;
    let target = current;
    if (event.key === 'Home') target = min;
    else if (event.key === 'End') target = max;
    else if (event.key === 'ArrowRight') target = side === 'left' ? current + step : current - step;
    else if (event.key === 'ArrowLeft') target = side === 'left' ? current - step : current + step;
    const result = applyExplicitPaneResize({
      side,
      targetWidth: target,
      shellWidth,
      mode: viewportMode,
      hasNavigation,
      prefs,
    });
    if (!result.changed) return;
    setPrefs(result.prefs);
    savePaneLayout(result.prefs);
  };

  const handleTabChange = (id: string) => {
    setActiveTabId(id);
    props.onTabChange(id);
  };

  const shellClasses = [
    'chat-shell',
    `show-${mobilePane}`,
    !hasNavigation ? 'no-navigation' : '',
    prefs.leftCollapsed ? 'left-collapsed' : '',
    prefs.rightCollapsed ? 'right-collapsed' : '',
    resizingSide ? 'is-resizing' : '',
  ].filter(Boolean).join(' ');

  const shellStyle: CSSProperties = viewportMode === 'mobile'
    ? {}
    : {
        ['--left-pane-w' as string]: `${widths.left}px`,
        ['--right-pane-w' as string]: `${widths.right}px`,
      };

  const leftToggleLabel = prefs.leftCollapsed ? 'Expand navigation panel' : 'Collapse navigation panel';
  const rightToggleLabel = prefs.rightCollapsed ? 'Expand details panel' : 'Collapse details panel';

  return (
    <div ref={shellRef} className={shellClasses} style={shellStyle}>
      <div className="pane-switch">
        {hasNavigation && (
          <button
            type="button"
            className={`pane-toggle-btn pane-toggle-tablet${prefs.leftCollapsed ? ' is-collapsed' : ''}`}
            aria-label={leftToggleLabel}
            aria-expanded={!prefs.leftCollapsed}
            title={leftToggleLabel}
            onClick={toggleLeft}
          >
            <SidebarToggleIcon side="left" open={!prefs.leftCollapsed} />
          </button>
        )}
        <Button
          appearance="transparent"
          className={`pane-switch-btn pane-switch-nav${mobilePane === 'navigation' ? ' active' : ''}`}
          onClick={() => setMobilePane('navigation')}
        >
          Navigation
        </Button>
        <Button
          appearance="transparent"
          className={`pane-switch-btn${mobilePane === 'chat' ? ' active' : ''}`}
          onClick={() => setMobilePane('chat')}
        >
          Conversation
        </Button>
        <Button
          appearance="transparent"
          className={`pane-switch-btn${mobilePane === 'details' ? ' active' : ''}`}
          onClick={() => setMobilePane('details')}
        >
          Details
        </Button>
      </div>

      <ThreadRail title={props.parentTitle} pills={props.branchPills} />

      {hasNavigation && (
        <div
          className={`pane-resizer pane-resizer-left${resizingSide === 'left' ? ' active' : ''}`}
          role="separator"
          aria-orientation="vertical"
          aria-label="Resize navigation panel"
          aria-valuenow={widths.left}
          aria-valuemin={LEFT_PANE_MIN}
          aria-valuemax={widths.leftMax}
          tabIndex={prefs.leftCollapsed || viewportMode === 'mobile' ? -1 : 0}
          title="Drag to resize navigation panel · Double-click to reset"
          onPointerDown={handleResizerPointerDown('left')}
          onPointerMove={handleResizerPointerMove}
          onPointerUp={finishResize}
          onPointerCancel={finishResize}
          onDoubleClick={handleResizerDoubleClick('left')}
          onKeyDown={handleResizerKeyDown('left')}
        />
      )}

      <div className="chat-main">
        <div className="chat-header">
          {hasNavigation && (
            <button
              type="button"
              className={`pane-toggle-btn pane-toggle-left${prefs.leftCollapsed ? ' is-collapsed' : ''}`}
              aria-label={leftToggleLabel}
              aria-expanded={!prefs.leftCollapsed}
              title={leftToggleLabel}
              onClick={toggleLeft}
            >
              <SidebarToggleIcon side="left" open={!prefs.leftCollapsed} />
            </button>
          )}
          <h1 className="conv-title">{props.title}</h1>
          <NodeSlot node={props.headerActionNodes} />
          <NodeSlot node={props.headerMetaNode} className="chat-header-meta-slot" />
          <button
            type="button"
            className={`pane-toggle-btn pane-toggle-right${prefs.rightCollapsed ? ' is-collapsed' : ''}`}
            aria-label={rightToggleLabel}
            aria-expanded={!prefs.rightCollapsed}
            title={rightToggleLabel}
            onClick={toggleRight}
          >
            <SidebarToggleIcon side="right" open={!prefs.rightCollapsed} />
          </button>
        </div>

        <div className="chrome-strip">
          <NodeSlot node={props.dateStripNode} className="date-strip-slot" />
        </div>

        {props.main.mode === 'intro' ? (
          <ChannelRootIntro text={props.main.introText} />
        ) : (
          <MessageViewport
            eventsLogNode={props.main.eventsLogNode}
            jumpButtonNode={props.main.jumpButtonNode}
          />
        )}

        <NodeSlot node={props.composerNode} />
      </div>

      <div
        className={`pane-resizer pane-resizer-right${resizingSide === 'right' ? ' active' : ''}`}
        role="separator"
        aria-orientation="vertical"
        aria-label="Resize details panel"
        aria-valuenow={widths.right}
        aria-valuemin={RIGHT_PANE_MIN}
        aria-valuemax={widths.rightMax}
        tabIndex={prefs.rightCollapsed || viewportMode !== 'desktop' ? -1 : 0}
        title="Drag to resize details panel · Double-click to reset"
        onPointerDown={handleResizerPointerDown('right')}
        onPointerMove={handleResizerPointerMove}
        onPointerUp={finishResize}
        onPointerCancel={finishResize}
        onDoubleClick={handleResizerDoubleClick('right')}
        onKeyDown={handleResizerKeyDown('right')}
      />

      <DetailsPanel tabs={props.tabs} activeTabId={activeTabId} onTabChange={handleTabChange} />
    </div>
  );
}
