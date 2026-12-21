// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// ThreadRail — selected-parent navigation for one Chat or Channel.
import { useEffect, useMemo, useState, type ReactElement } from 'react';
import { Tooltip, type TooltipProps } from '@fluentui/react-components';
import type { BranchPill } from '../types';

export interface ThreadRailProps {
  title: string;
  pills: BranchPill[];
}

// Touch browsers open a hover tooltip on the first tap and swallow the click,
// so pills would need two taps; only attach tooltips where real hover exists.
function canHover(): boolean {
  return typeof window !== 'undefined'
    && !!window.matchMedia?.('(hover: hover) and (pointer: fine)').matches;
}

function HoverTooltip(props: TooltipProps) {
  return canHover() ? <Tooltip {...props} /> : <>{props.children as ReactElement}</>;
}

function isPinned(pill: BranchPill): boolean {
  return pill.kind === 'channel-root' || pill.kind === 'chat-root' || pill.kind === 'prod';
}

function PillIcon({ kind }: { kind: BranchPill['kind'] }) {
  if (kind === 'channel-root' || kind === 'chat-root' || kind === 'prod') {
    return (
      <svg className="branch-pill-icon" viewBox="0 0 20 20" aria-hidden="true" focusable="false">
        <path d="M3 9.5 10 3l7 6.5V17h-5v-5H8v5H3z" />
      </svg>
    );
  }
  if (kind === 'test' || kind === 'new-test') {
    return (
      <svg className="branch-pill-icon" viewBox="0 0 20 20" aria-hidden="true" focusable="false">
        <path d="M7 3h6M8.5 3v4.2l-4.3 7.1A1.8 1.8 0 0 0 5.8 17h8.4a1.8 1.8 0 0 0 1.6-2.7l-4.3-7.1V3" />
        <path d="M6.5 12h7" />
        {kind === 'new-test' && <path d="M15.5 3.5v4M13.5 5.5h4" />}
      </svg>
    );
  }

  return (
    <svg className="branch-pill-icon" viewBox="0 0 20 20" aria-hidden="true" focusable="false">
      <path d="M3.5 4.5h13v9h-7l-4 3v-3h-2z" />
      <path d="M7 8h6M7 10.5h4" />
    </svg>
  );
}

function ParentIcon({ channel }: { channel: boolean }) {
  return channel ? (
    <svg className="branch-pill-icon" viewBox="0 0 20 20" aria-hidden="true" focusable="false">
      <path d="M7 3 5 17M15 3l-2 14M3 8h14M2 13h14" />
    </svg>
  ) : (
    <svg className="branch-pill-icon" viewBox="0 0 20 20" aria-hidden="true" focusable="false">
      <path d="M3.5 4.5h13v9h-7l-4 3v-3h-2z" />
      <path d="M7 8h6M7 10.5h4" />
    </svg>
  );
}

function Pill({ pill, scope = false }: { pill: BranchPill; scope?: boolean }) {
  const isAction = pill.kind === 'new-test';
  const variant = scope ? 'scope' : isAction ? 'new' : pill.kind;
  const className = `branch-pill hierarchy-item ${variant}${pill.active ? ' active' : ''}`;
  const content = (
    <>
      <PillIcon kind={pill.kind} />
      <span className="pill-copy">
        <span className="pill-label">{pill.label}</span>
        {pill.collaborationPeerId && (
          <span className="pill-meta">Collaboration · {pill.collaborationPeerName || `Bot ${pill.collaborationPeerId.slice(0, 8)}`}</span>
        )}
        {!isAction && <PillMeta pill={pill} />}
      </span>
      {(pill.pendingDepth ?? 0) > 0 && (
        <span
          className="status-cell skipped_no_output hierarchy-pending"
          aria-label={`${pill.pendingDepth} pending events`}
        >
          {pill.pendingDepth}
        </span>
      )}
    </>
  );
  const common = {
    className,
    'aria-current': pill.active ? 'page' : undefined,
    'data-pill-id': pill.id,
    'data-active': pill.active ? 'true' : undefined,
    'data-placeholder-key': pill.placeholderKey || undefined,
    'data-thread-id': pill.threadId || '',
    'aria-disabled': !pill.href && !pill.onActivate ? true : undefined,
  } as const;
  const control = pill.href ? (
    <a {...common} href={pill.href}>
      {content}
    </a>
  ) : (
    <button {...common} type="button" onClick={pill.onActivate}>
      {content}
    </button>
  );

  const tab = (
    <HoverTooltip
      content={<PillPreview pill={pill} />}
      relationship="description"
      positioning="after"
      withArrow
    >
      {control}
    </HoverTooltip>
  );

  if (scope || (!pill.onRename && !pill.onClose)) return tab;

  return (
    <div className={`branch-pill-shell${pill.onRename && pill.onClose ? ' has-two-actions' : ''}`}>
      {tab}
      {pill.onRename && (
        <HoverTooltip content={`Rename ${pill.label}`} relationship="label" positioning="below" withArrow>
          <button
            type="button"
            className={`branch-pill-rename${pill.onClose ? ' before-close' : ''}`}
            aria-label={`Rename ${pill.label}`}
            onClick={(event) => {
              event.preventDefault();
              event.stopPropagation();
              pill.onRename?.();
            }}
          >
            ✎
          </button>
        </HoverTooltip>
      )}
      {pill.onClose && (
      <HoverTooltip content={`Close ${pill.label}`} relationship="label" positioning="below" withArrow>
        <button
          type="button"
          className="branch-pill-close"
          aria-label={`Close ${pill.label}`}
          onClick={pill.onClose}
        >
          ×
        </button>
      </HoverTooltip>
      )}
    </div>
  );
}

function PillPreview({ pill }: { pill: BranchPill }) {
  const preview = pill.latestMessage;
  if (!preview) return <span className="branch-pill-tooltip hierarchy-preview-empty">No message preview</span>;
  return (
    <span className="branch-pill-tooltip hierarchy-preview">
      <span className="hierarchy-preview-meta">
        {preview.actorName || preview.actorKind}
        {preview.relativeTime ? ` · ${preview.relativeTime}` : ''}
      </span>
      <span className="hierarchy-preview-text">{preview.text}</span>
    </span>
  );
}

function PillMeta({ pill }: { pill: BranchPill }) {
  const facts: string[] = [];
  if (pill.eventCount !== undefined) facts.push(`${pill.eventCount.toLocaleString()} events`);
  if (pill.hasSession && pill.relativeUpdatedAt) facts.push(pill.relativeUpdatedAt);
  return facts.length > 0 ? <span className="pill-meta">{facts.join(' · ')}</span> : null;
}

function updatedAt(pill: BranchPill): number {
  const value = typeof pill.updatedAt === 'string' ? Date.parse(pill.updatedAt) : pill.updatedAt;
  return Number.isFinite(value) ? Number(value) : 0;
}

function parentId(pill?: BranchPill): string | null | undefined {
  return pill?.chatParentId || (pill?.collaborationPeerId ? pill.collaborationParentId : null);
}

export function ThreadRail({ title, pills }: ThreadRailProps) {
  const [query, setQuery] = useState('');
  const [sort, setSort] = useState<'recent' | 'alpha'>('recent');
  const [visibleCount, setVisibleCount] = useState(100);
  const [refreshing, setRefreshing] = useState(false);
  const [collapsed, setCollapsed] = useState<Set<string>>(() => new Set());
  const scope = pills.find(isPinned);
  const isChannel = scope?.kind === 'channel-root';
  const isPersonalChat = scope?.kind === 'chat-root';
  const children = pills.filter((pill) =>
    isChannel
      ? pill.kind === 'thread' || pill.kind === 'thread-pending' || pill.kind === 'test'
      : pill.kind === 'thread' || pill.kind === 'test' || (isPersonalChat && pill.kind === 'personal-session'),
  );
  const newTestPill = pills.find((pill) => pill.kind === 'new-test');
  const groups = new Map<string, BranchPill[]>();
  const rootIds = new Set(children.filter(pill => !pill.collaborationPeerId && !parentId(pill)).map(pill => pill.id));
  for (const pill of children) {
    const parent = parentId(pill);
    if (parent && parent !== pill.id && rootIds.has(parent)) {
      groups.set(parent, [...(groups.get(parent) ?? []), pill]);
    }
  }
  const matches = (pill: BranchPill) => `${pill.label} ${pill.collaborationPeerName ?? ''}`
    .toLocaleLowerCase().includes(query.trim().toLocaleLowerCase());
  const compare = (a: BranchPill, b: BranchPill) => sort === 'alpha'
    ? a.label.localeCompare(b.label) : updatedAt(b) - updatedAt(a);
  const filtered = useMemo(() => {
    return [...children]
      .filter(pill => !groups.has(parentId(pill) || ''))
      .filter(pill => matches(pill) || groups.get(pill.id)?.some(matches))
      .sort(sort === 'alpha'
        ? (a, b) => a.label.localeCompare(b.label)
        : (a, b) => Math.max(updatedAt(b), ...(groups.get(b.id) ?? []).map(updatedAt))
          - Math.max(updatedAt(a), ...(groups.get(a.id) ?? []).map(updatedAt)));
  }, [children, query, sort]);
  const visible = filtered.slice(0, visibleCount);
  const active = filtered.find((pill) => pill.active || groups.get(pill.id)?.some(child => child.active));
  if (active && !visible.includes(active)) {
    if (visible.length === visibleCount) visible[visible.length - 1] = active;
    else visible.push(active);
  }

  useEffect(() => setVisibleCount(100), [query, sort, scope?.id]);
  const selectedParent = parentId(children.find(pill => pill.active));
  useEffect(() => {
    if (selectedParent) setCollapsed(previous => {
      const next = new Set(previous);
      next.delete(selectedParent);
      return next;
    });
  }, [selectedParent, children.find(pill => pill.active)?.id]);

  if (!scope) return null;

  return (
    <nav className="thread-rail-wrap" aria-label={`${isChannel ? 'Channel' : 'Chat'} navigation`}>
      <div className="hierarchy-head">
        <a className="hierarchy-back" href="#/conversations">← Conversations</a>
        <div className="hierarchy-parent">
          <ParentIcon channel={isChannel} />
          <strong title={title}>{title}</strong>
          {isChannel && scope.onRefresh && (
            <HoverTooltip content="Refresh team/channel from Teams and thread title from received root post" relationship="description">
              <button
                type="button"
                className="hierarchy-parent-refresh"
                aria-label="Refresh team, channel and thread information"
                aria-busy={refreshing}
                disabled={refreshing}
                onClick={async () => {
                  setRefreshing(true);
                  try { await scope.onRefresh?.(); }
                  finally { setRefreshing(false); }
                }}
              >
                ↻
              </button>
            </HoverTooltip>
          )}
          {scope.onRename && (
            <button
              type="button"
              className="hierarchy-parent-rename"
              aria-label={`Rename ${title}`}
              onClick={scope.onRename}
            >
              ✎
            </button>
          )}
        </div>
      </div>
      <div className="hierarchy-tools">
        <label className="sr-only" htmlFor="hierarchy-search">
          {isPersonalChat ? 'Filter Sessions' : isChannel ? 'Filter Channel Threads' : 'Filter Test chats'}
        </label>
        <input
          id="hierarchy-search"
          value={query}
          onChange={(event) => setQuery(event.target.value)}
          placeholder="Filter"
        />
        <label className="sr-only" htmlFor="hierarchy-sort">Sort children</label>
        <select
          id="hierarchy-sort"
          value={sort}
          onChange={(event) => setSort(event.target.value as 'recent' | 'alpha')}
        >
          <option value="recent">Recently updated</option>
          <option value="alpha">Alphabetical</option>
        </select>
      </div>
      <div className="hierarchy-items">
        <Pill pill={scope} scope />
        {visible.map((pill) => {
          const nested = (groups.get(pill.id) ?? []).filter(child => matches(pill) || matches(child)).sort(compare);
          if (!nested.length) return <Pill key={pill.id} pill={pill} />;
          const open = !!query.trim() || !collapsed.has(pill.id);
          const groupLabel = nested.some(child => !child.collaborationPeerId) ? 'threads' : 'collaborations';
          return (
            <div className="collaboration-group" key={pill.id}>
              <div className="collaboration-parent">
                <button type="button" className="collaboration-toggle" aria-expanded={open}
                  aria-label={`${open ? 'Collapse' : 'Expand'} ${groupLabel} for ${pill.label}`}
                  onClick={() => setCollapsed(previous => {
                    const next = new Set(previous);
                    if (open) next.add(pill.id); else next.delete(pill.id);
                    return next;
                  })}>{open ? '▾' : '▸'}</button>
                <Pill pill={pill} />
              </div>
              {open && <div className="collaboration-children">
                {nested.map(child => <Pill key={child.id} pill={child} />)}
              </div>}
            </div>
          );
        })}
        {filtered.length === 0 && (
          <div className="hierarchy-empty">
            {query ? 'No matching children.' : isPersonalChat ? 'No sessions.' : isChannel ? 'No Channel Threads.' : 'No test chats.'}
          </div>
        )}
        {visibleCount < filtered.length ? (
          <button
            type="button"
            className="hierarchy-more"
            onClick={() => setVisibleCount((count) => count + 100)}
          >
            Load more · {children.length} total
          </button>
        ) : visibleCount > 100 && filtered.length > 100 ? (
          <button type="button" className="hierarchy-more" onClick={() => setVisibleCount(100)}>
            Show less · {children.length} total
          </button>
        ) : null}
      </div>
      {newTestPill && <div className="hierarchy-create"><Pill pill={newTestPill} /></div>}
    </nav>
  );
}
