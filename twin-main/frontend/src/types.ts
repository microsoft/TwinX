// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Shared prop / data types for the Conversation-detail React island.
//
// These types describe the CONTRACT between the legacy vanilla SPA
// (twin-main/src/web/static/app.js) and this island. The island owns
// LAYOUT (grid/flex structure, thread-rail scrolling, image containment,
// tab chrome) with real typed props; a few content-heavy regions
// (message timeline, composer, per-tab bodies) are still produced by the
// existing vanilla renderers — unchanged logic, same behavior — and
// handed in as already-built DOM nodes ("slots"). See main.tsx for how
// slots are mounted without React trying to reconcile their children.

/** A single pill in the branch/thread rail (production, channel threads,
 *  test branches, "New test chat"). Mirrors the shapes `renderChatPage`
 *  already computes in app.js — the island only renders + scrolls them. */
export interface BranchPill {
  id: string;
  kind: 'prod' | 'channel-root' | 'chat-root' | 'personal-session' | 'thread' | 'thread-pending' | 'test' | 'new-test';
  label: string;
  title?: string;
  active: boolean;
  updatedAt?: number | string | null;
  relativeUpdatedAt?: string | null;
  eventCount?: number;
  pendingDepth?: number;
  hasSession?: boolean;
  latestMessage?: {
    text: string;
    actorKind: string;
    actorName?: string | null;
    relativeTime: string;
  } | null;
  placeholderKey?: string | null;
  threadId?: string | null;
  chatParentId?: string | null;
  collaborationParentId?: string | null;
  collaborationPeerId?: string | null;
  collaborationPeerName?: string | null;
  /** Present for pills that are plain navigation (hash link). */
  href?: string;
  /** Present for pills that run an action first (e.g. "+ new test" POSTs,
   *  then navigates). Mutually exclusive with `href` in practice, but both
   *  are supported so the renderer can decide which semantics apply. */
  onActivate?: () => void;
  /** Present for local-only test-chat and channel-thread tab labels. */
  onRename?: () => void;
  onRefresh?: () => Promise<void>;
  /** Present for disposable test-chat tabs. */
  onClose?: () => void;
}

/** One tab in the details panel (Config / SDK / Context). `bodyNode` is a
 *  legacy-rendered DOM subtree — its visibility is toggled by the SAME
 *  `.tab-pane.active` CSS class the vanilla code already toggles via
 *  `activateTab()`, so ownership of show/hide stays with the one place
 *  that also has to trigger side effects (refresh-on-activate, localStorage). */
export interface ConversationTab {
  id: string;
  label: string;
  bodyNode: HTMLElement;
}

/** Image attachment data for the ImageAttachment gallery. */
export interface ImageAttachmentData {
  url: string;
  alt?: string;
}

export interface ConversationIslandProps {
  /** Stable selected Chat/Channel name shown in the hierarchy sidebar. */
  parentTitle: string;
  /** Current root/child object shown above the transcript. */
  title: string;
  /** Legacy small header controls (rename button, copy-id chip) — kept as
   *  DOM nodes; they're simple, self-contained, and not part of the layout
   *  bug classes this migration targets. */
  headerActionNodes: HTMLElement[];
  /** Legacy small header meta node (event/pending counts, sandbox pill for
   *  test branches) — kept as a DOM slot rather than a plain string so the
   *  sandbox-pill markup renders exactly as before. */
  headerMetaNode: HTMLElement;
  branchPills: BranchPill[];
  /** The date-picker + live/frozen pill control (legacy node, self-contained). */
  dateStripNode: HTMLElement;
  main:
    | { mode: 'intro'; introText: string }
    | { mode: 'events'; eventsLogNode: HTMLElement; jumpButtonNode: HTMLElement };
  composerNode: HTMLElement;
  tabs: ConversationTab[];
  initialActiveTabId: string;
  onTabChange: (id: string) => void;
}
