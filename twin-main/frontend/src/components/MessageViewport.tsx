// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// MessageViewport — the scrollable transcript frame.
//
// This owns the CONTAINMENT contract that fixes the reported layout bugs:
// every ancestor in this chain gets an explicit `min-width: 0` (grid/flex
// blowout guard) and `overflow-x: hidden` (the CSS "automatic minimum size"
// rule only zeroes out per-axis once that axis's overflow is non-visible —
// the legacy `.chat-events-wrap`/`.chat-events` pair set `overflow-y` but
// left `overflow-x` at its default `visible`, which is exactly what let a
// wide image or an unbroken long token/URL blow the grid column out into
// the details pane). See styles-pages.css `.tw-message-viewport*` for the actual
// rules.
//
// The transcript CONTENT (message grouping, markdown/adaptive-card
// rendering, SSE live-append) is unchanged legacy logic in app.js —
// `eventsLogNode` is a slot: a DOM node built and continually mutated by
// `renderTimeline()`/`appendEvent()` there. React mounts it once and never
// touches its children, so live updates (SSE) and internal scroll state
// (sticky-to-bottom, "N new" jump button) keep working exactly as before.
import { useLayoutEffect, useRef } from 'react';

export interface MessageViewportProps {
  eventsLogNode: HTMLElement;
  jumpButtonNode: HTMLElement;
}

export function MessageViewport({ eventsLogNode, jumpButtonNode }: MessageViewportProps) {
  const hostRef = useRef<HTMLDivElement | null>(null);

  // A LAYOUT effect (not a passive one) so the transcript is attached AND
  // scrolled before the browser paints — otherwise the user briefly sees the
  // oldest messages at the top before any correction lands.
  useLayoutEffect(() => {
    const host = hostRef.current;
    if (!host) return;
    host.appendChild(eventsLogNode);
    host.appendChild(jumpButtonNode);

    // Open a conversation pinned to the LATEST message, not the oldest.
    // app.js's renderTimeline('initial') already tries scrollToBottom(), but
    // it runs while eventsLogNode is still detached from the document (React
    // mounts it here, one commit later), so that scrollTop write is a no-op
    // and the view is left at the top — the reported bug. Now that the node
    // is in the DOM and laid out, pin it to the bottom for real. The rAF
    // second pass catches late height growth (images, adaptive cards) that
    // resolves after this first synchronous measure. app.js's sticky-to-
    // bottom scroll listener then takes over for live SSE appends.
    const pinToBottom = () => { eventsLogNode.scrollTop = eventsLogNode.scrollHeight; };
    pinToBottom();
    const raf = requestAnimationFrame(pinToBottom);

    return () => {
      cancelAnimationFrame(raf);
      // Detach (don't destroy) — a re-mount (e.g. React re-rendering this
      // component's parent) must not lose the live-mutated transcript node.
      if (eventsLogNode.parentNode === host) host.removeChild(eventsLogNode);
      if (jumpButtonNode.parentNode === host) host.removeChild(jumpButtonNode);
    };
  }, [eventsLogNode, jumpButtonNode]);

  return <div ref={hostRef} className="tw-message-viewport chat-events-wrap" />;
}

export interface ChannelRootIntroProps {
  text: string;
}

export function ChannelRootIntro({ text }: ChannelRootIntroProps) {
  return (
    <div className="tw-message-viewport channel-root-intro">
      <div className="small muted">{text}</div>
    </div>
  );
}
