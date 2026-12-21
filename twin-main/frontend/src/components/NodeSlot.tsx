// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// NodeSlot — mounts one or more pre-built legacy DOM nodes into a React
// tree without letting React reconcile their children. Used for the small
// number of regions this migration intentionally leaves on the vanilla
// renderer (header action buttons, the delivery-warning banner, the date
// strip, and the compose bar) — see ConversationLayout.tsx for which.
import { useEffect, useRef } from 'react';

export interface NodeSlotProps {
  node: HTMLElement | HTMLElement[] | null;
  className?: string;
}

export function NodeSlot({ node, className }: NodeSlotProps) {
  const ref = useRef<HTMLDivElement | null>(null);

  useEffect(() => {
    const host = ref.current;
    if (!host) return;
    const nodes = Array.isArray(node) ? node : node ? [node] : [];
    for (const n of nodes) host.appendChild(n);
    return () => {
      for (const n of nodes) {
        if (n.parentNode === host) host.removeChild(n);
      }
    };
  }, [node]);

  return <div ref={ref} className={className} />;
}
