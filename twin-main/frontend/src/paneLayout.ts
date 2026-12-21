// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Pure state, responsive clamping, and persistence for ConversationLayout's
// resizable and collapsible left (Navigation) and right (Details) rails.

export type ViewportMode = 'desktop' | 'tablet' | 'mobile';

export interface PaneLayoutPrefs {
  leftWidth: number | null;
  rightWidth: number | null;
  leftCollapsed: boolean;
  rightCollapsed: boolean;
}

export interface ComputedPaneWidths {
  left: number;
  right: number;
  leftMax: number;
  rightMax: number;
}

export const PANE_LAYOUT_STORAGE_KEY = 'twin.convLayout.v1';

export const LEFT_PANE_DEFAULT = 280;
export const LEFT_PANE_MIN = 200;
export const LEFT_PANE_MAX = 480;

export const RIGHT_PANE_DEFAULT = 440;
export const RIGHT_PANE_MIN = 300;
export const RIGHT_PANE_MAX = 720;

export const TABLET_LEFT_DEFAULT = 240;
export const MIN_MAIN_PANE_WIDTH = 340;
export const TABLET_MIN_MAIN_WIDTH = 320;

export const DEFAULT_PANE_LAYOUT: PaneLayoutPrefs = {
  leftWidth: null,
  rightWidth: null,
  leftCollapsed: false,
  rightCollapsed: false,
};

export function clamp(value: number, min: number, max: number): number {
  if (!Number.isFinite(value)) return min;
  if (max < min) return min;
  return Math.min(max, Math.max(min, Math.round(value)));
}

export function sanitizePaneLayout(raw: unknown): PaneLayoutPrefs {
  if (!raw || typeof raw !== 'object') return { ...DEFAULT_PANE_LAYOUT };
  const record = raw as Record<string, unknown>;
  const leftWidth = typeof record.leftWidth === 'number' && Number.isFinite(record.leftWidth)
    ? clamp(record.leftWidth, LEFT_PANE_MIN, LEFT_PANE_MAX)
    : null;
  const rightWidth = typeof record.rightWidth === 'number' && Number.isFinite(record.rightWidth)
    ? clamp(record.rightWidth, RIGHT_PANE_MIN, RIGHT_PANE_MAX)
    : null;
  return {
    leftWidth,
    rightWidth,
    leftCollapsed: record.leftCollapsed === true,
    rightCollapsed: record.rightCollapsed === true,
  };
}

export function loadPaneLayout(storage?: Pick<Storage, 'getItem'> | null): PaneLayoutPrefs {
  try {
    const target = storage === undefined
      ? (typeof window !== 'undefined' ? window.localStorage : null)
      : storage;
    if (!target) return { ...DEFAULT_PANE_LAYOUT };
    const raw = target.getItem(PANE_LAYOUT_STORAGE_KEY);
    if (!raw) return { ...DEFAULT_PANE_LAYOUT };
    return sanitizePaneLayout(JSON.parse(raw));
  } catch {
    return { ...DEFAULT_PANE_LAYOUT };
  }
}

export function savePaneLayout(
  prefs: PaneLayoutPrefs,
  storage?: Pick<Storage, 'setItem'> | null,
): void {
  try {
    const target = storage === undefined
      ? (typeof window !== 'undefined' ? window.localStorage : null)
      : storage;
    if (!target) return;
    target.setItem(PANE_LAYOUT_STORAGE_KEY, JSON.stringify(sanitizePaneLayout(prefs)));
  } catch {
    // Storage unavailable, restricted, or quota exceeded; layout still works in memory.
  }
}

export function computePaneWidths(params: {
  shellWidth: number;
  mode: ViewportMode;
  hasNavigation: boolean;
  prefs: PaneLayoutPrefs;
}): ComputedPaneWidths {
  const { shellWidth, mode, hasNavigation, prefs } = params;

  if (mode === 'mobile') {
    return { left: 0, right: 0, leftMax: LEFT_PANE_MAX, rightMax: RIGHT_PANE_MAX };
  }

  const leftOpen = hasNavigation && !prefs.leftCollapsed;

  if (mode === 'tablet') {
    if (!leftOpen) {
      return { left: 0, right: 0, leftMax: LEFT_PANE_MAX, rightMax: RIGHT_PANE_MAX };
    }
    const preferred = prefs.leftWidth ?? TABLET_LEFT_DEFAULT;
    const budget = shellWidth > 0 ? Math.max(0, shellWidth - TABLET_MIN_MAIN_WIDTH) : LEFT_PANE_MAX;
    const leftMax = Math.max(LEFT_PANE_MIN, Math.min(LEFT_PANE_MAX, budget));
    const left = budget < LEFT_PANE_MIN
      ? Math.max(160, Math.floor(budget))
      : clamp(preferred, LEFT_PANE_MIN, leftMax);
    return { left, right: 0, leftMax, rightMax: RIGHT_PANE_MAX };
  }

  // Desktop (>= 1280px): clamp sidebars dynamically so the center conversation
  // pane always keeps at least MIN_MAIN_PANE_WIDTH without mutating saved prefs.
  const rightOpen = !prefs.rightCollapsed;
  const preferredLeft = prefs.leftWidth ?? LEFT_PANE_DEFAULT;
  const preferredRight = prefs.rightWidth ?? RIGHT_PANE_DEFAULT;
  const budget = shellWidth > 0 ? Math.max(0, shellWidth - MIN_MAIN_PANE_WIDTH) : Infinity;

  if (!leftOpen && !rightOpen) {
    return { left: 0, right: 0, leftMax: LEFT_PANE_MAX, rightMax: RIGHT_PANE_MAX };
  }

  if (leftOpen && !rightOpen) {
    const leftMax = Number.isFinite(budget)
      ? Math.max(LEFT_PANE_MIN, Math.min(LEFT_PANE_MAX, budget))
      : LEFT_PANE_MAX;
    const left = Number.isFinite(budget) && budget < LEFT_PANE_MIN
      ? Math.max(160, Math.floor(budget))
      : clamp(preferredLeft, LEFT_PANE_MIN, leftMax);
    return { left, right: 0, leftMax, rightMax: RIGHT_PANE_MAX };
  }

  if (!leftOpen && rightOpen) {
    const rightMax = Number.isFinite(budget)
      ? Math.max(RIGHT_PANE_MIN, Math.min(RIGHT_PANE_MAX, budget))
      : RIGHT_PANE_MAX;
    const right = Number.isFinite(budget) && budget < RIGHT_PANE_MIN
      ? Math.max(240, Math.floor(budget))
      : clamp(preferredRight, RIGHT_PANE_MIN, rightMax);
    return { left: 0, right, leftMax: LEFT_PANE_MAX, rightMax };
  }

  let left = clamp(preferredLeft, LEFT_PANE_MIN, LEFT_PANE_MAX);
  let right = clamp(preferredRight, RIGHT_PANE_MIN, RIGHT_PANE_MAX);

  if (Number.isFinite(budget) && left + right > budget) {
    const excess = left + right - budget;
    const leftSlack = Math.max(0, left - LEFT_PANE_MIN);
    const rightSlack = Math.max(0, right - RIGHT_PANE_MIN);
    const totalSlack = leftSlack + rightSlack;
    if (totalSlack > 0) {
      const take = Math.min(excess, totalSlack);
      const leftDrop = Math.round(take * (leftSlack / totalSlack));
      left -= leftDrop;
      right -= take - leftDrop;
    }
    if (left + right > budget) {
      const safeBudget = Math.max(0, Math.floor(budget));
      left = Math.min(left, Math.max(160, Math.floor(safeBudget * 0.38)));
      right = Math.max(200, Math.min(right, safeBudget - left));
    }
  }

  const leftMax = Number.isFinite(budget)
    ? Math.max(LEFT_PANE_MIN, Math.min(LEFT_PANE_MAX, Math.floor(budget - right)))
    : LEFT_PANE_MAX;
  const rightMax = Number.isFinite(budget)
    ? Math.max(RIGHT_PANE_MIN, Math.min(RIGHT_PANE_MAX, Math.floor(budget - left)))
    : RIGHT_PANE_MAX;

  return { left, right, leftMax, rightMax };
}

export function applyExplicitPaneResize(params: {
  side: 'left' | 'right';
  targetWidth: number;
  shellWidth: number;
  mode: ViewportMode;
  hasNavigation: boolean;
  prefs: PaneLayoutPrefs;
}): { prefs: PaneLayoutPrefs; changed: boolean } {
  const { side, targetWidth, shellWidth, mode, hasNavigation, prefs } = params;
  if (mode === 'mobile') return { prefs, changed: false };
  if (side === 'right' && mode !== 'desktop') return { prefs, changed: false };
  if (side === 'left' && (!hasNavigation || prefs.leftCollapsed)) return { prefs, changed: false };
  if (side === 'right' && prefs.rightCollapsed) return { prefs, changed: false };

  const displayed = computePaneWidths({ shellWidth, mode, hasNavigation, prefs });
  const currentDisplayed = side === 'left' ? displayed.left : displayed.right;
  const min = side === 'left' ? LEFT_PANE_MIN : RIGHT_PANE_MIN;
  const max = side === 'left' ? displayed.leftMax : displayed.rightMax;
  const clampedTarget = clamp(targetWidth, min, max);

  // Skip unchanged commits so clicking a splitter or pressing an arrow at its
  // bound does not overwrite saved wide-screen widths with a clamped value.
  if (clampedTarget === currentDisplayed) {
    return { prefs, changed: false };
  }

  if (side === 'left') {
    const oppositeClamped = mode === 'desktop'
      && !prefs.rightCollapsed
      && (prefs.rightWidth ?? RIGHT_PANE_DEFAULT) > displayed.right;
    return {
      prefs: {
        ...prefs,
        leftWidth: clampedTarget,
        ...(oppositeClamped ? { rightWidth: displayed.right } : {}),
      },
      changed: true,
    };
  }

  const oppositeClamped = mode === 'desktop'
    && hasNavigation
    && !prefs.leftCollapsed
    && (prefs.leftWidth ?? LEFT_PANE_DEFAULT) > displayed.left;
  return {
    prefs: {
      ...prefs,
      rightWidth: clampedTarget,
      ...(oppositeClamped ? { leftWidth: displayed.left } : {}),
    },
    changed: true,
  };
}
