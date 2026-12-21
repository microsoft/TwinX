// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

const AGENT_VERSION_RE = /^(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)$/;

export function parseAgentVersion(value: unknown): string | null {
  return typeof value === 'string' && AGENT_VERSION_RE.test(value) ? value : null;
}

/** Numeric X.Y.Z semver comparison; returns null when either version is not strict X.Y.Z. */
export function compareAgentVersions(a: string, b: string): -1 | 0 | 1 | null {
  if (!AGENT_VERSION_RE.test(a) || !AGENT_VERSION_RE.test(b)) return null;
  const aa = a.split('.').map(BigInt);
  const bb = b.split('.').map(BigInt);
  for (let i = 0; i < 3; i++) {
    if (aa[i] !== bb[i]) return aa[i] > bb[i] ? 1 : -1;
  }
  return 0;
}

export type AgentVersionClassification =
  | { kind: 'unreported' }
  | { kind: 'unknown_latest'; running: string }
  | { kind: 'update_available'; running: string; stable: string }
  | { kind: 'up_to_date'; running: string; stable: string }
  | { kind: 'preview_current'; running: string; stable: string; preview: string }
  | { kind: 'preview_outdated'; running: string; stable: string; preview: string }
  | { kind: 'ahead_of_stable'; running: string; stable: string };

/**
 * Classify a bot's running version against published Stable and Preview pointers.
 * Only versions strictly older than Stable are flagged as Stable updates; versions
 * newer than Stable are treated as Preview/ahead-of-stable so Portal never prompts
 * or triggers a downgrade to an older Stable release.
 */
export function classifyAgentVersion(
  running: string | null | undefined,
  latestStable: string | null | undefined,
  latestPreview?: string | null,
): AgentVersionClassification {
  if (!running) return { kind: 'unreported' };
  const stable = parseAgentVersion(latestStable);
  if (!stable) return { kind: 'unknown_latest', running };
  const vsStable = compareAgentVersions(running, stable);
  if (vsStable === null) return { kind: 'unknown_latest', running };
  if (vsStable < 0) return { kind: 'update_available', running, stable };
  if (vsStable === 0) return { kind: 'up_to_date', running, stable };

  const preview = parseAgentVersion(latestPreview);
  if (preview) {
    const vsPreview = compareAgentVersions(running, preview);
    if (vsPreview === 0) return { kind: 'preview_current', running, stable, preview };
    if (vsPreview !== null && vsPreview < 0) return { kind: 'preview_outdated', running, stable, preview };
  }
  return { kind: 'ahead_of_stable', running, stable };
}
