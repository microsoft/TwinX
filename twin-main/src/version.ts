// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// twin-main's own package version, read once and memoized.
//
// Reported to the relay on the WS handshake (src/relay/client.ts) so the
// management portal can show each online agent's RUNNING version and compare it
// against the latest promoted bundle (relay /agent/version.json) to surface an
// "update available" hint. Kept side-effect free and self-contained (its own
// package-root walk) so importing it from the relay client costs nothing.

import { existsSync, readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

let cached: string | null = null;

function findTwinMainRoot(): string | null {
  let dir = dirname(fileURLToPath(import.meta.url));
  for (let i = 0; i < 8; i++) {
    const pj = join(dir, 'package.json');
    if (existsSync(pj)) {
      try {
        const parsed = JSON.parse(readFileSync(pj, 'utf8')) as { name?: string };
        if (parsed.name === 'twin-main') return dir;
      } catch {
        /* keep walking */
      }
    }
    const parent = dirname(dir);
    if (parent === dir) break;
    dir = parent;
  }
  return null;
}

export const TWIN_COPILOT_APPLICATION_NAME = 'twin';
export const FALLBACK_TWIN_VERSION = '0.0.0';

// Runtime ignores version fields unless they look like a version string.
const VERSION_STRING_RE = /^\d+\.\d+(?:\.\d+)?(?:[-+][0-9A-Za-z.-]+)?$/;

export interface TwinCopilotClientInfo {
  applicationName: string;
  applicationVersion: string;
  integrationName?: string;
  integrationVersion?: string;
}

function normalizeApplicationVersion(version: unknown, fallback = FALLBACK_TWIN_VERSION): string {
  const trimmed = typeof version === 'string' ? version.trim() : '';
  return VERSION_STRING_RE.test(trimmed) ? trimmed : fallback;
}

/** twin-main's package version (e.g. "0.3.4"), or "0.0.0" if unreadable. */
export function twinMainVersion(): string {
  if (cached !== null) return cached;
  try {
    const root = findTwinMainRoot();
    if (root) {
      const pj = JSON.parse(readFileSync(join(root, 'package.json'), 'utf8')) as { version?: unknown };
      const raw = typeof pj.version === 'string' ? pj.version.trim() : '';
      cached = raw || FALLBACK_TWIN_VERSION;
      return cached;
    }
  } catch {
    /* best-effort */
  }
  cached = FALLBACK_TWIN_VERSION;
  return cached;
}

/**
 * Build non-empty Copilot SDK `clientInfo` so the runtime sends a valid
 * `clientInfo.version` in MCP `initialize` requests (strict servers such as
 * hosted Power BI MCP reject empty version strings).
 */
export function twinCopilotClientInfo(
  override?: Partial<TwinCopilotClientInfo>,
  defaultVersion: string = twinMainVersion(),
): TwinCopilotClientInfo {
  const applicationName = typeof override?.applicationName === 'string' && override.applicationName.trim()
    ? override.applicationName.trim()
    : TWIN_COPILOT_APPLICATION_NAME;
  const fallbackVersion = normalizeApplicationVersion(defaultVersion);
  const applicationVersion = override?.applicationVersion !== undefined
    ? normalizeApplicationVersion(override.applicationVersion, fallbackVersion)
    : fallbackVersion;
  return {
    ...(override?.integrationName ? { integrationName: override.integrationName } : {}),
    ...(override?.integrationVersion ? { integrationVersion: override.integrationVersion } : {}),
    applicationName,
    applicationVersion,
  };
}
