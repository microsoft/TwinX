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

/** twin-main's package version (e.g. "0.3.4"), or "0.0.0" if unreadable. */
export function twinMainVersion(): string {
  if (cached !== null) return cached;
  try {
    const root = findTwinMainRoot();
    if (root) {
      const pj = JSON.parse(readFileSync(join(root, 'package.json'), 'utf8')) as { version?: string };
      cached = pj.version ?? '0.0.0';
      return cached;
    }
  } catch {
    /* best-effort */
  }
  cached = '0.0.0';
  return cached;
}
