// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Resolve the base `public/` directory across every build layout. The relay is
// consumed three ways, each with a different depth from the module to `public/`:
//
//   - esbuild single-file bundle (dist/index.js):   dist/public       -> <dir>/public
//   - tsc build (dist/portal/routes.js, nested):    dist/public       -> <dir>/../public
//   - dev via tsx (src/portal/routes.ts):           twin-relay/public -> <dir>/../../public
//
// Before bundling, every call site hard-coded the tsc/dev depths (`../public`
// / `../../public`). The bundle flattens all modules into dist/index.js, so
// `import.meta.url` points at the dist root and those relative depths miss.
// Centralize the candidate list here and prefer the flat (bundle) location.

import { existsSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

/** Ordered candidate `public/` dirs for the calling module's `import.meta.url`. */
export function publicDirCandidates(metaUrl: string): string[] {
  const dir = dirname(fileURLToPath(metaUrl));
  return [
    join(dir, 'public'), // esbuild single-file bundle: dist/index.js -> dist/public
    join(dir, '..', 'public'), // tsc: dist/portal/*.js -> dist/public
    join(dir, '..', '..', 'public'), // dev tsx: src/portal/*.ts -> twin-relay/public
  ];
}

/** First existing `public/` dir; falls back to the last candidate if none exist. */
export function resolvePublicDir(metaUrl: string): string {
  const candidates = publicDirCandidates(metaUrl);
  return candidates.find((c) => existsSync(c)) ?? candidates[candidates.length - 1];
}

/**
 * The WRITABLE public overlay — where hotpush.ps1 lands live updates (agent
 * bundle, install scripts, handbook content) between deploys. It lives
 * OUTSIDE wwwroot because under WEBSITE_RUN_FROM_PACKAGE wwwroot is a read-only
 * mount; /home/data is the persistent writable volume on App Service. Falls back
 * to <cwd>/data/public for local dev. Override with TWIN_OVERLAY_PUBLIC_DIR.
 */
export function overlayPublicDir(): string {
  const override = process.env.TWIN_OVERLAY_PUBLIC_DIR;
  if (override && override.length > 0) return override;
  return process.env.RUNNING_ON_AZURE === '1'
    ? '/home/data/public'
    : join(process.cwd(), 'data', 'public');
}

/**
 * Resolve a public asset preferring the writable overlay (hotpush target), then
 * the copy baked into the deploy package (read-only under RFP). Returns the first
 * existing absolute path, or null. Use for hotpush-updatable assets (agent
 * bundle and install scripts) — NOT for deploy-only static
 * (preset-icons, media), which resolve straight from the bundled dir.
 */
export function resolvePublicAsset(metaUrl: string, ...segments: string[]): string | null {
  const overlay = join(overlayPublicDir(), ...segments);
  if (existsSync(overlay)) return overlay;
  const bundled = join(resolvePublicDir(metaUrl), ...segments);
  return existsSync(bundled) ? bundled : null;
}
