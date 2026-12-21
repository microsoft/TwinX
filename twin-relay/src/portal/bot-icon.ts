// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Canonical Teams icon resolver shared by manifest ZIPs, portal thumbnails and Azure Bots.

import { existsSync, readFileSync } from 'node:fs';
import { readFile } from 'node:fs/promises';
import { join } from 'node:path';

import type { BotRecord } from '../registry/bots-repo.js';
import { publicDirCandidates } from '../shared/public-dir.js';

const PUBLIC_CANDIDATES = publicDirCandidates(import.meta.url);
const PRESET_SLUG_RE = /^[a-z0-9-]{1,40}$/;

export type TeamsIconKind = 'color' | 'outline';
export type TeamsIconSource = 'preset' | 'row' | 'default-fallback';

export interface ResolvedTeamsIcon {
  bytes: Buffer;
  source: TeamsIconSource;
}

async function loadDefault(name: string): Promise<Buffer> {
  for (const dir of PUBLIC_CANDIDATES) {
    try {
      return await readFile(join(dir, name));
    } catch {
      // Try the next supported dev/bundle layout.
    }
  }
  throw new Error(`default icon ${name} not found in candidates: ${PUBLIC_CANDIDATES.join(', ')}`);
}

function loadPresetSync(slug: string, file: 'color-192.png' | 'outline-32.png'): Buffer | null {
  if (!PRESET_SLUG_RE.test(slug)) return null;
  for (const dir of PUBLIC_CANDIDATES) {
    const path = join(dir, 'preset-icons', slug, file);
    if (!existsSync(path)) continue;
    try {
      return readFileSync(path);
    } catch {
      // Try another valid public layout before falling back.
    }
  }
  return null;
}

/**
 * Resolve the exact icon bytes used by a generated Teams manifest package.
 * Presets outrank uploaded registry bytes; absent or unavailable icons use the
 * existing bundled default.
 */
export async function resolveTeamsIcon(
  bot: Pick<BotRecord, 'presetSlug' | 'iconColor' | 'iconOutline'>,
  kind: TeamsIconKind,
  opts: { fallbackOnly?: boolean } = {},
): Promise<ResolvedTeamsIcon> {
  if (!opts.fallbackOnly && bot.presetSlug) {
    const file = kind === 'color' ? 'color-192.png' : 'outline-32.png';
    const bytes = loadPresetSync(bot.presetSlug, file);
    if (bytes) return { bytes, source: 'preset' };
  }
  if (!opts.fallbackOnly) {
    const bytes = kind === 'color' ? bot.iconColor : bot.iconOutline;
    if (bytes) return { bytes, source: 'row' };
  }
  const filename = kind === 'color' ? 'default-color.png' : 'default-outline.png';
  return { bytes: await loadDefault(filename), source: 'default-fallback' };
}
