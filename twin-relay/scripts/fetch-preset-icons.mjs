// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Stage the FULL Microsoft Fluent Emoji set under twin-relay/public/preset-icons/.
// Run once locally and commit the result; the relay never fetches at runtime.
//
//   node scripts/fetch-preset-icons.mjs            # full set (~1.6k icons)
//   node scripts/fetch-preset-icons.mjs --featured # only the curated 16
//
// The 16 curated icons are marked `featured: true` and rendered first in the
// portal picker (the default grid); every other emoji is `featured: false` and
// lives in the collapsible "More icons" section.
//
// For each icon we save FOUR files (3 ship-ready + 1 vector source):
//   <slug>/color-192.png     — 192×192 on white, 8-bit palette. Teams color icon.
//   <slug>/color-thumb.png   — 64×64 transparent, 8-bit palette. Picker grid thumb.
//   <slug>/outline.svg       — Fluent "High Contrast" SVG, dark fills → white.
//   <slug>/outline-32.png    — 32×32 white-on-transparent. Teams outline spec.
//
// (We intentionally do NOT keep the 320×320 color source — it is never served,
//  and at ~1.6k icons it would roughly double the committed footprint.)
//
// Also writes preset-icons/manifest.json:
//   [{ slug, label, emoji, featured }, ...]   (featured first, then A→Z)
//
// Source: https://github.com/microsoft/fluentui-emoji (MIT licensed).
// Bytes are pulled through the authenticated GitHub git-blobs API (resolved
// from one recursive tree call) so we never hit raw.githubusercontent rate
// limits. A token is taken from $GITHUB_TOKEN or `gh auth token`.

import { mkdir, writeFile, rm } from 'node:fs/promises';
import { join, dirname } from 'node:path';
import { fileURLToPath } from 'node:url';
import { execSync } from 'node:child_process';
import sharp from 'sharp';

const __dirname = dirname(fileURLToPath(import.meta.url));
const ROOT = dirname(__dirname);
const OUT_DIR = join(ROOT, 'public', 'preset-icons');

const REPO = 'microsoft/fluentui-emoji';
const FEATURED_ONLY = process.argv.includes('--featured');
const CONCURRENCY = 10;

// Curated featured set. `dir` is the Fluent Emoji asset folder name (used to
// match the folder coming back from the tree); `emoji` is the glyph we show in
// the picker's selected-label. `slug` pins the URL-safe id so existing bots
// that already stored one of these slugs keep resolving.
const FEATURED = [
  { dir: 'Robot',        slug: 'robot',         emoji: '🤖' },
  { dir: 'Brain',        slug: 'brain',         emoji: '🧠' },
  { dir: 'Sparkles',     slug: 'sparkles',      emoji: '✨' },
  { dir: 'High voltage', slug: 'high-voltage',  emoji: '⚡' },
  { dir: 'Crystal ball', slug: 'crystal-ball',  emoji: '🔮' },
  { dir: 'Rocket',       slug: 'rocket',        emoji: '🚀' },
  { dir: 'Glowing star', slug: 'glowing-star',  emoji: '🌟' },
  { dir: 'Light bulb',   slug: 'light-bulb',    emoji: '💡' },
  { dir: 'Owl',          slug: 'owl',           emoji: '🦉' },
  { dir: 'Fox',          slug: 'fox',           emoji: '🦊' },
  { dir: 'Penguin',      slug: 'penguin',       emoji: '🐧' },
  { dir: 'Magic wand',   slug: 'magic-wand',    emoji: '🪄' },
  { dir: 'Ghost',        slug: 'ghost',         emoji: '👻' },
  { dir: 'Alien',        slug: 'alien',         emoji: '👽' },
  { dir: 'Crescent moon',slug: 'crescent-moon', emoji: '🌙' },
  { dir: 'Sun',          slug: 'sun',           emoji: '☀️' },
];
const FEATURED_BY_DIR = new Map(FEATURED.map((f) => [f.dir, f]));

function ghToken() {
  if (process.env.GITHUB_TOKEN) return process.env.GITHUB_TOKEN.trim();
  try {
    return execSync('gh auth token', { encoding: 'utf8' }).trim();
  } catch {
    throw new Error('No GitHub token: set $GITHUB_TOKEN or run `gh auth login`.');
  }
}

const TOKEN = ghToken();
const GH_HEADERS = {
  authorization: `Bearer ${TOKEN}`,
  accept: 'application/vnd.github+json',
  'user-agent': 'twin-relay-fetch-preset-icons',
};

async function ghJson(url) {
  const r = await fetch(url, { headers: GH_HEADERS });
  if (!r.ok) throw new Error(`GET ${url} -> ${r.status} ${await r.text()}`);
  return r.json();
}

// Fetch a blob's raw bytes by its git SHA (authenticated; no raw rate limit).
async function blobBytes(sha) {
  const j = await ghJson(`https://api.github.com/repos/${REPO}/git/blobs/${sha}`);
  if (j.encoding !== 'base64') throw new Error(`unexpected blob encoding ${j.encoding}`);
  return Buffer.from(j.content, 'base64');
}

function slugify(name) {
  let s = name
    .toLowerCase()
    .replace(/['’`]/g, '')
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-+|-+$/g, '');
  if (s.length > 40) s = s.slice(0, 40).replace(/-+$/g, '');
  return s || 'icon';
}

function invertSvgToWhite(svg) {
  // Fluent high-contrast SVGs paint dark (#212121 / black / #000). Swap to white
  // and drop fill="none"/"transparent" so it doesn't suppress our paths. Result:
  // a clean white-on-transparent silhouette for the Teams left-rail outline icon.
  return svg
    .replace(/fill="(?:none|transparent)"/gi, '')
    .replace(/fill="#?(?:000|000000|212121|black)"/gi, 'fill="#ffffff"');
}

async function resizePng(buf, size, bgHex) {
  let pipe = sharp(buf).resize(size, size, {
    fit: 'contain',
    background: { r: 0, g: 0, b: 0, alpha: 0 },
  });
  if (bgHex) pipe = pipe.flatten({ background: bgHex });
  // Palette-quantize (8-bit) to shrink the committed/deployed footprint. These
  // are flat 3D emoji, so a 256-colour palette is visually indistinguishable but
  // ~4× smaller than truecolor PNG. Teams accepts palette PNGs fine.
  return pipe.png({ palette: true, quality: 80, effort: 9, compressionLevel: 9 }).toBuffer();
}

async function rasterizeSvg(svgString, size) {
  return sharp(Buffer.from(svgString, 'utf8'), { density: 384 })
    .resize(size, size, { fit: 'contain', background: { r: 0, g: 0, b: 0, alpha: 0 } })
    .png({ compressionLevel: 9 })
    .toBuffer();
}

/**
 * Walk the recursive git tree and build one work item per emoji folder.
 * Prefers the base 3D/High-Contrast assets; for skin-tone emoji (which have no
 * base variant) it falls back to the Default skin-tone assets. Returns
 * { name, slug, featured, emoji, pngSha, svgSha }.
 */
function buildWorklist(tree) {
  const byPath = new Map();
  for (const t of tree) if (t.type === 'blob') byPath.set(t.path, t.sha);

  // Folders that own a metadata.json are the canonical emoji list.
  const folders = [];
  for (const p of byPath.keys()) {
    const m = /^assets\/([^/]+)\/metadata\.json$/.exec(p);
    if (m) folders.push(m[1]);
  }
  folders.sort((a, b) => a.localeCompare(b));

  const usedSlugs = new Set();
  const items = [];
  for (const name of folders) {
    // Find the 3D PNG + High-Contrast SVG: base first, then Default skin-tone.
    let pngBase = null;
    let pngDefault = null;
    let svgBase = null;
    let svgDefault = null;
    for (const p of byPath.keys()) {
      if (!p.startsWith(`assets/${name}/`)) continue;
      if (/\/3D\/[^/]+_3d\.png$/.test(p)) pngBase = pngBase || p;
      else if (/\/Default\/3D\/[^/]+\.png$/.test(p)) pngDefault = pngDefault || p;
      if (/\/High Contrast\/[^/]+_high_contrast\.svg$/.test(p)) svgBase = svgBase || p;
      else if (/\/Default\/High Contrast\/[^/]+\.svg$/.test(p)) svgDefault = svgDefault || p;
    }
    const pngPath = pngBase || pngDefault;
    const svgPath = svgBase || svgDefault;
    if (!pngPath) continue; // no usable color art

    const feat = FEATURED_BY_DIR.get(name);
    let slug = feat ? feat.slug : slugify(name);
    if (usedSlugs.has(slug)) {
      let n = 2;
      const base = slug.length > 37 ? slug.slice(0, 37) : slug;
      while (usedSlugs.has(`${base}-${n}`)) n++;
      slug = `${base}-${n}`;
    }
    usedSlugs.add(slug);

    items.push({
      name,
      slug,
      featured: Boolean(feat),
      emoji: feat ? feat.emoji : '',
      group: '',
      pngSha: byPath.get(pngPath),
      svgSha: svgPath ? byPath.get(svgPath) : null,
      metaSha: byPath.get(`assets/${name}/metadata.json`) || null,
    });
  }

  // Featured first (in the curated order), then everything else A→Z.
  const featuredOrder = new Map(FEATURED.map((f, i) => [f.slug, i]));
  items.sort((a, b) => {
    if (a.featured && b.featured) return featuredOrder.get(a.slug) - featuredOrder.get(b.slug);
    if (a.featured) return -1;
    if (b.featured) return 1;
    return a.name.localeCompare(b.name);
  });
  return items;
}

async function processItem(item) {
  const presetDir = join(OUT_DIR, item.slug);
  await mkdir(presetDir, { recursive: true });

  // Best-effort: read the emoji's official Fluent group (e.g. "Animals & Nature")
  // so the picker can offer a category filter. Never fatal.
  if (item.metaSha) {
    try {
      const meta = JSON.parse((await blobBytes(item.metaSha)).toString('utf8'));
      if (meta && typeof meta.group === 'string') item.group = meta.group;
    } catch {
      /* leave group empty */
    }
  }

  const colorSource = await blobBytes(item.pngSha);
  const color192 = await resizePng(colorSource, 192, '#ffffff');
  await writeFile(join(presetDir, 'color-192.png'), color192);
  const colorThumb = await resizePng(colorSource, 64, null);
  await writeFile(join(presetDir, 'color-thumb.png'), colorThumb);

  if (item.svgSha) {
    const svgRaw = (await blobBytes(item.svgSha)).toString('utf8');
    const svg = invertSvgToWhite(svgRaw);
    await writeFile(join(presetDir, 'outline.svg'), svg, 'utf8');
    const outline32 = await rasterizeSvg(svg, 32);
    await writeFile(join(presetDir, 'outline-32.png'), outline32);
  } else {
    // No high-contrast art: derive a flat white silhouette from the color png so
    // the Teams outline icon is never empty.
    const outline32 = await sharp(colorSource)
      .resize(32, 32, { fit: 'contain', background: { r: 0, g: 0, b: 0, alpha: 0 } })
      .threshold(8) // alpha→white mask
      .png({ compressionLevel: 9 })
      .toBuffer();
    await writeFile(join(presetDir, 'outline-32.png'), outline32);
  }
}

// Simple bounded-concurrency map with retry.
async function runPool(items, worker) {
  let i = 0;
  let done = 0;
  const failures = [];
  async function next() {
    while (i < items.length) {
      const idx = i++;
      const item = items[idx];
      let attempt = 0;
      for (;;) {
        try {
          await worker(item);
          break;
        } catch (err) {
          attempt++;
          if (attempt >= 3) {
            failures.push({ slug: item.slug, error: err.message });
            console.warn(`FAIL ${item.slug}: ${err.message}`);
            break;
          }
          await new Promise((r) => setTimeout(r, 300 * attempt));
        }
      }
      done++;
      if (done % 50 === 0 || done === items.length) {
        console.log(`  ${done}/${items.length} icons…`);
      }
    }
  }
  await Promise.all(Array.from({ length: CONCURRENCY }, next));
  return failures;
}

async function main() {
  console.log(`Fetching git tree for ${REPO}…`);
  const tree = await ghJson(
    `https://api.github.com/repos/${REPO}/git/trees/main?recursive=1`,
  );
  if (tree.truncated) throw new Error('git tree truncated — cannot enumerate full set');

  let items = buildWorklist(tree.tree);
  if (FEATURED_ONLY) items = items.filter((it) => it.featured);
  console.log(`Planned ${items.length} icons (${items.filter((i) => i.featured).length} featured).`);

  await rm(OUT_DIR, { recursive: true, force: true });
  await mkdir(OUT_DIR, { recursive: true });

  const failures = await runPool(items, processItem);

  const ok = items.filter((it) => !failures.some((f) => f.slug === it.slug));
  const manifest = ok.map(({ slug, name, emoji, featured, group }) => ({
    slug,
    label: name,
    emoji,
    featured,
    group,
  }));
  await writeFile(join(OUT_DIR, 'manifest.json'), JSON.stringify(manifest, null, 2));

  console.log(`\nWrote ${ok.length}/${items.length} presets to ${OUT_DIR}`);
  if (failures.length) {
    console.log('Failed:', failures.map((f) => f.slug).join(', '));
    process.exit(1);
  }
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
