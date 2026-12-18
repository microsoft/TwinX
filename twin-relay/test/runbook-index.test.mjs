import assert from 'node:assert/strict';
import { existsSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import test from 'node:test';

const repoRoot = resolve(import.meta.dirname, '..', '..');
const runbookPath = resolve(import.meta.dirname, '..', 'RUNBOOK.md');

/** GitHub-compatible Markdown heading slugifier (handles duplicate headings). */
function extractHeadingSlugs(markdown) {
  const slugs = new Set();
  const counts = new Map();
  let inFence = false;
  for (const rawLine of markdown.split(/\r?\n/)) {
    const trimmed = rawLine.trim();
    if (/^(`{3,}|~{3,})/.test(trimmed)) {
      inFence = !inFence;
      continue;
    }
    if (inFence) continue;
    const m = rawLine.match(/^#{1,6}\s+(.+?)\s*#*\s*$/);
    if (!m) continue;
    const base = m[1]
      .replace(/\[([^\]]+)\]\([^)]*\)/g, '$1')
      .replace(/`([^`]+)`/g, '$1')
      .toLowerCase()
      .replace(/[^\p{L}\p{N}\s_-]/gu, '')
      .trim()
      .replace(/\s/g, '-');
    const seen = counts.get(base) ?? 0;
    counts.set(base, seen + 1);
    slugs.add(seen === 0 ? base : `${base}-${seen}`);
  }
  return slugs;
}

test('twin-relay/RUNBOOK.md includes Quick Index, Table of Contents, and valid internal anchors', () => {
  const md = readFileSync(runbookPath, 'utf8');
  assert.match(md, /^## Common Admin Tasks & Troubleshooting Quick Index$/m);
  assert.match(md, /^## Table of Contents$/m);

  const headings = extractHeadingSlugs(md);
  let inFence = false;
  const broken = [];
  let linkCount = 0;

  for (const line of md.split(/\r?\n/)) {
    if (/^(`{3,}|~{3,})/.test(line.trim())) {
      inFence = !inFence;
      continue;
    }
    if (inFence) continue;
    for (const m of line.matchAll(/\[[^\]]+\]\(#([^)]+)\)/g)) {
      linkCount++;
      const target = m[1];
      if (!headings.has(target)) broken.push(target);
    }
  }

  assert.ok(linkCount >= 25, `Expected at least 25 index links in RUNBOOK.md, found ${linkCount}`);
  assert.deepEqual(broken, [], `Broken internal anchor links in RUNBOOK.md: ${broken.join(', ')}`);
});

test('core package.json descriptions use consistent TwinX terminology and README preview images exist', () => {
  for (const rel of ['twin-main/package.json', 'twin-relay/package.json', 'twin-identity-provider/package.json']) {
    const pkg = JSON.parse(readFileSync(resolve(repoRoot, rel), 'utf8'));
    assert.equal(typeof pkg.description, 'string', `${rel} must define description`);
    assert.match(pkg.description, /\bTwinX\b/, `${rel} description should reference TwinX`);
  }

  const readme = readFileSync(resolve(repoRoot, 'README.md'), 'utf8');
  const imgPaths = [
    ...Array.from(readme.matchAll(/!\[[^\]]*\]\((docs\/images\/[^)]+)\)/g), m => m[1]),
    ...Array.from(readme.matchAll(/src="(docs\/images\/[^"]+)"/g), m => m[1]),
  ];
  assert.ok(imgPaths.length >= 3, `Expected at least 3 README preview images, found ${imgPaths.length}`);
  for (const rel of imgPaths) {
    assert.equal(existsSync(resolve(repoRoot, rel)), true, `Missing README preview image: ${rel}`);
  }
});
