// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { readdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join, relative, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

export const PUBLIC_REGISTRY_PREFIX = 'https://registry.npmjs.org/';

const UPSTREAM_MIRROR_PATTERNS = [
  /^https:\/\/[^/]+\.pkgs\.visualstudio\.com\/.+\/npm\/registry\/((?:@[^/]+\/)?[^/]+\/-\/[^/]+\.tgz)$/,
  /^https:\/\/pkgs\.dev\.azure\.com\/.+\/npm\/registry\/((?:@[^/]+\/)?[^/]+\/-\/[^/]+\.tgz)$/,
  /^https:\/\/packagefeedproxy\.microsoft\.io\/npm\/((?:@[^/]+\/)?[^/]+\/-\/[^/]+\.tgz)$/,
];

const IGNORED_DIRS = new Set([
  '.git',
  '.worktrees',
  'node_modules',
  'dist',
  'dist-deploy',
  'package-staging',
]);

export function normalizeResolvedUrl(url) {
  if (typeof url !== 'string' || !url) return { ok: true, changed: false, url };
  if (url.startsWith(PUBLIC_REGISTRY_PREFIX)) return { ok: true, changed: false, url };
  for (const pattern of UPSTREAM_MIRROR_PATTERNS) {
    const match = pattern.exec(url);
    if (!match) continue;
    const pkgPath = match[1];
    if (pkgPath.includes('..') || /[?#\s]/.test(pkgPath)) {
      return { ok: false, changed: false, url };
    }
    return { ok: true, changed: true, url: `${PUBLIC_REGISTRY_PREFIX}${pkgPath}` };
  }
  return { ok: false, changed: false, url };
}

export function findLockfiles(rootDir) {
  const results = [];
  function walk(dir) {
    const entries = readdirSync(dir, { withFileTypes: true }).sort((a, b) => a.name.localeCompare(b.name));
    for (const entry of entries) {
      const fullPath = join(dir, entry.name);
      if (entry.isDirectory()) {
        if (IGNORED_DIRS.has(entry.name) || entry.name.startsWith('.bundle-')) continue;
        walk(fullPath);
      } else if (entry.isFile() && entry.name === 'package-lock.json') {
        results.push(fullPath);
      }
    }
  }
  walk(resolve(rootDir));
  return results;
}

function visitLockEntries(doc, onEntry) {
  if (doc.packages && typeof doc.packages === 'object') {
    for (const [key, entry] of Object.entries(doc.packages)) {
      if (entry && typeof entry === 'object' && typeof entry.resolved === 'string') {
        onEntry(key || '(root)', entry);
      }
    }
  }
  function walkLegacy(deps, prefix = '') {
    if (!deps || typeof deps !== 'object') return;
    for (const [name, entry] of Object.entries(deps)) {
      if (!entry || typeof entry !== 'object') continue;
      const key = prefix ? `${prefix}>${name}` : name;
      if (typeof entry.resolved === 'string') onEntry(key, entry);
      if (entry.dependencies) walkLegacy(entry.dependencies, key);
    }
  }
  if (doc.dependencies) walkLegacy(doc.dependencies);
}

export function processLockfiles(rootDir, { fix = false } = {}) {
  const absRoot = resolve(rootDir);
  const lockfiles = findLockfiles(absRoot);
  const violations = [];
  const unrewritable = [];
  let filesUpdated = 0;
  let rewrittenCount = 0;

  for (const filePath of lockfiles) {
    const relPath = relative(absRoot, filePath).replaceAll('\\', '/');
    const raw = readFileSync(filePath, 'utf8');
    const eol = raw.includes('\r\n') ? '\r\n' : '\n';
    const doc = JSON.parse(raw);
    let fileChanged = false;

    visitLockEntries(doc, (key, entry) => {
      if (entry.resolved.startsWith(PUBLIC_REGISTRY_PREFIX)) return;
      const result = normalizeResolvedUrl(entry.resolved);
      if (!fix) {
        violations.push({ file: relPath, key, resolved: entry.resolved, rewritable: result.ok });
        return;
      }
      if (result.ok && result.changed) {
        entry.resolved = result.url;
        fileChanged = true;
        rewrittenCount += 1;
      } else {
        unrewritable.push({ file: relPath, key, resolved: entry.resolved });
      }
    });

    if (fix && fileChanged) {
      const formatted = `${JSON.stringify(doc, null, 2)}\n`;
      writeFileSync(filePath, eol === '\r\n' ? formatted.replaceAll('\n', '\r\n') : formatted, 'utf8');
      filesUpdated += 1;
    }
  }

  return {
    filesChecked: lockfiles.length,
    filesUpdated,
    rewrittenCount,
    violations,
    unrewritable,
  };
}

function parseCliArgs(argv) {
  let fix = false;
  let rootDir = resolve(fileURLToPath(new URL('..', import.meta.url)));
  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i];
    if (arg === '--fix') fix = true;
    else if (arg === '--check') fix = false;
    else if (arg === '--root' && argv[i + 1]) {
      rootDir = resolve(argv[i + 1]);
      i += 1;
    } else {
      throw new Error(`Unknown argument: ${arg}. Usage: node scripts/public-lockfiles.mjs [--check|--fix] [--root <dir>]`);
    }
  }
  return { fix, rootDir };
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  try {
    const { fix, rootDir } = parseCliArgs(process.argv.slice(2));
    const report = processLockfiles(rootDir, { fix });
    if (fix) {
      console.log(
        `Normalized ${report.rewrittenCount} resolved URL(s) across ${report.filesUpdated}/${report.filesChecked} lockfile(s).`,
      );
      if (report.unrewritable.length > 0) {
        console.error(`Found ${report.unrewritable.length} non-public resolved URL(s) that cannot be safely rewritten:`);
        for (const item of report.unrewritable.slice(0, 20)) {
          console.error(`  - ${item.file} [${item.key}]: ${item.resolved}`);
        }
        process.exit(1);
      }
    } else if (report.violations.length > 0) {
      console.error(
        `Found ${report.violations.length} non-public resolved URL(s) across ${report.filesChecked} lockfile(s):`,
      );
      for (const item of report.violations.slice(0, 20)) {
        console.error(`  - ${item.file} [${item.key}]: ${item.resolved}`);
      }
      if (report.violations.length > 20) {
        console.error(`  ... and ${report.violations.length - 20} more.`);
      }
      console.error('Run `node scripts/public-lockfiles.mjs --fix` to normalize corporate upstream mirror URLs to https://registry.npmjs.org/.');
      process.exit(1);
    } else {
      console.log(`All ${report.filesChecked} package-lock.json file(s) use public ${PUBLIC_REGISTRY_PREFIX} only.`);
    }
  } catch (error) {
    console.error(error instanceof Error ? error.message : String(error));
    process.exit(1);
  }
}
