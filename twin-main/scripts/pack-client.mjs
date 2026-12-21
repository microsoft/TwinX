// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Package a built `twin-main` checkout into a portable `.zip` archive for
// offline organization-internal sharing and `node dist/index.js upgrade --from`.
//
// Usage:
//   npm run pack:client                       # Cross-platform zip (no node_modules)
//   npm run pack:client -- --with-deps        # Same-platform zip (includes node_modules)
//   npm run pack:client -- --out <file.zip>   # Custom output path

import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readdirSync, readFileSync, statSync, writeFileSync } from 'node:fs';
import { dirname, join, relative, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import JSZip from 'jszip';

const scriptFile = fileURLToPath(import.meta.url);
const defaultPkgRoot = dirname(dirname(scriptFile));

function addDirectoryToZip(zip, rootDir, relDir, { skipNodeModulesBinSymlinks = false } = {}) {
  const absDir = join(rootDir, relDir);
  if (!existsSync(absDir)) return 0;
  let count = 0;
  const walk = (dir) => {
    for (const entry of readdirSync(dir, { withFileTypes: true })) {
      const fullPath = join(dir, entry.name);
      const zipPath = relative(rootDir, fullPath).replaceAll('\\', '/');
      if (entry.isSymbolicLink()) {
        if (skipNodeModulesBinSymlinks && zipPath.startsWith('node_modules/.bin/')) {
          continue;
        }
        throw new Error(`Cannot pack symlink into portable client zip: ${zipPath}`);
      }
      if (entry.isDirectory()) {
        walk(fullPath);
      } else if (entry.isFile()) {
        const st = statSync(fullPath);
        zip.file(zipPath, readFileSync(fullPath), {
          unixPermissions: st.mode & 0o777,
        });
        count++;
      }
    }
  };
  walk(absDir);
  return count;
}

export async function packClient({
  pkgRoot = defaultPkgRoot,
  withDeps = false,
  outPath,
  log = console.log,
} = {}) {
  const absRoot = resolve(pkgRoot);
  const pkgJsonPath = join(absRoot, 'package.json');
  const lockPath = join(absRoot, 'package-lock.json');
  const distIndexPath = join(absRoot, 'dist', 'index.js');

  if (!existsSync(pkgJsonPath)) {
    throw new Error(`package.json not found under ${absRoot}`);
  }
  if (!existsSync(lockPath)) {
    throw new Error(`package-lock.json not found under ${absRoot}`);
  }
  if (!existsSync(distIndexPath)) {
    throw new Error(`dist/index.js not found under ${absRoot}. Run "npm run build" first.`);
  }

  const pkg = JSON.parse(readFileSync(pkgJsonPath, 'utf8'));
  if (pkg.name !== 'twin-main' || typeof pkg.version !== 'string') {
    throw new Error(`Unexpected package.json in ${absRoot}`);
  }

  const zip = new JSZip();
  zip.file('package.json', readFileSync(pkgJsonPath));
  zip.file('package-lock.json', readFileSync(lockPath));

  let fileCount = 2;
  for (const dir of ['dist', 'agents', 'config']) {
    fileCount += addDirectoryToZip(zip, absRoot, dir);
  }

  if (withDeps) {
    const nmDir = join(absRoot, 'node_modules');
    if (!existsSync(nmDir)) {
      throw new Error('node_modules not found. Run "npm ci --omit=dev" (or "npm ci") before packing with --with-deps.');
    }
    fileCount += addDirectoryToZip(zip, absRoot, 'node_modules', { skipNodeModulesBinSymlinks: true });
  }

  const metadata = {
    format: 'twinx-client-zip/v1',
    name: 'twin-main',
    version: pkg.version,
    includesNodeModules: Boolean(withDeps),
    platform: process.platform,
    arch: process.arch,
    nodeVersion: process.versions.node,
    nodeAbi: process.versions.modules,
    builtAt: new Date().toISOString(),
  };
  zip.file('.twinx-package.json', `${JSON.stringify(metadata, null, 2)}\n`);
  fileCount++;

  const targetOut = resolve(
    outPath ?? join(absRoot, '.bundle-out', `twin-main-${pkg.version}${withDeps ? `-${process.platform}-${process.arch}` : ''}.zip`),
  );
  mkdirSync(dirname(targetOut), { recursive: true });

  const buffer = await zip.generateAsync({
    type: 'nodebuffer',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
    platform: process.platform === 'win32' ? 'DOS' : 'UNIX',
  });
  writeFileSync(targetOut, buffer);

  const sha256 = createHash('sha256').update(buffer).digest('hex');
  writeFileSync(`${targetOut}.sha256`, `${sha256}  ${relative(dirname(targetOut), targetOut)}\n`, 'utf8');

  log(`Packed twin-main v${pkg.version} (${fileCount} files, ${(buffer.length / (1024 * 1024)).toFixed(2)} MB)`);
  log(`Output:  ${targetOut}`);
  log(`SHA-256: ${sha256}`);
  log(`Upgrade command for teammates:`);
  log(`  node dist/index.js upgrade --from "${targetOut}" --sha256 ${sha256}`);

  return { outPath: targetOut, sha256, version: pkg.version, fileCount, sizeBytes: buffer.length, metadata };
}

function parseArgs(argv) {
  let withDeps = false;
  let outPath;
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i];
    if (arg === '--with-deps') {
      withDeps = true;
    } else if (arg === '--out') {
      outPath = argv[++i];
      if (!outPath) throw new Error('--out requires a file path.');
    } else if (arg === '-h' || arg === '--help') {
      console.log('Usage: node scripts/pack-client.mjs [--with-deps] [--out <path.zip>]');
      process.exit(0);
    } else {
      throw new Error(`Unknown argument: ${arg}`);
    }
  }
  return { withDeps, outPath };
}

function isMainModule() {
  if (!process.argv[1]) return false;
  const invoked = resolve(process.argv[1]);
  return process.platform === 'win32'
    ? invoked.toLowerCase() === scriptFile.toLowerCase()
    : invoked === scriptFile;
}

if (isMainModule()) {
  const opts = parseArgs(process.argv.slice(2));
  packClient(opts).catch((err) => {
    console.error(err.message);
    process.exitCode = 1;
  });
}
