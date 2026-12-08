import { createHash, randomUUID } from 'node:crypto';
import {
  cpSync,
  existsSync,
  mkdirSync,
  readFileSync,
  readdirSync,
  renameSync,
  rmSync,
  writeFileSync,
} from 'node:fs';
import { dirname, join, relative, sep } from 'node:path';

export const STATIC_MANIFEST = 'asset-manifest.json';
export const STATIC_SNAPSHOTS_DIR = '_static';

function assetFiles(staticDir) {
  return readdirSync(staticDir, { recursive: true, withFileTypes: true })
    .filter((entry) => entry.isFile())
    .map((entry) => join(entry.parentPath, entry.name))
    .filter((file) => {
      const name = relative(staticDir, file).split(sep).join('/');
      return !name.endsWith('.html')
        && name !== STATIC_MANIFEST
        && !name.startsWith(`${STATIC_SNAPSHOTS_DIR}/`);
    })
    .sort();
}

export function computeAssetHash(staticDir) {
  const hash = createHash('sha256');
  for (const file of assetFiles(staticDir)) {
    hash.update(relative(staticDir, file).split(sep).join('/'));
    hash.update('\0');
    hash.update(readFileSync(file));
    hash.update('\0');
  }
  return hash.digest('hex').slice(0, 16);
}

function writeAtomic(file, contents) {
  const tmp = `${file}.${process.pid}.${randomUUID()}.tmp`;
  writeFileSync(tmp, contents);
  renameSync(tmp, file);
}

function assertRequiredAssets(staticDir) {
  for (const file of [
    'app.js',
    'theme.js',
    'external-links.js',
    'settings-navigation.js',
    'bot-identity.js',
    'presentation.js',
    'network-diagnostics.js',
    'styles-base.css',
    'styles-shell.css',
    'styles-pages.css',
    'conv/main.js',
    'monaco/vs/loader.js',
    'monaco/vs/editor/editor.main.js',
    'monaco/vs/base/worker/workerMain.js',
    'monaco/vs/base/browser/ui/codicons/codicon/codicon.ttf',
  ]) {
    if (!existsSync(join(staticDir, file))) {
      throw new Error(`required static asset missing: ${file}`);
    }
  }
}

function snapshotAssets(staticDir, assetHash) {
  const snapshotsDir = join(staticDir, STATIC_SNAPSHOTS_DIR);
  mkdirSync(snapshotsDir, { recursive: true });
  const finalDir = join(snapshotsDir, assetHash);
  if (existsSync(finalDir)) {
    if (computeAssetHash(finalDir) !== assetHash) {
      throw new Error(`immutable static snapshot is corrupt: ${finalDir}`);
    }
    return finalDir;
  }

  const tmpDir = join(snapshotsDir, `.tmp-${process.pid}-${randomUUID()}`);
  for (const file of assetFiles(staticDir)) {
    const dest = join(tmpDir, relative(staticDir, file));
    mkdirSync(dirname(dest), { recursive: true });
    cpSync(file, dest, { recursive: false });
  }
  if (computeAssetHash(tmpDir) !== assetHash) {
    rmSync(tmpDir, { recursive: true, force: true });
    throw new Error('static tree changed while its immutable snapshot was being created');
  }
  renameSync(tmpDir, finalDir);
  return finalDir;
}

export function verifyStaticAssets(staticDir) {
  const manifestPath = join(staticDir, STATIC_MANIFEST);
  const indexPath = join(staticDir, 'index.html');
  if (!existsSync(manifestPath) || !existsSync(indexPath)) {
    throw new Error(`static manifest/index missing in ${staticDir}`);
  }
  const manifest = JSON.parse(readFileSync(manifestPath, 'utf8'));
  const assetHash = manifest?.assetHash;
  if (typeof assetHash !== 'string' || !/^[a-f0-9]{16}$/.test(assetHash)) {
    throw new Error(`invalid static asset hash in ${manifestPath}`);
  }
  const snapshotDir = join(staticDir, STATIC_SNAPSHOTS_DIR, assetHash);
  if (!existsSync(snapshotDir) || computeAssetHash(snapshotDir) !== assetHash) {
    throw new Error(`static snapshot does not match manifest hash ${assetHash}`);
  }
  const html = readFileSync(indexPath, 'utf8');
  for (const reference of [
    `_static/${assetHash}/app.js`,
    `_static/${assetHash}/theme.js`,
    `_static/${assetHash}/styles-base.css`,
    `_static/${assetHash}/presentation.js`,
    `window.__twinStaticUrl('monaco/vs/loader.js')`,
    `window.__twinStaticBase = '/_static/${assetHash}'`,
    `window.__twinStaticUrl('monaco/vs')`,
  ]) {
    if (!html.includes(reference)) {
      throw new Error(`index.html is not bound to ${reference}`);
    }
  }
  return { assetHash, snapshotDir };
}

export function finalizeStaticAssets(staticDir, indexTemplate = join(staticDir, 'index.html')) {
  if (!existsSync(indexTemplate)) return null;
  assertRequiredAssets(staticDir);

  const assetHash = computeAssetHash(staticDir);
  snapshotAssets(staticDir, assetHash);
  const base = `_static/${assetHash}`;
  const rewriteReferences = (source) => source
    .replace(
      /(href=")(?:_static\/[a-f0-9]{16}\/)?(styles-[^"?]+\.css)(?:\?v=[a-f0-9]+)?(")/g,
      `$1${base}/$2$3`,
    )
    .replace(
      /(src=")(?:_static\/[a-f0-9]{16}\/)?monaco\/vs\/loader\.js(")/g,
      `$1${base}/monaco/vs/loader.js$2`,
    )
    .replace(
      /(paths:\s*\{\s*vs:\s*')(?:_static\/[a-f0-9]{16}\/)?monaco\/vs('\s*\})/g,
      `$1${base}/monaco/vs$2`,
    )
    .replace(
      /(href=")(?:_static\/[a-f0-9]{16}\/)?((?:external-links|presentation|dialogs|network-diagnostics|conversation-commands|model-catalog)\.js)(")/g,
      `$1${base}/$2$3`,
    )
    .replace(
      /(src=")(?:_static\/[a-f0-9]{16}\/)?((?:app|theme)\.js)(?:\?v=[a-f0-9]+)?(")/g,
      `$1${base}/$2$3`,
    )
    .replace(
      /(src=")(?:_static\/[a-f0-9]{16}\/)?conv\/fixture\.js(")/g,
      `$1${base}/conv/fixture.js$2`,
    )
    .replace(
      /window\.__twinStaticBase = '(?:\/_static\/[a-f0-9]{16})?';/,
      `window.__twinStaticBase = '/${base}';`,
    );
  const html = rewriteReferences(readFileSync(indexTemplate, 'utf8'));
  const manifest = `${JSON.stringify({ schema: 1, assetHash }, null, 2)}\n`;
  writeAtomic(join(staticDir, STATIC_MANIFEST), manifest);
  writeAtomic(join(staticDir, 'index.html'), html);
  const fixtureTemplate = join(dirname(indexTemplate), 'conv-layout-fixture.html');
  if (existsSync(fixtureTemplate)) {
    writeAtomic(
      join(staticDir, 'conv-layout-fixture.html'),
      rewriteReferences(readFileSync(fixtureTemplate, 'utf8')),
    );
  }
  verifyStaticAssets(staticDir);
  for (const entry of readdirSync(join(staticDir, STATIC_SNAPSHOTS_DIR), { withFileTypes: true })) {
    if (entry.isDirectory() && !entry.name.startsWith('.tmp-') && entry.name !== assetHash) {
      rmSync(join(staticDir, STATIC_SNAPSHOTS_DIR, entry.name), { recursive: true, force: true });
    }
  }
  for (const entry of readdirSync(join(staticDir, STATIC_SNAPSHOTS_DIR), { withFileTypes: true })) {
    if (entry.name.startsWith('.tmp-')) {
      rmSync(join(staticDir, STATIC_SNAPSHOTS_DIR, entry.name), { recursive: true, force: true });
    }
  }
  return assetHash;
}

export function copyStaticSource(src, dst) {
  const sourceEntries = new Set(readdirSync(src));
  const keep = new Set([
    ...sourceEntries,
    STATIC_MANIFEST,
    STATIC_SNAPSHOTS_DIR,
    'conv',
    'monaco',
  ]);
  for (const entry of readdirSync(dst, { withFileTypes: true })) {
    if (!keep.has(entry.name)) {
      rmSync(join(dst, entry.name), { recursive: true, force: true });
    }
  }
  for (const entry of readdirSync(src, { withFileTypes: true })) {
    if (entry.name.endsWith('.html')) continue;
    cpSync(join(src, entry.name), join(dst, entry.name), { recursive: true });
  }
}

export function pruneStaticRuntime(staticDir) {
  const verified = verifyStaticAssets(staticDir);
  for (const entry of readdirSync(staticDir, { withFileTypes: true })) {
    if (
      entry.name === 'index.html'
      || entry.name.endsWith('.html')
      || entry.name === STATIC_MANIFEST
      || entry.name === STATIC_SNAPSHOTS_DIR
    ) continue;
    rmSync(join(staticDir, entry.name), { recursive: true, force: true });
  }
  verifyStaticAssets(staticDir);
  return verified.assetHash;
}
