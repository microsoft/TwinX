// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import {
  cpSync,
  existsSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import express from 'express';
import {
  computeAssetHash,
  copyStaticSource,
  finalizeStaticAssets,
  verifyStaticAssets,
} from '../scripts/static-assets.mjs';
import { mountStaticUi } from '../dist/web/server.js';

const staticDir = join(import.meta.dirname, '..', 'dist', 'web', 'static');

test('asset hash changes when any static asset changes but ignores index binding', () => {
  const copy = mkdtempSync(join(tmpdir(), 'twin-static-hash-'));
  try {
    cpSync(staticDir, copy, { recursive: true });
    const original = computeAssetHash(copy);
    writeFileSync(join(copy, 'app.js'), `${readFileSync(join(copy, 'app.js'), 'utf8')}\n`);
    assert.notEqual(computeAssetHash(copy), original);

    writeFileSync(join(copy, 'app.js'), readFileSync(join(staticDir, 'app.js')));
    writeFileSync(join(copy, 'index.html'), '<p>different binding</p>');
    assert.equal(computeAssetHash(copy), original);
  } finally {
    rmSync(copy, { recursive: true, force: true });
  }
});

test('finalization snapshots bytes before switching index and manifest', () => {
  const copy = mkdtempSync(join(tmpdir(), 'twin-static-finalize-'));
  try {
    cpSync(staticDir, copy, { recursive: true });
    const before = verifyStaticAssets(copy);
    const oldApp = readFileSync(join(before.snapshotDir, 'app.js'));

    writeFileSync(join(copy, 'app.js'), `${readFileSync(join(copy, 'app.js'), 'utf8')}\n`);
    assert.deepEqual(readFileSync(join(before.snapshotDir, 'app.js')), oldApp);
    assert.equal(verifyStaticAssets(copy).assetHash, before.assetHash);

    const afterHash = finalizeStaticAssets(copy);
    assert.notEqual(afterHash, before.assetHash);
    assert.equal(verifyStaticAssets(copy).assetHash, afterHash);
    assert.equal(
      readFileSync(join(copy, '_static', afterHash, 'app.js'), 'utf8'),
      readFileSync(join(copy, 'app.js'), 'utf8'),
    );
  } finally {
    rmSync(copy, { recursive: true, force: true });
  }
});

test('verification fails closed for absent or tampered immutable snapshots', () => {
  const copy = mkdtempSync(join(tmpdir(), 'twin-static-invalid-'));
  try {
    cpSync(staticDir, copy, { recursive: true });
    const { snapshotDir } = verifyStaticAssets(copy);
    writeFileSync(join(snapshotDir, 'app.js'), 'tampered');
    assert.throws(() => verifyStaticAssets(copy), /does not match/);

    cpSync(staticDir, copy, { recursive: true, force: true });
    rmSync(join(copy, 'asset-manifest.json'));
    assert.throws(() => verifyStaticAssets(copy), /manifest\/index missing/);
  } finally {
    rmSync(copy, { recursive: true, force: true });
  }
});

test('copy-static removes obsolete root assets without touching generated trees or live HTML', () => {
  const root = mkdtempSync(join(tmpdir(), 'twin-static-copy-'));
  const src = join(root, 'src');
  const dst = join(root, 'dst');
  try {
    mkdirSync(src);
    mkdirSync(join(dst, 'conv'), { recursive: true });
    mkdirSync(join(dst, 'editor'), { recursive: true });
    mkdirSync(join(dst, 'monaco'), { recursive: true });
    mkdirSync(join(dst, '_static', 'old'), { recursive: true });
    writeFileSync(join(src, 'app.js'), 'new app');
    writeFileSync(join(src, 'index.html'), 'source index');
    writeFileSync(join(dst, 'index.html'), 'live index');
    writeFileSync(join(dst, 'obsolete.js'), 'old');
    writeFileSync(join(dst, 'conv', 'main.js'), 'generated');
    writeFileSync(join(dst, 'editor', 'main.js'), 'obsolete ESM editor');
    writeFileSync(join(dst, 'monaco', 'loader.js'), 'bundled AMD loader');

    copyStaticSource(src, dst);

    assert.equal(readFileSync(join(dst, 'app.js'), 'utf8'), 'new app');
    assert.equal(readFileSync(join(dst, 'index.html'), 'utf8'), 'live index');
    assert.equal(existsSync(join(dst, 'obsolete.js')), false);
    assert.equal(existsSync(join(dst, 'conv', 'main.js')), true);
    assert.equal(existsSync(join(dst, 'editor')), false);
    assert.equal(readFileSync(join(dst, 'monaco', 'loader.js'), 'utf8'), 'bundled AMD loader');
    assert.equal(existsSync(join(dst, '_static', 'old')), true);
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
});

test('hash binding versions eager app dependencies without preloading editor or island', () => {
  const { assetHash } = verifyStaticAssets(staticDir);
  const html = readFileSync(join(staticDir, 'index.html'), 'utf8');
  const preloads = [...html.matchAll(/<link rel="modulepreload" href="([^"]+)"/g)].map((match) => match[1]);
  assert.deepEqual(preloads, ['external-links', 'presentation', 'dialogs', 'network-diagnostics', 'conversation-commands', 'model-catalog']
    .map((name) => `_static/${assetHash}/${name}.js`));
  assert.ok(preloads.every((url) => !/(?:editor|monaco|conv)\//.test(url)));
  const themeScript = `<script src="_static/${assetHash}/theme.js"></script>`;
  assert.ok(html.includes(themeScript));
  assert.ok(html.indexOf(themeScript) < html.indexOf('</head>'), 'saved appearance applies before the body can paint');
});

test('layout-contract fixture is kept out of shipped runtime static output', async () => {
  assert.equal(existsSync(join(staticDir, 'conv-layout-fixture.html')), false);
  assert.equal(existsSync(join(staticDir, 'conv', 'fixture.js')), false);

  const app = express();
  assert.equal(mountStaticUi(app, () => {}), true);
  const server = await new Promise((resolve) => {
    const s = app.listen(0, '127.0.0.1', () => resolve(s));
  });
  try {
    const base = `http://127.0.0.1:${server.address().port}`;
    const htmlRes = await fetch(`${base}/conv-layout-fixture.html`);
    assert.equal(htmlRes.status, 404);
    await htmlRes.arrayBuffer();

    const fixtureJs = await fetch(`${base}/conv/fixture.js`);
    assert.equal(fixtureJs.status, 404);
    await fixtureJs.arrayBuffer();
  } finally {
    await new Promise((resolve) => { server.close(resolve); server.closeAllConnections(); });
  }

  const fixtureTemplate = readFileSync(
    join(import.meta.dirname, '..', 'frontend', 'src', 'fixtures', 'conv-layout-fixture.html'),
    'utf8',
  );
  assert.match(fixtureTemplate, /twin-fixture-root/);
  assert.match(fixtureTemplate, /conv\/fixture\.js/);
});
