// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import {
  buildImageAttachmentActivity,
  MAX_IMAGE_INLINE_BYTES,
  resolveImageSource,
  toPublicLocalImageError,
} from '../dist/agent/image-attachment.js';
import { buildMixedCard } from '../dist/agent/markdown-images.js';
import { Orchestrator } from '../dist/agent/orchestrator.js';

test('public image errors hide filesystem codes and Windows, UNC, POSIX and relative paths', () => {
  for (const [code, expected] of [
    ['ENOENT', 'file not found'], ['ENOTDIR', 'file not found'],
    ['EISDIR', 'path is a directory'], ['EACCES', 'permission denied'], ['EPERM', 'permission denied'],
  ]) {
    assert.equal(toPublicLocalImageError(Object.assign(new Error("open 'C:\\Users\\alice\\private.png'"), { code })), expected);
  }
  for (const path of ['C:\\Users\\alice\\private.png', '/home/alice/private.png', '\\\\server\\share\\private.png']) {
    assert.equal(toPublicLocalImageError(new Error(`failed reading ${path}`)), 'local file could not be read');
  }
  assert.equal(toPublicLocalImageError(new Error('failed reading relative/private.png'), 'relative\\private.png'), 'local file could not be read');
  assert.equal(toPublicLocalImageError(new Error('')), 'local file could not be read');
  assert.equal(toPublicLocalImageError(new Error('file too large (2000000 bytes, max 1048576)')), 'file too large (2000000 bytes, max 1048576)');
  assert.equal(toPublicLocalImageError(new Error('unknown filesystem diagnostic')), 'local file could not be read');
});

test('invalid local filenames never expose escaped private names in public fallbacks', () => {
  const path = 'private-report\u0000.png';
  assert.throws(() => resolveImageSource({ path }), error => {
    assert.equal(error.message, 'local file could not be read');
    assert.equal(error.cause.code, 'ERR_INVALID_ARG_VALUE');
    return true;
  });
  const card = buildMixedCard([{ kind: 'image', image: { path } }]);
  assert.ok(!JSON.stringify(card).includes('private-report'));
  assert.deepEqual(card.body.map(item => item.text), [
    '⚠️ image could not be loaded (local file could not be read)',
  ]);
});

test('local image resolution rejects directories and missing files with path-free card fallbacks and raw causes', t => {
  const directory = mkdtempSync(join(process.cwd(), '.image-attachment-fixture-'));
  t.after(() => rmSync(directory, { recursive: true, force: true }));
  const missing = join(directory, 'missing.png');
  assert.throws(() => resolveImageSource({ path: missing }), error => {
    assert.equal(error.message, 'file not found');
    assert.equal(error.cause.code, 'ENOENT');
    assert.ok(error.cause.message.includes(missing));
    return true;
  });
  assert.throws(() => buildImageAttachmentActivity({ path: directory }), { message: 'path is a directory' });
  const card = buildMixedCard([
    { kind: 'image', image: { path: missing } },
    { kind: 'image', image: { path: directory } },
  ]);
  assert.deepEqual(card.body.map(item => item.text), [
    '⚠️ image could not be loaded (file not found)',
    '⚠️ image could not be loaded (path is a directory)',
  ]);
  assert.ok(!JSON.stringify(card).includes(directory));
  const device = process.platform === 'win32' ? '\\\\.\\NUL' : '/dev/null';
  assert.throws(() => resolveImageSource({ path: device }), { message: 'path is not a regular file' });
});

test('successful local images and URLs retain their attachment contract and size limit', t => {
  const directory = mkdtempSync(join(process.cwd(), '.image-attachment-fixture-'));
  t.after(() => rmSync(directory, { recursive: true, force: true }));
  const image = join(directory, 'image.png');
  writeFileSync(image, Buffer.from([1, 2, 3]));
  assert.deepEqual(buildImageAttachmentActivity({ path: image, altText: ' chart ' }), {
    type: 'message',
    attachments: [{ contentType: 'image/png', contentUrl: 'data:image/png;base64,AQID', name: 'chart' }],
  });
  assert.deepEqual(resolveImageSource({ url: 'https://example.com/image.JPG' }), {
    contentType: 'image/jpeg', contentUrl: 'https://example.com/image.JPG',
  });
  writeFileSync(image, Buffer.alloc(MAX_IMAGE_INLINE_BYTES + 1));
  assert.throws(() => resolveImageSource({ path: image }), { message: `file too large (${MAX_IMAGE_INLINE_BYTES + 1} bytes, max ${MAX_IMAGE_INLINE_BYTES})` });
});

test('production image fallback is path-free while its local log retains the filesystem cause', t => {
  const directory = mkdtempSync(join(process.cwd(), '.image-attachment-fixture-'));
  t.after(() => rmSync(directory, { recursive: true, force: true }));
  const missing = join(directory, 'private.png');
  const logs = [];
  const activity = Orchestrator.prototype.buildImageActivity.call({ log: line => logs.push(line) }, 'conversation', { path: missing });
  assert.deepEqual(activity, { type: 'message', text: '⚠️ image could not be loaded (file not found)' });
  assert.ok(logs.some(line => line.includes(missing)));
});

test('local image resolution rejects non-image extensions, extension-spoofing symlinks, and paths outside allowedRoots', t => {
  const allowedDir = mkdtempSync(join(process.cwd(), '.image-attachment-allowed-'));
  const outsideDir = mkdtempSync(join(process.cwd(), '.image-attachment-outside-'));
  t.after(() => {
    rmSync(allowedDir, { recursive: true, force: true });
    rmSync(outsideDir, { recursive: true, force: true });
  });

  // 1. Non-image files (.env, .json, .txt, .db) are never read into base64 data URIs
  const secretEnv = join(allowedDir, '.env');
  const secretJson = join(allowedDir, 'config.json');
  writeFileSync(secretEnv, 'SECRET_TOKEN=top-secret');
  writeFileSync(secretJson, '{"secret":true}');
  assert.throws(() => resolveImageSource({ path: secretEnv }), { message: 'unsupported image file type' });
  assert.throws(() => resolveImageSource({ path: secretJson }), { message: 'unsupported image file type' });

  // 2. Valid image inside allowedRoots succeeds; image outside allowedRoots or via traversal is rejected
  const validPng = join(allowedDir, 'chart.png');
  const outsidePng = join(outsideDir, 'other.png');
  writeFileSync(validPng, Buffer.from([0x89, 0x50, 0x4e, 0x47]));
  writeFileSync(outsidePng, Buffer.from([0x89, 0x50, 0x4e, 0x47]));

  const ok = resolveImageSource({ path: validPng }, { allowedRoots: [allowedDir] });
  assert.equal(ok.contentType, 'image/png');
  assert.throws(() => resolveImageSource({ path: outsidePng }, { allowedRoots: [allowedDir] }), {
    message: 'path outside allowed directory',
  });
  assert.throws(() => resolveImageSource({ path: join(allowedDir, '..', '.image-attachment-outside-nope', 'other.png') }, { allowedRoots: [allowedDir] }), {
    message: 'path outside allowed directory',
  });

  // 3. Symlink tests (when OS permits symlink creation)
  const spoofLink = join(allowedDir, 'spoof.png');
  const escapeLink = join(allowedDir, 'escape.png');
  let symlinksCreated = false;
  try {
    symlinkSync(secretEnv, spoofLink);
    symlinkSync(outsidePng, escapeLink);
    symlinksCreated = true;
  } catch {
    // Windows without Developer Mode / SeCreateSymbolicLinkPrivilege may refuse symlink creation.
  }
  if (symlinksCreated) {
    assert.throws(() => resolveImageSource({ path: spoofLink }), { message: 'unsupported image file type' });
    assert.throws(() => resolveImageSource({ path: escapeLink }, { allowedRoots: [allowedDir] }), {
      message: 'path outside allowed directory',
    });
  }

  // Filenames starting with `..` inside allowedDir are legitimate children, not traversal
  const doubleDotPng = join(allowedDir, '..chart.png');
  writeFileSync(doubleDotPng, Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]));
  const doubleDotResolved = resolveImageSource({ path: doubleDotPng }, { allowedRoots: [allowedDir] });
  assert.equal(doubleDotResolved.contentType, 'image/png');
});
