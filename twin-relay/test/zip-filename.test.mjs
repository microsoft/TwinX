// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';

import { normalizeZipFilename, zipContentDisposition } from '../dist/portal/zip-filename.js';

test('normalizes bot display names into safe Teams package filenames', () => {
  const cases = [
    ['Twin App', 'Twin-App.zip'],
    ['  Twin   App  ', 'Twin-App.zip'],
    [' . Twin___---  App . ', 'Twin-App.zip'],
    ['团队 助手', '团队-助手.zip'],
    ['Rocket 🚀 Twin', 'Rocket-🚀-Twin.zip'],
    ['Ops/West: Twin', 'Ops-West-Twin.zip'],
    ['Safe\r\nX-Test: yes', 'Safe-X-Test-yes.zip'],
    ['CON', 'Twin-App.zip'],
    ['PRN', 'Twin-App.zip'],
    ['AUX', 'Twin-App.zip'],
    ['NUL', 'Twin-App.zip'],
    ['COM1', 'Twin-App.zip'],
    ['LPT9.txt', 'Twin-App.zip'],
    ['', 'Twin-App.zip'],
    ['<>:"/\\|?*', 'Twin-App.zip'],
    ['Twin.zip.zip', 'Twin.zip'],
  ];

  for (const [input, expected] of cases) {
    assert.equal(normalizeZipFilename(input), expected, input);
  }
});

test('download header uses an ASCII fallback plus RFC 5987 UTF-8 filename', () => {
  const header = zipContentDisposition('团队 🚀 Twin\r\nX');
  assert.equal(
    header,
    `attachment; filename="Twin-X.zip"; filename*=UTF-8''%E5%9B%A2%E9%98%9F-%F0%9F%9A%80-Twin-X.zip`,
  );
  assert.ok(!/[\r\n]/u.test(header), 'header cannot be injected with line breaks');
});

test('version suffix survives sanitization, extension stripping and length limits in both header names', () => {
  assert.equal(normalizeZipFilename('Twin-Test1-Bot', '1.2.1'), 'Twin-Test1-Bot-v1.2.1.zip');
  assert.equal(normalizeZipFilename('Twin.zip.zip', '1.2.2'), 'Twin-v1.2.2.zip');
  assert.equal(normalizeZipFilename('CON', '2.0.0'), 'Twin-App-v2.0.0.zip');
  for (const name of ['x'.repeat(200), '\u2167'.repeat(120), '团队 🚀 Twin\r\nX']) {
    const filename = normalizeZipFilename(name, '1.2.3');
    assert.ok(filename.endsWith('-v1.2.3.zip'));
    assert.ok(Array.from(filename).length <= 124);
    const header = zipContentDisposition(name, '1.2.3');
    assert.match(header, /filename="[^"]+-v1\.2\.3\.zip"/);
    assert.ok(header.endsWith('-v1.2.3.zip'));
    assert.doesNotMatch(header, /[\r\n]/);
  }
  assert.throws(() => normalizeZipFilename('Twin', '1.2.3\r\nX: injected'));
  assert.throws(() => normalizeZipFilename('Twin', 'x'));
});
