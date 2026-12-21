// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import test from 'node:test';
import { normalizeResolvedUrl, processLockfiles } from '../scripts/public-lockfiles.mjs';

test('normalizeResolvedUrl preserves public npmjs, rewrites known corporate upstream mirrors, and rejects unknown origins', () => {
  assert.deepEqual(
    normalizeResolvedUrl('https://registry.npmjs.org/@microsoft/copilot-sdk/-/copilot-sdk-2.0.2.tgz'),
    { ok: true, changed: false, url: 'https://registry.npmjs.org/@microsoft/copilot-sdk/-/copilot-sdk-2.0.2.tgz' },
  );
  assert.deepEqual(
    normalizeResolvedUrl('https://contoso.pkgs.visualstudio.com/public/_packaging/npm-public/npm/registry/@microsoft/copilot-sdk/-/copilot-sdk-2.0.2.tgz'),
    { ok: true, changed: true, url: 'https://registry.npmjs.org/@microsoft/copilot-sdk/-/copilot-sdk-2.0.2.tgz' },
  );
  assert.deepEqual(
    normalizeResolvedUrl('https://pkgs.dev.azure.com/org/proj/_packaging/feed/npm/registry/zod/-/zod-4.4.3.tgz'),
    { ok: true, changed: true, url: 'https://registry.npmjs.org/zod/-/zod-4.4.3.tgz' },
  );
  assert.deepEqual(
    normalizeResolvedUrl('https://packagefeedproxy.microsoft.io/npm/@github/copilot/-/copilot-1.0.115.tgz'),
    { ok: true, changed: true, url: 'https://registry.npmjs.org/@github/copilot/-/copilot-1.0.115.tgz' },
  );
  for (const unknown of [
    'https://private.example.test/npm/foo/-/foo-1.0.0.tgz',
    'git+https://github.com/example/pkg.git',
    'https://contoso.pkgs.visualstudio.com/public/_packaging/npm-public/npm/registry/a/../b/-/b-1.0.0.tgz',
  ]) {
    assert.deepEqual(normalizeResolvedUrl(unknown), { ok: false, changed: false, url: unknown });
  }
});

test('processLockfiles detects internal mirror URLs, rewrites them preserving integrity and EOL, and fails closed on unknown origins', (t) => {
  const root = mkdtempSync(join(tmpdir(), 'twin-public-lockfiles-'));
  t.after(() => rmSync(root, { recursive: true, force: true }));

  const pkgDir = join(root, 'pkg-a');
  mkdirSync(pkgDir, { recursive: true });
  const lockPath = join(pkgDir, 'package-lock.json');
  const fixture = {
    name: 'pkg-a',
    version: '1.0.0',
    lockfileVersion: 3,
    packages: {
      '': { name: 'pkg-a', version: '1.0.0' },
      'node_modules/zod': {
        version: '4.4.3',
        resolved: 'https://contoso.pkgs.visualstudio.com/public/_packaging/npm-public/npm/registry/zod/-/zod-4.4.3.tgz',
        integrity: 'sha512-fixture-integrity',
      },
      'node_modules/@microsoft/copilot-sdk': {
        version: '2.0.2',
        resolved: 'https://registry.npmjs.org/@microsoft/copilot-sdk/-/copilot-sdk-2.0.2.tgz',
        integrity: 'sha512-sdk-integrity',
      },
    },
  };
  writeFileSync(lockPath, `${JSON.stringify(fixture, null, 2)}\n`.replaceAll('\n', '\r\n'), 'utf8');

  const before = processLockfiles(root, { fix: false });
  assert.equal(before.filesChecked, 1);
  assert.equal(before.violations.length, 1);
  assert.equal(before.violations[0].file, 'pkg-a/package-lock.json');

  const fixed = processLockfiles(root, { fix: true });
  assert.equal(fixed.filesUpdated, 1);
  assert.equal(fixed.rewrittenCount, 1);
  assert.equal(fixed.unrewritable.length, 0);

  const rawAfter = readFileSync(lockPath, 'utf8');
  assert.equal(rawAfter.includes('\r\n'), true, 'CRLF line endings should be preserved');
  const parsedAfter = JSON.parse(rawAfter);
  assert.equal(parsedAfter.packages['node_modules/zod'].resolved, 'https://registry.npmjs.org/zod/-/zod-4.4.3.tgz');
  assert.equal(parsedAfter.packages['node_modules/zod'].integrity, 'sha512-fixture-integrity');

  const after = processLockfiles(root, { fix: false });
  assert.equal(after.violations.length, 0);

  // Unknown non-public origin must never be blindly rewritten.
  parsedAfter.packages['node_modules/private-pkg'] = {
    version: '1.0.0',
    resolved: 'https://private.example.test/npm/private-pkg/-/private-pkg-1.0.0.tgz',
  };
  writeFileSync(lockPath, `${JSON.stringify(parsedAfter, null, 2)}\n`, 'utf8');
  const failClosed = processLockfiles(root, { fix: true });
  assert.equal(failClosed.unrewritable.length, 1);
  assert.equal(
    JSON.parse(readFileSync(lockPath, 'utf8')).packages['node_modules/private-pkg'].resolved,
    'https://private.example.test/npm/private-pkg/-/private-pkg-1.0.0.tgz',
  );
});

test('all repository package-lock.json files use public registry.npmjs.org only', () => {
  const repoRoot = resolve(fileURLToPath(new URL('..', import.meta.url)));
  const report = processLockfiles(repoRoot, { fix: false });
  assert.ok(report.filesChecked >= 4, `expected at least 4 lockfiles, found ${report.filesChecked}`);
  assert.deepEqual(report.violations, []);
});
