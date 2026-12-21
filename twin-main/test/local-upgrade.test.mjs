// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, symlinkSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import JSZip from 'jszip';

import { packClient } from '../scripts/pack-client.mjs';
import {
  PACKAGE_METADATA_FILE,
  compareSemver,
  sanitizeArchiveEntryPath,
  upgradeFromLocalZip,
  validateLocalZipPath,
  validateRegistryUrl,
  writeTwinShim,
} from '../dist/local-upgrade.js';

function makeTempDir(prefix) {
  return mkdtempSync(join(tmpdir(), prefix));
}

function makeFakePkgCheckout(root, version, opts = {}) {
  mkdirSync(join(root, 'dist'), { recursive: true });
  mkdirSync(join(root, 'agents'), { recursive: true });
  writeFileSync(
    join(root, 'package.json'),
    JSON.stringify({ name: 'twin-main', version, type: 'module' }, null, 2),
  );
  writeFileSync(join(root, 'package-lock.json'), JSON.stringify({ name: 'twin-main', version, lockfileVersion: 3 }));
  writeFileSync(join(root, 'dist', 'index.js'), `console.log("twin-main ${version}");\n`);
  writeFileSync(join(root, 'agents', 'main.md'), '# Main\n');
  if (opts.withNodeModules) {
    mkdirSync(join(root, 'node_modules', 'dummy-pkg'), { recursive: true });
    writeFileSync(join(root, 'node_modules', 'dummy-pkg', 'index.js'), 'export const ok = true;\n');
  }
}

test('compareSemver compares numeric X.Y.Z and SemVer 2.0 prerelease versions accurately', () => {
  assert.equal(compareSemver('0.8.53', '0.8.52'), 1);
  assert.equal(compareSemver('0.8.52', '0.8.52'), 0);
  assert.equal(compareSemver('0.8.51', '0.8.52'), -1);
  assert.equal(compareSemver('0.10.0', '0.9.99'), 1);
  assert.equal(compareSemver('0.9.0', '0.9.0-preview.1'), 1);
  assert.equal(compareSemver('0.9.0-rc.1', '0.9.0'), -1);
  assert.equal(compareSemver('0.9.0-alpha.2', '0.9.0-alpha.10'), -1);
  assert.equal(compareSemver('invalid', '0.8.52'), null);
});

test('validateRegistryUrl allows http/https and rejects shell metacharacters or bad schemes', () => {
  assert.equal(validateRegistryUrl('https://registry.npmjs.org/'), 'https://registry.npmjs.org/');
  assert.throws(() => validateRegistryUrl('https://registry.npmjs.org/&calc'), /Invalid npm registry URL/);
  assert.throws(() => validateRegistryUrl('https://registry.npmjs.org/\ncalc'), /Invalid npm registry URL/);
  assert.throws(() => validateRegistryUrl('file:///tmp/reg'), /Unsupported npm registry protocol/);
});

test('writeTwinShim emits safe POSIX and Windows shims and rejects unsafe characters', () => {
  const work = makeTempDir('twinx-shim-');
  try {
    const posixPath = writeTwinShim(work, '/opt/twin/dist/index.js', {
      platform: 'linux',
      execPath: '/usr/bin/node',
      dataRoot: "/Users/o'neil/$home/.twin/data",
    });
    const posixBody = readFileSync(posixPath, 'utf8');
    assert.match(posixBody, /if \[ -z "\$\{TWIN_DATA_ROOT:-\}" \]; then/);
    assert.ok(posixBody.includes("TWIN_DATA_ROOT='/Users/o'\\''neil/$home/.twin/data'"));
    assert.ok(!posixBody.includes("${TWIN_DATA_ROOT:-'"));

    const winPath = writeTwinShim(work, 'C:\\Users\\a%b\\.twin\\twin-main-1.0.0\\dist\\index.js', {
      platform: 'win32',
      execPath: 'C:\\Program Files\\nodejs\\node.exe',
      dataRoot: 'C:\\Users\\a%b\\.twin\\data',
    });
    const winBody = readFileSync(winPath, 'utf8');
    assert.ok(winBody.includes('set "TWIN_DATA_ROOT=C:\\Users\\a%%b\\.twin\\data"'));
    assert.ok(winBody.includes('"C:\\Users\\a%%b\\.twin\\twin-main-1.0.0\\dist\\index.js"'));

    assert.throws(
      () => writeTwinShim(work, '/tmp/a\nb', { platform: 'linux', execPath: '/usr/bin/node', dataRoot: '/tmp/d' }),
      /Unsafe control character/,
    );
    assert.throws(
      () => writeTwinShim(work, 'C:\\a"b\\index.js', { platform: 'win32', execPath: 'C:\\node.exe', dataRoot: 'C:\\d' }),
      /Double quote/,
    );
  } finally {
    rmSync(work, { recursive: true, force: true });
  }
});

test('validateLocalZipPath rejects URLs and missing files', () => {
  assert.throws(() => validateLocalZipPath('https://example.com/twin-main.zip'), /Remote URLs are not allowed/);
  assert.throws(() => validateLocalZipPath('http://127.0.0.1/a.zip'), /Remote URLs are not allowed/);
  assert.throws(() => validateLocalZipPath('file:///tmp/a.zip'), /Remote URLs are not allowed/);
  assert.throws(() => validateLocalZipPath(''), /Missing --from/);
});

test('sanitizeArchiveEntryPath blocks zip-slip traversal and absolute paths', () => {
  const stage = makeTempDir('twinx-stage-');
  try {
    assert.throws(() => sanitizeArchiveEntryPath('../escape.txt', stage), /traversal/);
    assert.throws(() => sanitizeArchiveEntryPath('dist/../../escape.txt', stage), /traversal/);
    assert.throws(() => sanitizeArchiveEntryPath('/etc/passwd', stage), /relative/);
    assert.throws(() => sanitizeArchiveEntryPath('C:\\Windows\\system.ini', stage), /relative/);
    const ok = sanitizeArchiveEntryPath('dist/index.js', stage);
    assert.ok(ok.endsWith(join('dist', 'index.js')));
  } finally {
    rmSync(stage, { recursive: true, force: true });
  }
});

test('packClient + upgradeFromLocalZip installs cross-platform zip, verifies sha256, runs npm ci, and updates shim', async () => {
  const work = makeTempDir('twinx-upgrade-');
  try {
    const srcRoot = join(work, 'src');
    const installRoot = join(work, 'install');
    makeFakePkgCheckout(srcRoot, '0.9.0');

    const packed = await packClient({
      pkgRoot: srcRoot,
      outPath: join(work, 'out', 'twin-main-0.9.0.zip'),
      log: () => {},
    });
    assert.ok(existsSync(packed.outPath));
    assert.ok(existsSync(`${packed.outPath}.sha256`));
    assert.equal(packed.metadata.includesNodeModules, false);

    // Mismatched SHA-256 fails closed before extraction.
    await assert.rejects(
      () =>
        upgradeFromLocalZip({
          from: packed.outPath,
          sha256: '0'.repeat(64),
          installRoot,
          currentVersion: '0.8.52',
          restart: false,
          log: () => {},
        }),
      /SHA-256 mismatch/,
    );

    let npmInstallCalls = 0;
    let restartCalls = 0;
    const result = await upgradeFromLocalZip({
      from: packed.outPath,
      sha256: packed.sha256,
      installRoot,
      currentVersion: '0.8.52',
      runNpmInstall: (dir) => {
        npmInstallCalls++;
        mkdirSync(join(dir, 'node_modules'), { recursive: true });
      },
      runRestart: (script, opts) => {
        restartCalls++;
        assert.ok(script.endsWith(join('twin-main-0.9.0', 'dist', 'index.js')));
        assert.equal(opts.ifIdle, true);
        assert.equal(opts.dataRoot, join(installRoot, 'data'));
        return 0;
      },
      log: () => {},
    });

    assert.equal(npmInstallCalls, 1);
    assert.equal(restartCalls, 1);
    assert.equal(result.version, '0.9.0');
    assert.equal(result.reusedNodeModules, false);
    assert.equal(result.restartStatus, 'restarted');
    assert.ok(existsSync(join(installRoot, 'twin-main-0.9.0', 'dist', 'index.js')));
    assert.equal(readFileSync(join(installRoot, 'twin-main-0.9.0', '.bundle-sha256'), 'utf8').trim(), packed.sha256);
    assert.ok(result.shimPath && existsSync(result.shimPath));
  } finally {
    rmSync(work, { recursive: true, force: true });
  }
});

test('packClient --with-deps reuses matching node_modules without invoking npm ci', async () => {
  const work = makeTempDir('twinx-withdeps-');
  try {
    const srcRoot = join(work, 'src');
    const installRoot = join(work, 'install');
    makeFakePkgCheckout(srcRoot, '0.9.1', { withNodeModules: true });

    const packed = await packClient({
      pkgRoot: srcRoot,
      withDeps: true,
      outPath: join(work, 'twin-main-0.9.1.zip'),
      log: () => {},
    });
    assert.equal(packed.metadata.includesNodeModules, true);

    let npmInstallCalls = 0;
    const result = await upgradeFromLocalZip({
      from: packed.outPath,
      installRoot,
      currentVersion: '0.9.0',
      restart: false,
      runNpmInstall: () => {
        npmInstallCalls++;
      },
      log: () => {},
    });

    assert.equal(npmInstallCalls, 0);
    assert.equal(result.reusedNodeModules, true);
    assert.ok(existsSync(join(installRoot, 'twin-main-0.9.1', 'node_modules', 'dummy-pkg', 'index.js')));
  } finally {
    rmSync(work, { recursive: true, force: true });
  }
});

test('upgradeFromLocalZip enforces anti-downgrade, handles busy restart (exit 3), and cleans up staging on failure', async () => {
  const work = makeTempDir('twinx-guards-');
  try {
    const srcRoot = join(work, 'src');
    const installRoot = join(work, 'install');
    makeFakePkgCheckout(srcRoot, '0.8.50');

    const packed = await packClient({
      pkgRoot: srcRoot,
      outPath: join(work, 'twin-main-0.8.50.zip'),
      log: () => {},
    });

    // Downgrade blocked by default.
    await assert.rejects(
      () =>
        upgradeFromLocalZip({
          from: packed.outPath,
          installRoot,
          currentVersion: '0.8.52',
          restart: false,
          log: () => {},
        }),
      /Refusing to downgrade/,
    );

    // Failed npm ci cleans up staging dir cleanly.
    await assert.rejects(
      () =>
        upgradeFromLocalZip({
          from: packed.outPath,
          installRoot,
          currentVersion: '0.8.52',
          allowDowngrade: true,
          restart: false,
          runNpmInstall: () => {
            throw new Error('simulated npm failure');
          },
          log: () => {},
        }),
      /simulated npm failure/,
    );
    assert.equal(existsSync(join(installRoot, 'twin-main-0.8.50')), false);

    // Allowed downgrade + busy restart (exit 3) installs cleanly without throwing.
    const busyRes = await upgradeFromLocalZip({
      from: packed.outPath,
      installRoot,
      currentVersion: '0.8.52',
      allowDowngrade: true,
      runNpmInstall: () => {},
      runRestart: () => 3,
      log: () => {},
    });
    assert.equal(busyRes.restartStatus, 'busy');
    assert.ok(existsSync(join(installRoot, 'twin-main-0.8.50', 'dist', 'index.js')));
  } finally {
    rmSync(work, { recursive: true, force: true });
  }
});

test('upgradeFromLocalZip rejects malicious zip-slip archive', async () => {
  const work = makeTempDir('twinx-zipslip-');
  try {
    const zip = new JSZip();
    zip.file('package.json', JSON.stringify({ name: 'twin-main', version: '0.9.9' }));
    zip.file('dist/index.js', 'console.log("hi");\n');
    zip.file('../evil.txt', 'pwned');
    const buf = await zip.generateAsync({ type: 'nodebuffer' });
    const zipPath = join(work, 'evil.zip');
    writeFileSync(zipPath, buf);

    const sha = createHash('sha256').update(buf).digest('hex');
    await assert.rejects(
      () =>
        upgradeFromLocalZip({
          from: zipPath,
          sha256: sha,
          installRoot: join(work, 'install'),
          currentVersion: '0.8.52',
          restart: false,
          log: () => {},
        }),
      /traversal|relative/,
    );
    assert.equal(existsSync(join(work, 'evil.txt')), false);
  } finally {
    rmSync(work, { recursive: true, force: true });
  }
});

test('packClient --with-deps skips node_modules/.bin symlinks while rejecting disallowed symlinks', async (t) => {
  const work = makeTempDir('twinx-symlink-');
  try {
    const srcRoot = join(work, 'src');
    makeFakePkgCheckout(srcRoot, '0.9.2', { withNodeModules: true });
    mkdirSync(join(srcRoot, 'node_modules', '.bin'), { recursive: true });
    const binLink = join(srcRoot, 'node_modules', '.bin', 'dummy');
    try {
      symlinkSync(join(srcRoot, 'node_modules', 'dummy-pkg', 'index.js'), binLink);
    } catch (err) {
      if (err && (err.code === 'EPERM' || err.code === 'EACCES')) {
        t.skip('Symlink creation requires elevated/Developer Mode privileges on this Windows host');
        return;
      }
      throw err;
    }

    const packed = await packClient({
      pkgRoot: srcRoot,
      withDeps: true,
      outPath: join(work, 'ok.zip'),
      log: () => {},
    });
    assert.ok(existsSync(packed.outPath));

    // A symlink inside dist/ must still be rejected.
    symlinkSync(join(srcRoot, 'package.json'), join(srcRoot, 'dist', 'bad-link.json'));
    await assert.rejects(
      () => packClient({ pkgRoot: srcRoot, withDeps: true, outPath: join(work, 'bad.zip'), log: () => {} }),
      /Cannot pack symlink/,
    );
  } finally {
    rmSync(work, { recursive: true, force: true });
  }
});
