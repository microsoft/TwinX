// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import {
  DEFAULT_PUBLIC_NPM_REGISTRY,
  isNpmConnectivityError,
  npmRegistryArgs,
  PERSISTED_NPM_REGISTRY_FILE,
  preflightNpmRegistry,
  readPersistedNpmRegistry,
  resolveEffectiveNpmRegistryForPackage,
  resolveTwinNpmRegistry,
} from '../dist/npm-registry.js';

test('resolveTwinNpmRegistry returns undefined when TWIN_NPM_REGISTRY is unset or blank', () => {
  assert.equal(resolveTwinNpmRegistry({}), undefined);
  assert.equal(resolveTwinNpmRegistry({ TWIN_NPM_REGISTRY: '   ' }), undefined);
  assert.deepEqual(npmRegistryArgs({}), []);
});

test('resolveTwinNpmRegistry accepts valid http and https URLs and builds --registry arg', () => {
  assert.equal(
    resolveTwinNpmRegistry({ TWIN_NPM_REGISTRY: ' https://mirror.example.test/npm/ ' }),
    'https://mirror.example.test/npm/',
  );
  assert.deepEqual(
    npmRegistryArgs({ TWIN_NPM_REGISTRY: 'http://127.0.0.1:4873/npm/' }),
    ['--registry=http://127.0.0.1:4873/npm/'],
  );
  assert.equal(
    resolveTwinNpmRegistry({ TWIN_NPM_REGISTRY: 'http://[::1]:4873/' }),
    'http://[::1]:4873/',
  );
});

test('resolveTwinNpmRegistry rejects non-HTTP(S), credentials, query/fragment, and shell-unsafe inputs without echoing secrets', () => {
  for (const invalid of [
    'not-a-url',
    'file:///tmp/registry',
    'https://user:secretPassMain@mirror.example.test/npm/',
    'https://mirror.example.test/npm/?token=secretQueryMain',
    'https://mirror.example.test/npm/#secretFragMain',
    'https://mirror.example.test/npm/$(whoami)',
    '--registry=https://mirror.example.test/',
  ]) {
    assert.throws(() => resolveTwinNpmRegistry({ TWIN_NPM_REGISTRY: invalid }), err => {
      assert.match(err.message, /TWIN_NPM_REGISTRY/);
      for (const secret of ['secretPassMain', 'secretQueryMain', 'secretFragMain']) {
        assert.equal(err.message.includes(secret), false, `secret leaked in message: ${secret}`);
        assert.equal((err.stack ?? '').includes(secret), false, `secret leaked in stack: ${secret}`);
      }
      return true;
    });
  }
});

test('resolveTwinNpmRegistry reuses persisted default and respects TWIN_NPM_REGISTRY, npm_config_registry, and .npmrc precedence', () => {
  const root = mkdtempSync(join(tmpdir(), 'twin-npm-precedence-'));
  try {
    const twinHome = join(root, '.twin');
    const cwd = join(root, 'pkg');
    const userNpmrc = join(root, 'user.npmrc');
    mkdirSync(twinHome, { recursive: true });
    mkdirSync(cwd, { recursive: true });
    const deployed = 'https://deployed-mirror.example.test/npm/';
    writeFileSync(join(twinHome, PERSISTED_NPM_REGISTRY_FILE), JSON.stringify({ defaultNpmRegistry: deployed }));

    const baseEnv = {
      TWIN_HOME: twinHome,
      NPM_CONFIG_USERCONFIG: userNpmrc,
      NPM_CONFIG_GLOBALCONFIG: join(root, 'global.npmrc'),
    };

    // 1) No TWIN_NPM_REGISTRY and no user npm config -> falls back to persisted default.
    assert.equal(readPersistedNpmRegistry(baseEnv), deployed);
    assert.equal(resolveTwinNpmRegistry(baseEnv, { cwd }), deployed);
    assert.deepEqual(npmRegistryArgs(baseEnv, { cwd }), [`--registry=${deployed}`]);

    // 2) User .npmrc registry= takes precedence over persisted default.
    writeFileSync(userNpmrc, '# comment\nregistry = https://user-npmrc.example.test/npm/\n');
    assert.equal(resolveTwinNpmRegistry(baseEnv, { cwd }), undefined);
    assert.deepEqual(npmRegistryArgs(baseEnv, { cwd }), []);
    assert.equal(
      resolveEffectiveNpmRegistryForPackage('@github/copilot', baseEnv, { cwd }).registry,
      'https://user-npmrc.example.test/npm/',
    );

    // 3) User npm_config_registry takes precedence over persisted default.
    rmSync(userNpmrc);
    assert.equal(
      resolveTwinNpmRegistry({ ...baseEnv, npm_config_registry: 'https://env-npm.example.test/' }, { cwd }),
      undefined,
    );

    // 4) Explicit TWIN_NPM_REGISTRY beats everything (including user .npmrc and persisted default).
    writeFileSync(userNpmrc, 'registry=https://user-npmrc.example.test/npm/\n');
    assert.equal(
      resolveTwinNpmRegistry({ ...baseEnv, TWIN_NPM_REGISTRY: 'https://explicit.example.test/npm/' }, { cwd }),
      'https://explicit.example.test/npm/',
    );

    // 5) Scoped @github:registry in .npmrc is honored by effective preflight target; proxy/cafile skips direct preflight.
    writeFileSync(userNpmrc, '@github:registry=https://scoped.example.test/npm/\n');
    assert.equal(resolveTwinNpmRegistry(baseEnv, { cwd }), deployed);
    assert.deepEqual(
      resolveEffectiveNpmRegistryForPackage('@github/copilot', baseEnv, { cwd }),
      { registry: 'https://scoped.example.test/npm/', skipPreflight: false },
    );
    assert.equal(
      resolveEffectiveNpmRegistryForPackage('@github/copilot', { ...baseEnv, HTTPS_PROXY: 'http://proxy.local:8080' }, { cwd }).skipPreflight,
      true,
    );
    writeFileSync(userNpmrc, 'cafile=/etc/ssl/corp.pem\n');
    assert.equal(
      resolveEffectiveNpmRegistryForPackage('@github/copilot', baseEnv, { cwd }).skipPreflight,
      true,
    );

    // 6) Malformed or invalid persisted file is safely ignored.
    rmSync(userNpmrc);
    writeFileSync(join(twinHome, PERSISTED_NPM_REGISTRY_FILE), JSON.stringify({ defaultNpmRegistry: 'file:///bad' }));
    assert.equal(resolveTwinNpmRegistry(baseEnv, { cwd }), undefined);
    assert.equal(
      resolveEffectiveNpmRegistryForPackage('@github/copilot', baseEnv, { cwd }).registry,
      DEFAULT_PUBLIC_NPM_REGISTRY,
    );
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
});

test('preflightNpmRegistry passes on any HTTP status, fails fast with redacted TLS/network details, and honors skip', async () => {
  for (const status of [200, 301, 401, 403, 404, 405]) {
    const res = await preflightNpmRegistry('https://mirror.example.test/npm/', {
      fetchImpl: async () => new Response(null, { status }),
    });
    assert.equal(res.ok, true);
  }

  const skipped = await preflightNpmRegistry('https://mirror.example.test/npm/', {
    skip: true,
    fetchImpl: async () => { throw new Error('must not run when skipped'); },
  });
  assert.deepEqual(skipped, { ok: true, registry: 'https://mirror.example.test/npm/', skipped: true });

  const tlsCause = Object.assign(
    new Error('write EPROTO 1000:error:ssl/tls alert handshake failure Bearer eyJhbGciOiJIUzI1NiJ9.eyJzdWIiOiIxIn0.sig npm_secret123456'),
    { code: 'ERR_SSL_SSL/TLS_ALERT_HANDSHAKE_FAILURE' },
  );
  const fetchErr = new TypeError('fetch failed', { cause: tlsCause });
  const failed = await preflightNpmRegistry('https://registry.npmjs.org/', {
    fetchImpl: async () => { throw fetchErr; },
  });
  assert.equal(failed.ok, false);
  if (!failed.ok) {
    assert.equal(failed.code, 'ERR_SSL_SSL/TLS_ALERT_HANDSHAKE_FAILURE');
    assert.match(failed.message, /Cannot reach npm registry https:\/\/registry\.npmjs\.org\//);
    assert.match(failed.message, /ERR_SSL_SSL\/TLS_ALERT_HANDSHAKE_FAILURE/);
    assert.equal(failed.message.includes('eyJhbGciOi'), false);
    assert.equal(failed.message.includes('npm_secret123456'), false);
    assert.equal(isNpmConnectivityError(failed.code, failed.message), true);
  }
  assert.equal(isNpmConnectivityError('ECONNRESET', 'socket hang up'), false);
});

test('npmrc parsing uses last-value-wins within each file, preserves cross-source precedence, and respects npm offline mode', () => {
  const root = mkdtempSync(join(tmpdir(), 'twin-npm-ini-offline-'));
  try {
    const cwd = join(root, 'pkg');
    const userNpmrc = join(root, 'user.npmrc');
    const globalNpmrc = join(root, 'global.npmrc');
    mkdirSync(cwd, { recursive: true });
    const baseEnv = {
      NPM_CONFIG_USERCONFIG: userNpmrc,
      NPM_CONFIG_GLOBALCONFIG: globalNpmrc,
    };

    // Duplicate registry= in one file: last entry wins (matches npm INI).
    writeFileSync(userNpmrc, [
      'registry=https://registry.npmjs.org/',
      'registry=https://working-mirror.example.test/npm/',
      '@github:registry=https://blocked-scope.example.test/npm/',
      '@github:registry=https://working-scope.example.test/npm/',
    ].join('\n'));
    assert.deepEqual(
      resolveEffectiveNpmRegistryForPackage('unscoped-pkg', baseEnv, { cwd }),
      { registry: 'https://working-mirror.example.test/npm/', skipPreflight: false },
    );
    assert.deepEqual(
      resolveEffectiveNpmRegistryForPackage('@github/copilot', baseEnv, { cwd }),
      { registry: 'https://working-scope.example.test/npm/', skipPreflight: false },
    );

    // Cross-source precedence: cwd .npmrc still beats user .npmrc, and env beats cwd .npmrc.
    writeFileSync(join(cwd, '.npmrc'), 'registry=https://cwd-first.example.test/\nregistry=https://cwd-last.example.test/\n');
    assert.equal(
      resolveEffectiveNpmRegistryForPackage('unscoped-pkg', baseEnv, { cwd }).registry,
      'https://cwd-last.example.test/',
    );
    assert.equal(
      resolveEffectiveNpmRegistryForPackage('unscoped-pkg', { ...baseEnv, npm_config_registry: 'https://env-wins.example.test/' }, { cwd }).registry,
      'https://env-wins.example.test/',
    );

    // Explicit npm offline mode via env or .npmrc skips preflight.
    rmSync(join(cwd, '.npmrc'));
    assert.equal(
      resolveEffectiveNpmRegistryForPackage('@github/copilot', { ...baseEnv, npm_config_offline: 'true' }, { cwd }).skipPreflight,
      true,
    );
    assert.equal(
      resolveEffectiveNpmRegistryForPackage('@github/copilot', { ...baseEnv, NPM_CONFIG_OFFLINE: '1' }, { cwd }).skipPreflight,
      true,
    );
    writeFileSync(userNpmrc, 'registry=https://working-mirror.example.test/npm/\noffline=true\n');
    assert.equal(
      resolveEffectiveNpmRegistryForPackage('@github/copilot', baseEnv, { cwd }).skipPreflight,
      true,
    );
    // Env npm_config_offline=false overrides .npmrc offline=true.
    assert.equal(
      resolveEffectiveNpmRegistryForPackage('@github/copilot', { ...baseEnv, npm_config_offline: 'false' }, { cwd }).skipPreflight,
      false,
    );
    // Bare `offline` in .npmrc is true; later `offline=false` in the same file disables it.
    writeFileSync(userNpmrc, 'offline\n');
    assert.equal(
      resolveEffectiveNpmRegistryForPackage('@github/copilot', baseEnv, { cwd }).skipPreflight,
      true,
    );
    writeFileSync(userNpmrc, 'offline=true\noffline=false\n');
    assert.equal(
      resolveEffectiveNpmRegistryForPackage('@github/copilot', baseEnv, { cwd }).skipPreflight,
      false,
    );

    // Inline `#` and `;` comments on offline= and registry= (matching npm INI semantics).
    for (const line of [
      'offline=true # cache only\n',
      'offline=true ; cache only\n',
      'offline=true#nospace\n',
      'offline # bare with comment\n',
      'offline ; bare with semi\n',
    ]) {
      writeFileSync(userNpmrc, `registry=https://working-mirror.example.test/npm/ # mirror\n${line}`);
      assert.deepEqual(
        resolveEffectiveNpmRegistryForPackage('@github/copilot', baseEnv, { cwd }),
        { registry: 'https://working-mirror.example.test/npm/', skipPreflight: true },
      );
    }
    writeFileSync(userNpmrc, 'offline=true # cache\noffline=false ; back online\n');
    assert.equal(
      resolveEffectiveNpmRegistryForPackage('@github/copilot', baseEnv, { cwd }).skipPreflight,
      false,
    );
    writeFileSync(userNpmrc, 'offline=true # cache\n');
    assert.equal(
      resolveEffectiveNpmRegistryForPackage('@github/copilot', { ...baseEnv, npm_config_offline: 'false' }, { cwd }).skipPreflight,
      false,
    );
  } finally {
    rmSync(root, { recursive: true, force: true });
  }
});
