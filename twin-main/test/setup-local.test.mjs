// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { createServer } from 'node:http';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import {
  detectNpmAuthError,
  runNpmCapturingStderr,
  setupLocal,
} from '../scripts/setup-local.mjs';

function fixture(overrides = {}) {
  const calls = [];
  const output = [];
  const run = () => setupLocal({
    nodeVersion: '24.0.0',
    npm(args, { cwd }) {
      assert.equal(cwd, join(import.meta.dirname, '..'));
      calls.push(['npm', ...args]);
    },
    cliReady() { calls.push(['local']); return true; },
    exec(file, args, { env }) {
      assert.equal(env.COPILOT_CLI_PATH, undefined);
      calls.push([file, ...args]);
    },
    log: line => output.push(line),
    ...overrides,
  });
  return { calls, output, run };
}

function cleanNpmEnv(extra = {}) {
  const env = {};
  for (const [key, value] of Object.entries(process.env)) {
    if (key.toLowerCase().startsWith('npm_config_')) continue;
    env[key] = value;
  }
  return { ...env, ...extra };
}

async function withMockRegistryServer(t, handler) {
  const server = createServer(handler);
  await new Promise(resolve => server.listen(0, '127.0.0.1', resolve));
  t.after(() => new Promise(resolve => server.close(resolve)));
  const { port } = server.address();
  return `http://127.0.0.1:${port}/`;
}

test('setup respects configured npm registry (does not hardcode public registry), checks local CLI, and prints startup steps', async () => {
  const { calls, output, run } = fixture();
  await run();
  assert.deepEqual(calls[0], ['npm', 'ci', '--include=dev', '--include=optional']);
  assert.equal(calls[0].some(arg => arg.startsWith('--registry')), false);
  assert.deepEqual(calls.slice(1), [
    ['npm', 'run', 'build'], ['local'], [process.execPath, 'dist/index.js', 'login', '--check'],
  ]);
  assert.match(output.join('\n'), /node dist\/index\.js start.*127\.0\.0\.1:7321.*node dist\/index\.js auth login/s);
});

test('old Node stops before installing and points to an upgrade', async () => {
  const { run, calls } = fixture({ nodeVersion: '23.11.0' });
  await assert.rejects(run, /Install Node\.js 24\+/);
  assert.deepEqual(calls, []);
});

test('failed build never checks a stale CLI', async () => {
  const { run, calls } = fixture({ npm(args) { if (args[1] === 'build') throw new Error('build failed'); } });
  await assert.rejects(run, /build failed/);
  assert.deepEqual(calls, []);
});

test('incomplete CLI never enters login auto-repair', async () => {
  const { run, calls } = fixture({ cliReady: () => false });
  await assert.rejects(run, /Local Copilot CLI is missing/);
  assert.deepEqual(calls.map(([file]) => file), ['npm', 'npm']);
});

test('failed login check gives manual recovery without starting the service', async () => {
  const { run, output } = fixture({ exec() { throw new Error('Not authenticated'); } });
  await assert.rejects(run, /Not authenticated.*node dist\/index\.js login/s);
  assert.deepEqual(output, []);
});

test('E401 during npm ci surfaces safe actionable guidance without retrying public npm or leaking credentials', async () => {
  const calls = [];
  const sampleCred = ['sample', 'cred', 'marker'].join('-');
  const sampleToken = ['sample', 'token', '9876543210'].join('_');
  const { run } = fixture({
    npm(args) {
      calls.push(args);
      const err = new Error('npm ci --include=dev --include=optional failed (exit 1)');
      err.stderr = [
        'npm error code E401',
        `npm error 401 Unauthorized - GET https://user:${sampleCred}@corp.example.test/npm/pkg/-/pkg-1.0.0.tgz`,
        `npm error _authToken=${sampleToken}`,
      ].join('\n');
      throw err;
    },
  });
  await assert.rejects(run, err => {
    assert.match(err.message, /E401/);
    assert.match(err.message, /401 Unauthorized/);
    assert.match(err.message, /npm config get registry/);
    assert.match(err.message, /\.npmrc/);
    assert.match(err.message, /npm_config_registry/);
    assert.match(err.message, /Refresh your registry credentials/i);
    assert.doesNotMatch(err.message, new RegExp(`${sampleCred}|${sampleToken}|strict-ssl|NODE_TLS_REJECT_UNAUTHORIZED`, 'i'));
    return true;
  });
  assert.equal(calls.length, 1, 'must not blindly retry against public registry');
});

test('E403 during npm ci surfaces safe actionable guidance without retrying public npm or leaking credentials', async () => {
  const calls = [];
  const sampleBearer = ['sample', 'bearer', 'marker', 'abc'].join('_');
  const { run } = fixture({
    npm(args) {
      calls.push(args);
      const err = new Error('npm ci --include=dev --include=optional failed (exit 1)');
      err.stderr = [
        'npm ERR! code E403',
        'npm ERR! 403 403 Forbidden - GET https://corp.example.test/npm/pkg/-/pkg-1.0.0.tgz',
        `npm ERR! Authorization: Bearer ${sampleBearer}`,
      ].join('\n');
      throw err;
    },
  });
  await assert.rejects(run, err => {
    assert.match(err.message, /E403/);
    assert.match(err.message, /403 Forbidden/);
    assert.match(err.message, /npm config get registry/);
    assert.match(err.message, /read access/i);
    assert.match(err.message, /npm_config_registry/);
    assert.doesNotMatch(err.message, new RegExp(`${sampleBearer}|strict-ssl|NODE_TLS_REJECT_UNAUTHORIZED`, 'i'));
    return true;
  });
  assert.equal(calls.length, 1, 'must not blindly retry against public registry');
});

test('detectNpmAuthError ignores non-auth failures and hex/UUID substrings', () => {
  assert.equal(detectNpmAuthError(new Error('npm error code ERR_SSL_SSL/TLS_ALERT_HANDSHAKE_FAILURE')), null);
  assert.equal(detectNpmAuthError(new Error('npm error code E404')), null);
  assert.equal(detectNpmAuthError(new Error('request id deadbeef-e401-4abc-9e40-3123456789ab failed')), null);
  assert.equal(detectNpmAuthError(new Error('package@1.401.0 and 2.403.0 missing')), null);
  assert.equal(detectNpmAuthError({ stderr: 'npm error 401 Unauthorized - GET https://feed.example.test/' }), 'E401');
  assert.equal(detectNpmAuthError({ stderr: 'npm error 403 Forbidden - GET https://feed.example.test/' }), 'E403');
});

test('runNpmCapturingStderr respects .npmrc and npm_config_registry, preserves unconfigured public default, and captures real npm ci E401/E403 stderr', async t => {
  const workDir = mkdtempSync(join(tmpdir(), 'setup-local-npm-'));
  t.after(() => rmSync(workDir, { recursive: true, force: true }));

  const emptyGlobalRc = join(workDir, 'global-npmrc');
  const emptyUserRc = join(workDir, 'empty-user-npmrc');
  const proxyUserRc = join(workDir, 'proxy-user-npmrc');
  const cacheDir = join(workDir, 'cache');
  writeFileSync(emptyGlobalRc, '', 'utf8');
  writeFileSync(emptyUserRc, '', 'utf8');
  writeFileSync(
    join(workDir, 'package.json'),
    JSON.stringify({ name: 'setup-local-probe', version: '1.0.0', dependencies: { 'fake-pkg': '1.0.0' } }),
    'utf8',
  );
  writeFileSync(
    join(workDir, 'package-lock.json'),
    JSON.stringify({
      name: 'setup-local-probe',
      version: '1.0.0',
      lockfileVersion: 3,
      requires: true,
      packages: {
        '': { name: 'setup-local-probe', version: '1.0.0', dependencies: { 'fake-pkg': '1.0.0' } },
        'node_modules/fake-pkg': {
          version: '1.0.0',
          resolved: 'https://registry.npmjs.org/fake-pkg/-/fake-pkg-1.0.0.tgz',
          integrity: 'sha512-AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA==',
        },
      },
    }),
    'utf8',
  );

  // 1. Unconfigured environment naturally defaults to https://registry.npmjs.org/
  const { resolveNpmInvocation } = await import('../../scripts/azure-deploy-common.mjs');
  const { spawnSync } = await import('node:child_process');
  const defaultEnv = cleanNpmEnv({
    npm_config_userconfig: emptyUserRc,
    npm_config_globalconfig: emptyGlobalRc,
    npm_config_cache: cacheDir,
    npm_config_update_notifier: 'false',
  });
  const cfgInv = resolveNpmInvocation(['config', 'get', 'registry'], defaultEnv, process.platform);
  const cfgRes = spawnSync(cfgInv.file, cfgInv.args, {
    cwd: workDir,
    env: cfgInv.env,
    encoding: 'utf8',
    shell: false,
    windowsHide: true,
    ...(cfgInv.windowsVerbatimArguments ? { windowsVerbatimArguments: true } : {}),
  });
  assert.equal(cfgRes.status, 0);
  assert.equal(cfgRes.stdout.trim(), 'https://registry.npmjs.org/');

  // 2. Respect configured corporate proxy via .npmrc (including rewriting public lockfile fetches)
  const requests = [];
  let responseStatus = 200;
  const registryUrl = await withMockRegistryServer(t, (req, res) => {
    requests.push(req.url);
    res.writeHead(responseStatus, { 'content-type': 'application/json' });
    res.end(responseStatus === 200 ? '{}' : JSON.stringify({ error: 'auth error' }));
  });

  writeFileSync(proxyUserRc, `registry=${registryUrl}\n`, 'utf8');
  const proxyEnv = cleanNpmEnv({
    npm_config_userconfig: proxyUserRc,
    npm_config_globalconfig: emptyGlobalRc,
    npm_config_cache: cacheDir,
    npm_config_fetch_retries: '0',
    npm_config_audit: 'false',
    npm_config_fund: 'false',
    npm_config_update_notifier: 'false',
  });

  await runNpmCapturingStderr(['ping'], { cwd: workDir, env: proxyEnv, stderrStream: null, stdout: 'ignore' });
  assert.ok(requests.some(url => url?.includes('/-/ping')), `expected .npmrc proxy request, got ${JSON.stringify(requests)}`);

  // 3. Real npm ci E401 against configured registry is captured and surfaced with actionable guidance
  responseStatus = 401;
  requests.length = 0;
  await assert.rejects(
    () => setupLocal({
      nodeVersion: '24.0.0',
      npm: args => runNpmCapturingStderr(args, {
        cwd: workDir,
        env: cleanNpmEnv({
          npm_config_userconfig: emptyUserRc,
          npm_config_globalconfig: emptyGlobalRc,
          npm_config_registry: registryUrl,
          npm_config_cache: join(workDir, 'cache-401'),
          npm_config_fetch_retries: '0',
          npm_config_audit: 'false',
          npm_config_fund: 'false',
          npm_config_update_notifier: 'false',
        }),
        stderrStream: null,
        stdout: 'ignore',
      }),
    }),
    /npm ci failed with E401: authentication failed \(401 Unauthorized\)/,
  );
  assert.ok(
    requests.some(url => url === '/fake-pkg/-/fake-pkg-1.0.0.tgz'),
    `expected npm ci to fetch tarball via configured registry, got ${JSON.stringify(requests)}`,
  );

  // 4. Real npm ci E403 against configured registry is captured and surfaced with actionable guidance
  responseStatus = 403;
  requests.length = 0;
  await assert.rejects(
    () => setupLocal({
      nodeVersion: '24.0.0',
      npm: args => runNpmCapturingStderr(args, {
        cwd: workDir,
        env: cleanNpmEnv({
          npm_config_userconfig: emptyUserRc,
          npm_config_globalconfig: emptyGlobalRc,
          npm_config_registry: registryUrl,
          npm_config_cache: join(workDir, 'cache-403'),
          npm_config_fetch_retries: '0',
          npm_config_audit: 'false',
          npm_config_fund: 'false',
          npm_config_update_notifier: 'false',
        }),
        stderrStream: null,
        stdout: 'ignore',
      }),
    }),
    /npm ci failed with E403: access was denied \(403 Forbidden\)/,
  );
  assert.ok(
    requests.some(url => url === '/fake-pkg/-/fake-pkg-1.0.0.tgz'),
    `expected npm ci to fetch tarball via configured registry, got ${JSON.stringify(requests)}`,
  );
});
