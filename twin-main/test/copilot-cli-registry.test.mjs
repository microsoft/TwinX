// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import childProcess from 'node:child_process';
import { EventEmitter } from 'node:events';
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { syncBuiltinESMExports } from 'node:module';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { PassThrough } from 'node:stream';
import { test } from 'node:test';

async function runInstallFlow(t, configuredRegistry, caseId) {
  const root = mkdtempSync(join(tmpdir(), 'twin-cli-registry-'));
  const prevTwinRegistry = process.env.TWIN_NPM_REGISTRY;
  if (configuredRegistry === undefined) delete process.env.TWIN_NPM_REGISTRY;
  else process.env.TWIN_NPM_REGISTRY = configuredRegistry;
  const registryEnv = Object.entries(process.env).filter(([key]) => /^npm_config_registry$/i.test(key));
  const npmrc = 'registry=https://example.test/original/\n';
  writeFileSync(join(root, '.npmrc'), npmrc);
  writeFileSync(join(root, 'package.json'), JSON.stringify({
    name: 'twin-main',
    dependencies: { '@github/copilot': '1.0.97' },
  }));
  const calls = [];
  const fetchMock = t.mock.method(globalThis, 'fetch', async () => new Response(null, { status: 200 }));
  const spawnMock = t.mock.method(childProcess, 'spawn', (command, args, options) => {
    calls.push({ command, args, options });
    const child = new EventEmitter();
    child.stdout = new PassThrough();
    child.stderr = new PassThrough();
    queueMicrotask(() => {
      if (args[0] === 'view') {
        child.stdout.end(JSON.stringify(['1.0.97', '1.0.98']));
        child.emit('close', 0);
      } else {
        child.stderr.end(`npm error code ${calls.length === 1 ? 'ETARGET' : 'EACCES'}`);
        child.emit('close', 1);
      }
    });
    return child;
  });
  syncBuiltinESMExports();
  try {
    const { installCopilotCli } = await import(`../dist/agent/sdk-manager.js?case=${caseId}`);
    return {
      root, calls, registryEnv, npmrc,
      run: () => installCopilotCli(root),
      cleanup: () => {
        fetchMock.mock.restore();
        spawnMock.mock.restore();
        syncBuiltinESMExports();
        if (prevTwinRegistry === undefined) delete process.env.TWIN_NPM_REGISTRY;
        else process.env.TWIN_NPM_REGISTRY = prevTwinRegistry;
        rmSync(root, { recursive: true, force: true });
      },
    };
  } catch (err) {
    fetchMock.mock.restore();
    spawnMock.mock.restore();
    syncBuiltinESMExports();
    if (prevTwinRegistry === undefined) delete process.env.TWIN_NPM_REGISTRY;
    else process.env.TWIN_NPM_REGISTRY = prevTwinRegistry;
    rmSync(root, { recursive: true, force: true });
    throw err;
  }
}

test('CLI install, compatible-version lookup, and fallback omit --registry by default without changing user configuration', async t => {
  const ctx = await runInstallFlow(t, undefined, 'default');
  try {
    await assert.rejects(ctx.run(), /EACCES/);
    assert.deepEqual(ctx.calls.map(call => call.args[0]), ['install', 'view', 'install']);
    for (const call of ctx.calls) {
      assert.equal(call.command, 'npm');
      assert.equal(call.args.some(arg => arg.startsWith('--registry=')), false);
      assert.equal(call.options.cwd, ctx.root);
    }
    assert.ok(ctx.calls[2].args.includes('@github/copilot@1.0.98'));
    assert.deepEqual(Object.entries(process.env).filter(([key]) => /^npm_config_registry$/i.test(key)), ctx.registryEnv);
    assert.equal(readFileSync(join(ctx.root, '.npmrc'), 'utf8'), ctx.npmrc);
  } finally { ctx.cleanup(); }
});

test('CLI install, compatible-version lookup, and fallback forward TWIN_NPM_REGISTRY when configured', async t => {
  const mirror = 'https://mirror.example.test/npm/';
  const ctx = await runInstallFlow(t, mirror, 'override');
  try {
    await assert.rejects(ctx.run(), /EACCES/);
    assert.deepEqual(ctx.calls.map(call => call.args[0]), ['install', 'view', 'install']);
    for (const call of ctx.calls) {
      assert.equal(call.command, 'npm');
      assert.ok(call.args.includes(`--registry=${mirror}`));
      assert.equal(call.options.cwd, ctx.root);
    }
    assert.deepEqual(Object.entries(process.env).filter(([key]) => /^npm_config_registry$/i.test(key)), ctx.registryEnv);
    assert.equal(readFileSync(join(ctx.root, '.npmrc'), 'utf8'), ctx.npmrc);
  } finally { ctx.cleanup(); }
});

test('CLI install rejects invalid TWIN_NPM_REGISTRY before spawning npm', async t => {
  const ctx = await runInstallFlow(t, 'file:///tmp/bad', 'invalid');
  try {
    await assert.rejects(ctx.run(), /TWIN_NPM_REGISTRY/);
    assert.equal(ctx.calls.length, 0);
  } finally { ctx.cleanup(); }
});

async function runCustomInstallScenario(t, caseId, { pkgSubdir = [], onSpawn, onFetch = async () => new Response(null, { status: 200 }) }) {
  const base = mkdtempSync(join(tmpdir(), 'twin-cli-err-'));
  const root = pkgSubdir.length ? join(base, ...pkgSubdir) : base;
  mkdirSync(root, { recursive: true });
  const prevTwinRegistry = process.env.TWIN_NPM_REGISTRY;
  delete process.env.TWIN_NPM_REGISTRY;
  writeFileSync(join(root, 'package.json'), JSON.stringify({
    name: 'twin-main',
    dependencies: { '@github/copilot': '1.0.115' },
  }));
  const calls = [];
  const fetchMock = t.mock.method(globalThis, 'fetch', onFetch);
  const spawnMock = t.mock.method(childProcess, 'spawn', (command, args, options) => {
    const callIndex = calls.length;
    calls.push({ command, args, options });
    const child = new EventEmitter();
    child.stdout = new PassThrough();
    child.stderr = new PassThrough();
    queueMicrotask(() => onSpawn(child, { command, args, options, callIndex }));
    return child;
  });
  syncBuiltinESMExports();
  try {
    const mod = await import(`../dist/agent/sdk-manager.js?case=${caseId}`);
    return {
      root,
      calls,
      mod,
      cleanup: () => {
        fetchMock.mock.restore();
        spawnMock.mock.restore();
        syncBuiltinESMExports();
        if (prevTwinRegistry === undefined) delete process.env.TWIN_NPM_REGISTRY;
        else process.env.TWIN_NPM_REGISTRY = prevTwinRegistry;
        rmSync(base, { recursive: true, force: true });
      },
    };
  } catch (err) {
    fetchMock.mock.restore();
    spawnMock.mock.restore();
    syncBuiltinESMExports();
    if (prevTwinRegistry === undefined) delete process.env.TWIN_NPM_REGISTRY;
    else process.env.TWIN_NPM_REGISTRY = prevTwinRegistry;
    rmSync(base, { recursive: true, force: true });
    throw err;
  }
}

test('E401 auth failure skips blind retry, extracts npm error over warnings, and formats recovery command as inline code', async t => {
  const stderr = [
    'npm warn Unknown user config "always-auth". This will stop working in the next major version of npm. See `npm help npmrc` for supported config options.',
    'npm warn Unknown user config "email". This will stop working in the next major version of npm. See `npm help npmrc` for supported config options.',
    'npm error code E401',
    'npm error 401 Unauthorized - GET https://pkgs.dev.azure.com/org/_packaging/feed/npm/registry/@github%2fcopilot',
    'npm error A complete log of this run can be found in: C:\\Users\\alice\\AppData\\Local\\npm-cache\\_logs\\2026-12-08.log',
  ].join('\n');
  const ctx = await runCustomInstallScenario(t, 'e401-no-retry', {
    pkgSubdir: ['.twin', 'twin-main-0.8.39'],
    onSpawn: (child) => {
      child.stderr.end(stderr);
      child.emit('close', 1);
    },
  });
  try {
    const plainRecovery = ctx.mod.copilotRecoveryCommand(ctx.root);
    assert.equal(plainRecovery.includes('`'), false, 'copilotRecoveryCommand stays plain text for clipboard/logs');

    let firstErr;
    await assert.rejects(ctx.mod.installCopilotCli(ctx.root), (err) => {
      firstErr = err;
      return true;
    });
    assert.equal(ctx.calls.length, 1, 'E401 must skip both npm view and --prefer-offline retry');
    assert.match(firstErr.message, /\(E401\)/);
    assert.match(firstErr.message, /401 Unauthorized - GET https:\/\/pkgs\.dev\.azure\.com\/org\/_packaging\/feed\/npm\/registry\/@github%2fcopilot/);
    assert.doesNotMatch(firstErr.message, /npm warn/i);
    assert.doesNotMatch(firstErr.message, /A complete log of this run/i);
    assert.match(firstErr.message, /`~\/\.npmrc`/);
    assert.match(firstErr.message, /`TWIN_NPM_REGISTRY`/);
    assert.doesNotMatch(firstErr.message, /registry\.npmjs\.org/i);
    assert.ok(
      firstErr.message.includes(`\`${plainRecovery}\``),
      `expected inline-code recovery command in error message, got: ${firstErr.message}`,
    );

    const recorded = ctx.mod.getLastInstallError();
    assert.equal(recorded?.npmCode, 'E401');
    assert.match(recorded?.stderr ?? '', /401 Unauthorized/);
    assert.doesNotMatch(recorded?.stderr ?? '', /npm warn/i);

    // Subsequent turn within backoff window must also preserve E401 guidance and inline code.
    let backoffErr;
    await assert.rejects(ctx.mod.installCopilotCli(ctx.root), (err) => {
      backoffErr = err;
      return true;
    });
    assert.equal(ctx.calls.length, 1, 'backoff must not spawn npm again');
    assert.match(backoffErr.message, /backing off \d+s before retry/);
    assert.match(backoffErr.message, /`~\/\.npmrc`/);
    assert.match(backoffErr.message, /`TWIN_NPM_REGISTRY`/);
    assert.ok(backoffErr.message.includes(`\`${plainRecovery}\``));
  } finally { ctx.cleanup(); }
});

test('legacy npm ERR! 401 Unauthorized without explicit code line is classified as E401 and skips retry', async t => {
  const ctx = await runCustomInstallScenario(t, 'e401-legacy-err', {
    onSpawn: (child) => {
      child.stderr.end([
        'npm WARN config global `--global`, `--local` are deprecated.',
        'npm ERR! 401 Unauthorized - GET https://private.example.test/npm/@github%2fcopilot',
      ].join('\n'));
      child.emit('close', 1);
    },
  });
  try {
    let err;
    await assert.rejects(ctx.mod.installCopilotCli(ctx.root), (e) => {
      err = e;
      return true;
    });
    assert.equal(ctx.calls.length, 1);
    assert.match(err.message, /\(E401\)/);
    assert.match(err.message, /npm ERR! 401 Unauthorized - GET https:\/\/private\.example\.test/);
    assert.match(err.message, /`TWIN_NPM_REGISTRY`/);
  } finally { ctx.cleanup(); }
});

test('non-E401 transient failure still retries once without --prefer-offline and wraps Fix command in inline code', async t => {
  const ctx = await runCustomInstallScenario(t, 'transient-retry', {
    pkgSubdir: ['.twin', 'twin-main-0.8.39'],
    onSpawn: (child) => {
      child.stderr.end([
        'npm warn Unknown user config "always-auth". This will stop working in the next major version of npm.',
        'npm error code ECONNRESET',
        'npm error request to https://mirror.example.test/npm/@github%2fcopilot failed',
      ].join('\n'));
      child.emit('close', 1);
    },
  });
  try {
    const plainRecovery = ctx.mod.copilotRecoveryCommand(ctx.root);
    let err;
    await assert.rejects(ctx.mod.installCopilotCli(ctx.root), (e) => {
      err = e;
      return true;
    });
    assert.equal(ctx.calls.length, 2, 'non-E401 failure should retry once without --prefer-offline');
    assert.equal(ctx.calls[0].args.includes('--prefer-offline'), true);
    assert.equal(ctx.calls[1].args.includes('--prefer-offline'), false);
    assert.match(err.message, /\(ECONNRESET\)/);
    assert.doesNotMatch(err.message, /npm warn/i);
    assert.ok(err.message.includes(`Fix: \`${plainRecovery}\``));
  } finally { ctx.cleanup(); }
});

test('extractNpmErrorSummary prioritizes error lines, redacts credentials/tokens before truncation, and neutralizes backticks', async () => {
  const { extractNpmErrorSummary } = await import('../dist/agent/sdk-manager.js?case=summary-unit');
  const noisyWithSecrets = [
    'npm warn ' + 'w'.repeat(350),
    'npm error code E401',
    'npm error 401 Unauthorized - GET https://alice:supersecretpass@feed.example.test/npm/pkg?token=secretQueryTok Authorization: Bearer eyJhbGciOiJIUzI1NiJ9.eyJzdWIiOiIxMjMifQ.sig123 npm_abcdef1234567890 //feed.example.test/:_authToken=npmrcSecretVal _password=b64PasswordVal',
    'npm error A complete log of this run can be found in: /tmp/npm.log',
  ].join('\n');

  const summary = extractNpmErrorSummary(noisyWithSecrets, 300);
  assert.ok(summary.length <= 300, `expected <= 300 chars, got ${summary.length}`);
  assert.match(summary, /npm error code E401/);
  assert.match(summary, /https:\/\/feed\.example\.test\/npm\/pkg/);
  for (const secret of ['supersecretpass', 'secretQueryTok', 'eyJhbGciOi', 'npm_abcdef1234567890', 'npmrcSecretVal', 'b64PasswordVal']) {
    assert.equal(summary.includes(secret), false, `secret leaked in summary: ${secret}`);
  }
  assert.doesNotMatch(summary, /npm warn/i);

  const unclosedBacktick = extractNpmErrorSummary(
    `npm error See \`npm help npmrc\` and \`${'x'.repeat(350)}\``,
    300,
  );
  assert.equal(unclosedBacktick.includes('`'), false, 'backticks must not remain to break trailing Markdown code spans');

  const legacyErrOverNotice = extractNpmErrorSummary([
    'npm WARN config global `--global`, `--local` are deprecated.',
    'npm notice New major version of npm available! 10.0.0 -> 11.0.0',
    'npm ERR!',
    'npm ERR! 401 Unauthorized - GET https://private.example.test/npm/@github%2fcopilot',
    'npm ERR! A complete log of this run can be found in: /tmp/npm-legacy.log',
  ].join('\n'));
  assert.equal(
    legacyErrOverNotice,
    'npm ERR! 401 Unauthorized - GET https://private.example.test/npm/@github%2fcopilot',
  );

  assert.equal(extractNpmErrorSummary('npm warn only warning line\n'), 'npm warn only warning line');
  assert.equal(extractNpmErrorSummary('   \n  '), '');
});

test('TLS preflight failure fails fast with 0 npm spawns and suggests TWIN_NPM_REGISTRY', async t => {
  const tlsCause = Object.assign(
    new Error('write EPROTO: ssl/tls alert handshake failure'),
    { code: 'ERR_SSL_SSL/TLS_ALERT_HANDSHAKE_FAILURE' },
  );
  const ctx = await runCustomInstallScenario(t, 'preflight-tls-block', {
    pkgSubdir: ['.twin', 'twin-main-0.9.45'],
    onFetch: async () => { throw new TypeError('fetch failed', { cause: tlsCause }); },
    onSpawn: () => { throw new Error('npm must not spawn when preflight fails'); },
  });
  try {
    let err;
    await assert.rejects(ctx.mod.installCopilotCli(ctx.root), (e) => {
      err = e;
      return true;
    });
    assert.equal(ctx.calls.length, 0, 'preflight TLS failure must not spawn npm');
    assert.match(err.message, /ERR_SSL_SSL\/TLS_ALERT_HANDSHAKE_FAILURE/);
    assert.match(err.message, /`TWIN_NPM_REGISTRY`/);
    assert.match(err.message, /`~\/\.npmrc`/);
    const recorded = ctx.mod.getLastInstallError();
    assert.equal(recorded?.npmCode, 'ERR_SSL_SSL/TLS_ALERT_HANDSHAKE_FAILURE');
    assert.equal(recorded?.kind, 'connectivity');
    assert.match(ctx.mod.formatInstallFailureGuidance(recorded), /TWIN_NPM_REGISTRY/);
  } finally { ctx.cleanup(); }
});

test('TLS handshake failure during npm install skips blind retry and preserves full error code', async t => {
  const ctx = await runCustomInstallScenario(t, 'npm-tls-no-retry', {
    pkgSubdir: ['.twin', 'twin-main-0.9.45'],
    onSpawn: (child) => {
      child.stderr.end([
        'npm error code ERR_SSL_SSL/TLS_ALERT_HANDSHAKE_FAILURE',
        'npm error request to https://registry.npmjs.org/@github%2fcopilot failed, reason: ssl/tls alert handshake failure',
      ].join('\n'));
      child.emit('close', 1);
    },
  });
  try {
    let err;
    await assert.rejects(ctx.mod.installCopilotCli(ctx.root), (e) => {
      err = e;
      return true;
    });
    assert.equal(ctx.calls.length, 1, 'deterministic TLS failure must skip --prefer-offline retry');
    assert.match(err.message, /\(ERR_SSL_SSL\/TLS_ALERT_HANDSHAKE_FAILURE\)/);
    assert.match(err.message, /`TWIN_NPM_REGISTRY`/);
    assert.equal(ctx.mod.getLastInstallError()?.kind, 'connectivity');
  } finally { ctx.cleanup(); }
});

test('installCopilotCli reuses persisted ~/.twin/npm-registry.json when user has no npm config', async t => {
  const twinHome = mkdtempSync(join(tmpdir(), 'twin-home-persisted-'));
  const deployed = 'https://deployed-mirror.example.test/npm/';
  writeFileSync(join(twinHome, 'npm-registry.json'), JSON.stringify({ defaultNpmRegistry: deployed }));
  const prevEnv = {
    TWIN_HOME: process.env.TWIN_HOME,
    NPM_CONFIG_USERCONFIG: process.env.NPM_CONFIG_USERCONFIG,
    NPM_CONFIG_GLOBALCONFIG: process.env.NPM_CONFIG_GLOBALCONFIG,
    npm_config_registry: process.env.npm_config_registry,
  };
  process.env.TWIN_HOME = twinHome;
  process.env.NPM_CONFIG_USERCONFIG = join(twinHome, 'missing-user.npmrc');
  process.env.NPM_CONFIG_GLOBALCONFIG = join(twinHome, 'missing-global.npmrc');
  delete process.env.npm_config_registry;
  const probedUrls = [];
  const ctx = await runCustomInstallScenario(t, 'persisted-registry-reuse', {
    onFetch: async (url) => {
      probedUrls.push(String(url));
      return new Response(null, { status: 200 });
    },
    onSpawn: (child) => {
      child.stderr.end('npm error code EACCES');
      child.emit('close', 1);
    },
  });
  try {
    await assert.rejects(ctx.mod.installCopilotCli(ctx.root), /EACCES/);
    assert.deepEqual(probedUrls, [deployed]);
    assert.ok(ctx.calls[0].args.includes(`--registry=${deployed}`));
  } finally {
    ctx.cleanup();
    for (const [k, v] of Object.entries(prevEnv)) {
      if (v === undefined) delete process.env[k];
      else process.env[k] = v;
    }
    rmSync(twinHome, { recursive: true, force: true });
  }
});

test('installCopilotCli skips preflight in npm offline mode and honors last registry= entry in .npmrc', async t => {
  const prevOffline = process.env.npm_config_offline;
  process.env.npm_config_offline = 'true';
  let fetchCalls = 0;
  const ctxOffline = await runCustomInstallScenario(t, 'offline-skips-preflight', {
    onFetch: async () => {
      fetchCalls += 1;
      throw new Error('preflight must not run in npm offline mode');
    },
    onSpawn: (child) => {
      child.stderr.end('npm error code ENOTCACHED');
      child.emit('close', 1);
    },
  });
  try {
    await assert.rejects(ctxOffline.mod.installCopilotCli(ctxOffline.root), /ENOTCACHED/);
    assert.equal(fetchCalls, 0, 'npm_config_offline=true must skip preflight network HEAD probe');
    assert.ok(ctxOffline.calls.length >= 1, 'npm install must still run for cached attempt');
  } finally {
    ctxOffline.cleanup();
    if (prevOffline === undefined) delete process.env.npm_config_offline;
    else process.env.npm_config_offline = prevOffline;
  }

  // .npmrc offline=true with inline `#` and `;` comments must also issue 0 preflight probes.
  for (const [label, line] of [
    ['hash-comment', 'offline=true # cache only\n'],
    ['semi-comment', 'offline=true ; cache only\n'],
  ]) {
    let commentFetchCalls = 0;
    const prevOff = process.env.npm_config_offline;
    delete process.env.npm_config_offline;
    const ctxComment = await runCustomInstallScenario(t, `offline-${label}`, {
      onFetch: async () => {
        commentFetchCalls += 1;
        throw new Error(`preflight must not run for ${label}`);
      },
      onSpawn: (child) => {
        child.stderr.end('npm error code ENOTCACHED');
        child.emit('close', 1);
      },
    });
    try {
      writeFileSync(join(ctxComment.root, '.npmrc'), line);
      await assert.rejects(ctxComment.mod.installCopilotCli(ctxComment.root), /ENOTCACHED/);
      assert.equal(commentFetchCalls, 0, `${label} must issue 0 preflight probes`);
      assert.ok(ctxComment.calls.length >= 1, `${label} must still let npm attempt cached install`);
    } finally {
      ctxComment.cleanup();
      if (prevOff === undefined) delete process.env.npm_config_offline;
      else process.env.npm_config_offline = prevOff;
    }
  }

  // Two registry= lines in one .npmrc (blocked public first, working mirror last): preflight must probe the last entry.
  const prevUserConfig = process.env.NPM_CONFIG_USERCONFIG;
  const prevEnvRegistry = process.env.npm_config_registry;
  const probedUrls = [];
  const ctxDup = await runCustomInstallScenario(t, 'dup-npmrc-last-wins', {
    onFetch: async (url) => {
      probedUrls.push(String(url));
      if (new URL(String(url)).hostname === 'registry.npmjs.org') {
        throw new TypeError('fetch failed', { cause: Object.assign(new Error('blocked'), { code: 'ERR_SSL_SSL/TLS_ALERT_HANDSHAKE_FAILURE' }) });
      }
      return new Response(null, { status: 200 });
    },
    onSpawn: (child) => {
      child.stderr.end('npm error code EACCES');
      child.emit('close', 1);
    },
  });
  try {
    delete process.env.npm_config_registry;
    writeFileSync(
      join(ctxDup.root, '.npmrc'),
      'registry=https://registry.npmjs.org/\nregistry=https://working-mirror.example.test/npm/\n',
    );
    await assert.rejects(ctxDup.mod.installCopilotCli(ctxDup.root), /EACCES/);
    assert.deepEqual(probedUrls, ['https://working-mirror.example.test/npm/']);
    assert.ok(ctxDup.calls.length >= 1);
  } finally {
    ctxDup.cleanup();
    if (prevUserConfig === undefined) delete process.env.NPM_CONFIG_USERCONFIG;
    else process.env.NPM_CONFIG_USERCONFIG = prevUserConfig;
    if (prevEnvRegistry === undefined) delete process.env.npm_config_registry;
    else process.env.npm_config_registry = prevEnvRegistry;
  }
});
