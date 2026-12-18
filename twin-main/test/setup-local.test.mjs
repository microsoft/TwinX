import assert from 'node:assert/strict';
import { join } from 'node:path';
import test from 'node:test';
import { setupLocal } from '../scripts/setup-local.mjs';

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

test('setup builds from the public lockfile, checks the local CLI and only prints startup steps', async () => {
  const { calls, output, run } = fixture();
  await run();
  assert.deepEqual(calls[0].slice(0, 2), ['npm', 'ci']);
  assert.ok(calls[0].includes('--registry=https://registry.npmjs.org/'));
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
