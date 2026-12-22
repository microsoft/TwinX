// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { mkdirSync, mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import {
  clearAzureCliTokenCache,
  fetchAzureCliTokenWindows,
  isTransientMsalCacheLockError,
} from '../dist/auth/azure-cli-path.js';

test('fetchAzureCliTokenWindows retries transient MSAL lockfile contention with bounded jittered backoff and skips permanent/login errors', { skip: process.platform !== 'win32' }, async t => {
  const temp = mkdtempSync(join(tmpdir(), 'twin-az-lock-'));
  const wbin = join(temp, 'wbin');
  mkdirSync(wbin, { recursive: true });
  writeFileSync(join(wbin, 'az.cmd'), '');
  t.after(() => {
    clearAzureCliTokenCache();
    rmSync(temp, { recursive: true, force: true });
  });

  const lockTraceback = [
    'Traceback (most recent call last):',
    '  File ".../msal_extensions/cache_lock.py", line 45, in _try_to_create_lock_file',
    "PermissionError: [Errno 13] Permission denied: 'C:\\\\Users\\\\owner\\\\.azure\\\\msal_token_cache.bin.lockfile'",
  ].join('\n');

  assert.equal(isTransientMsalCacheLockError(lockTraceback), true);
  assert.equal(isTransientMsalCacheLockError("PermissionError: [Errno 13] Permission denied: 'C:\\Users\\u\\.azure\\msal_token_cache.bin.lockfile'"), true);
  assert.equal(isTransientMsalCacheLockError("PermissionError: [WinError 5] Access is denied: 'C:\\Users\\u\\.azure\\cliextensions\\azure-devops'"), false);
  assert.equal(isTransientMsalCacheLockError("ERROR: Please run 'az login' to setup account."), false);

  // Recovers after 2 transient lockfile failures with exponential + jittered backoff
  const expiresOn = Math.floor(Date.now() / 1000) + 3600;
  let attempts = 0;
  const delays = [];
  const tok = await fetchAzureCliTokenWindows(
    'api://11111111-1111-4111-8111-111111111111/.default',
    '22222222-2222-4222-8222-222222222222',
    undefined,
    10_000,
    async () => {
      attempts += 1;
      if (attempts <= 2) {
        return { stdout: '', stderr: lockTraceback, error: new Error('exit 1') };
      }
      return {
        stdout: JSON.stringify({ accessToken: 'recovered-after-lock', expires_on: expiresOn }),
        stderr: '',
        error: null,
      };
    },
    { ...process.env, PATH: wbin },
    {
      maxRetries: 3,
      baseDelayMs: 100,
      maxDelayMs: 1000,
      random: () => 0.5,
      sleep: async (ms) => { delays.push(ms); },
    },
  );
  assert.equal(tok.token, 'recovered-after-lock');
  assert.equal(attempts, 3);
  assert.deepEqual(delays, [150, 250], 'backoff should grow exponentially with jitter');

  // Bounded: stops after maxRetries and throws the underlying lockfile error
  let boundedAttempts = 0;
  await assert.rejects(
    fetchAzureCliTokenWindows(
      'api://11111111-1111-4111-8111-111111111111/.default',
      undefined,
      undefined,
      10_000,
      async () => {
        boundedAttempts += 1;
        return { stdout: '', stderr: lockTraceback, error: new Error('exit 1') };
      },
      { ...process.env, PATH: wbin },
      { maxRetries: 2, baseDelayMs: 10, maxDelayMs: 50, sleep: async () => {} },
    ),
    err => err.name === 'CredentialUnavailableError' && /msal_token_cache\.bin\.lockfile/.test(err.message),
  );
  assert.equal(boundedAttempts, 3, '1 initial attempt + 2 retries');

  // Never retries login errors or unrelated permission errors
  let loginAttempts = 0;
  await assert.rejects(
    fetchAzureCliTokenWindows(
      'api://11111111-1111-4111-8111-111111111111/.default',
      undefined,
      undefined,
      10_000,
      async () => {
        loginAttempts += 1;
        return { stdout: '', stderr: "ERROR: Please run 'az login' to setup account.", error: new Error('exit 1') };
      },
      { ...process.env, PATH: wbin },
      { maxRetries: 3, baseDelayMs: 10, sleep: async () => {} },
    ),
    err => err.name === 'CredentialUnavailableError' && /az login/.test(err.message),
  );
  assert.equal(loginAttempts, 1, 'login error must not be retried');

  let permAttempts = 0;
  await assert.rejects(
    fetchAzureCliTokenWindows(
      'api://11111111-1111-4111-8111-111111111111/.default',
      undefined,
      undefined,
      10_000,
      async () => {
        permAttempts += 1;
        return {
          stdout: '',
          stderr: "PermissionError: [WinError 5] Access is denied: 'C:\\Users\\owner\\.azure\\cliextensions\\azure-devops'",
          error: new Error('exit 1'),
        };
      },
      { ...process.env, PATH: wbin },
      { maxRetries: 3, baseDelayMs: 10, sleep: async () => {} },
    ),
    err => err.name === 'CredentialUnavailableError' && /cliextensions/.test(err.message),
  );
  assert.equal(permAttempts, 1, 'unrelated permanent permission error must not be retried');

  // Honors abortSignal during retry backoff
  const ac = new AbortController();
  let abortAttempts = 0;
  await assert.rejects(
    fetchAzureCliTokenWindows(
      'api://11111111-1111-4111-8111-111111111111/.default',
      undefined,
      { abortSignal: ac.signal },
      10_000,
      async () => {
        abortAttempts += 1;
        return { stdout: '', stderr: lockTraceback, error: new Error('exit 1') };
      },
      { ...process.env, PATH: wbin },
      {
        maxRetries: 3,
        baseDelayMs: 5000,
        sleep: () => new Promise(() => {
          setTimeout(() => ac.abort(new Error('cancelled')), 10);
        }),
      },
    ),
    err => err.message === 'cancelled',
  );
  assert.equal(abortAttempts, 1);
});
