// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { assignIdentityWithPolling, isArmTimeout, AzureOps } from '../dist/portal/azure-ops.js';
import { DefaultAzureCredential } from '@azure/identity';

const timeout = () => new DOMException('request timed out', 'TimeoutError');
function fixture() {
  let time = 0;
  const checks = [];
  return {
    checks,
    now: () => time,
    sleep: async ms => { time += ms; },
    patch: async () => { throw timeout(); },
    isAttached: async () => { checks.push(time); return false; },
  };
}

test('successful PATCH keeps the existing fast path', async () => {
  await assignIdentityWithPolling({
    patch: async () => {},
    isAttached: async () => assert.fail('no polling after success'),
    sleep: async () => assert.fail('no delay after success'),
  });
});

test('timeout polls once per minute and returns as soon as binding is confirmed', async () => {
  const ops = fixture();
  let patches = 0;
  ops.patch = async () => { patches++; throw timeout(); };
  ops.isAttached = async () => { ops.checks.push(ops.now()); return ops.checks.length === 3; };
  await assignIdentityWithPolling(ops);
  assert.equal(patches, 1);
  assert.deepEqual(ops.checks, [60_000, 120_000, 180_000]);
});

test('missing binding terminates at the 15 minute deadline', async () => {
  const ops = fixture();
  await assert.rejects(assignIdentityWithPolling(ops), /within 15 minutes/);
  assert.equal(ops.now(), 900_000);
  assert.equal(ops.checks.length, 14);
});

test('query timeouts do not reset the deadline; non-timeout errors propagate', async () => {
  const ops = fixture();
  ops.isAttached = async () => { await ops.sleep(30_000); throw timeout(); };
  await assert.rejects(assignIdentityWithPolling(ops), /within 15 minutes/);
  assert.equal(ops.now(), 900_000);
  const forbidden = new Error('Forbidden');
  await assert.rejects(assignIdentityWithPolling({
    ...fixture(), patch: async () => { throw forbidden; },
  }), error => error === forbidden);
  await assert.rejects(assignIdentityWithPolling({
    ...fixture(), isAttached: async () => { throw forbidden; },
  }), error => error === forbidden);
});

test('transport timeout causes are recognized, arbitrary errors are not', () => {
  assert.equal(isArmTimeout(new TypeError('fetch failed', {
    cause: Object.assign(new Error('headers timeout'), { code: 'UND_ERR_HEADERS_TIMEOUT' }),
  })), true);
  assert.equal(isArmTimeout(new Error('some other timeout-looking message')), false);
});

test('ARM PATCH 504 triggers read-only checks on the exact identity', async t => {
  t.mock.method(DefaultAzureCredential.prototype, 'getToken', async () => ({ token: 'unit-test', expiresOnTimestamp: 1 }));
  t.mock.timers.enable({ apis: ['setTimeout', 'Date'] });
  const calls = [];
  t.mock.method(globalThis, 'fetch', async (url, options) => {
    calls.push({ url, method: options.method });
    if (options.method === 'PATCH') {
      return new Response(JSON.stringify({ error: { code: 'GatewayTimeout' } }), { status: 504 });
    }
    return Response.json({ identity: { userAssignedIdentities: { '/IDENTITY/EXPECTED': {} } } });
  });

  const azure = new AzureOps({ azureSubscriptionId: 's', azureResourceGroup: 'rg' });
  t.mock.method(azure, 'thisWebAppPath', async () => '/webapp');
  const pending = azure.assignIdentityToThisWebApp('/identity/expected');
  // Drain fetch/body promises before advancing the minute timer.
  for (let i = 0; i < 30; i++) await Promise.resolve();
  t.mock.timers.tick(60_000);
  await pending;
  assert.deepEqual(calls.map(call => call.method), ['PATCH', 'GET']);
  assert.ok(calls.every(call => call.url === 'https://management.azure.com/webapp?api-version=2023-12-01'));
});

test('provider-target PATCH is additive and confirms actual attach and detach before returning', async t => {
  t.mock.method(DefaultAzureCredential.prototype, 'getToken', async () => ({ token: 'unit-test', expiresOnTimestamp: 1 }));
  const identities = { '/identity/unrelated': { clientId: 'unrelated' } };
  const calls = [];
  t.mock.method(globalThis, 'fetch', async (url, options) => {
    calls.push({ url, method: options.method, body: options.body ? JSON.parse(options.body) : null });
    if (options.method === 'PATCH') {
      for (const [id, value] of Object.entries(JSON.parse(options.body).identity.userAssignedIdentities)) {
        if (value === null) delete identities[id]; else identities[id] = value;
      }
      return new Response(null, { status: 202 });
    }
    return Response.json({ identity: { type: 'SystemAssigned, UserAssigned', userAssignedIdentities: identities } });
  });
  const azure = new AzureOps({});
  await azure.setIdentityBinding('/identity/selected', true, '/provider-site');
  await azure.setIdentityBinding('/identity/selected', false, '/provider-site');
  assert.deepEqual(calls.map(c => c.method), ['GET', 'PATCH', 'GET', 'GET', 'PATCH', 'GET']);
  assert.ok(calls.every(c => c.url === 'https://management.azure.com/provider-site?api-version=2023-12-01'));
  assert.deepEqual(calls[1].body.identity.userAssignedIdentities, { '/identity/selected': {} });
  assert.deepEqual(calls[4].body.identity.userAssignedIdentities, { '/identity/selected': null });
  assert.ok('/identity/unrelated' in identities);
});

test('armUrl rejects origin overrides, traversal, and control characters', async () => {
  const { armUrl } = await import('../dist/portal/azure-ops.js');
  assert.equal(
    armUrl('/subscriptions/sub-1/resourceGroups/rg-1/providers/Microsoft.Web/sites/app?api-version=2023-12-01'),
    'https://management.azure.com/subscriptions/sub-1/resourceGroups/rg-1/providers/Microsoft.Web/sites/app?api-version=2023-12-01',
  );
  for (const bad of [
    'https://169.254.169.254/latest/meta-data/',
    '//169.254.169.254/meta',
    '/subscriptions/sub-1/../../evil',
    '/subscriptions\\evil',
    '/@evil.example/path',
    '/subscriptions/sub-1\r\nX-Injected: 1',
  ]) {
    assert.throws(() => armUrl(bad), /Invalid Azure Management/);
  }
});
