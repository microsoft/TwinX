// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { setTimeout as delay } from 'node:timers/promises';
import { peerReadScope } from '../dist/peer/read-scope.js';

import {
  PeerRoutingConflictError,
  PeerRoutingStore,
  PeerRoutingValidationError,
} from '../dist/peer/routing-store.js';
import {
  PeerCentralRouter,
  PeerRouteNotConfiguredError,
} from '../dist/peer/routing.js';

const PEER_OID = '580c33e3-9cf9-4035-b19a-9c7e033adaa7';
const PROD_OID = '680c33e3-9cf9-4035-b19a-9c7e033adaa7';
const SCOPE = '19:0401faac028142488c378e9e3973afcc@thread.v2';

function configuredInput() {
  return {
    services: {
      test: {
        url: 'https://contoso-peer-test.azurewebsites.net',
        callerOid: PEER_OID,
      },
    },
    managementServiceKey: 'test',
    conversationRoutes: { [SCOPE]: 'test' },
  };
}

test('Peer routing persists only explicit services and exact conversation routes', async () => {
  const store = PeerRoutingStore.memory();
  const initial = await store.read();
  const saved = await store.update(configuredInput(), initial.revision);

  assert.equal(saved.services.test.url, 'https://contoso-peer-test.azurewebsites.net');
  assert.equal(saved.conversationRoutes[SCOPE], 'test');
  assert.equal(saved.services.prod, undefined);
  assert.notEqual(saved.revision, initial.revision);
});

test('Peer routing rejects unknown, unconfigured, wildcard, and non-origin values', async () => {
  const initial = await PeerRoutingStore.memory().read();
  const invalid = [
    { ...configuredInput(), conversationRoutes: { [SCOPE]: 'prod' } },
    { ...configuredInput(), conversationRoutes: { '*': 'test' } },
    { ...configuredInput(), services: { qa: configuredInput().services.test } },
    {
      ...configuredInput(),
      services: { test: { ...configuredInput().services.test, url: 'https://peer.test/path' } },
    },
    {
      ...configuredInput(),
      services: {
        ...configuredInput().services,
        prod: {
          url: 'https://peer-prod.example.test',
          callerOid: PEER_OID,
        },
      },
    },
  ];
  for (const input of invalid) {
    const store = PeerRoutingStore.memory();
    await assert.rejects(
      store.update(input, initial.revision),
      PeerRoutingValidationError,
    );
  }
});

test('Peer routing update uses optimistic revisions', async () => {
  const store = PeerRoutingStore.memory();
  const initial = await store.read();
  await store.update(configuredInput(), initial.revision);
  await assert.rejects(
    store.update(configuredInput(), initial.revision),
    PeerRoutingConflictError,
  );
});

test('Peer router fails closed for unmapped and unconfigured scopes', async () => {
  const store = PeerRoutingStore.memory();
  const router = new PeerCentralRouter(
    store,
    { async getToken() { throw new Error('must not mint a token'); } },
    'api://peer',
  );
  await assert.rejects(router.forScope(SCOPE), PeerRouteNotConfiguredError);
  await assert.rejects(router.forManagement(), PeerRouteNotConfiguredError);
  assert.equal(await router.isAllowedCaller(PEER_OID), false);
});

test('Peer router binds inbound caller to the exact selected service', async () => {
  const store = PeerRoutingStore.memory(configuredInput());
  const router = new PeerCentralRouter(
    store,
    { async getToken() { throw new Error('not used'); } },
    'api://peer',
  );
  assert.equal(await router.isAllowedCaller(PEER_OID), true);
  await router.assertScopeCaller(SCOPE, PEER_OID.toUpperCase());
  await assert.rejects(
    router.assertScopeCaller(SCOPE, '11111111-2222-4333-8444-555555555555'),
    PeerRouteNotConfiguredError,
  );
});

test('Peer router defaults unmapped scopes to prod and preserves exact test routes', async () => {
  const input = configuredInput();
  input.services.prod = {
    url: 'https://contoso-peer-prod.azurewebsites.net',
    callerOid: PROD_OID,
  };
  const router = new PeerCentralRouter(
    PeerRoutingStore.memory(input),
    { async getToken() { throw new Error('not used'); } },
    'api://peer',
  );
  assert.equal((await router.forScope('19:ordinary@thread.v2')).key, 'prod');
  assert.equal((await router.forScope(SCOPE)).key, 'test');
  await router.assertScopeCaller('19:ordinary@thread.v2', PROD_OID);
});

test('one explicit channel route covers its threads but never another channel', async () => {
  const channel = '19:channel@thread.tacv2';
  const store = PeerRoutingStore.memory({
    ...configuredInput(), conversationRoutes: { [channel]: 'test' },
  });
  const router = new PeerCentralRouter(store, { async getToken() { throw new Error('not used'); } }, 'api://peer');
  await router.assertScopeCaller(`${channel};messageid=123`, PEER_OID);
  await router.assertScopeCaller(`${channel};messageid=456`, PEER_OID);
  await assert.rejects(router.forScope('19:other@thread.tacv2;messageid=123'), PeerRouteNotConfiguredError);
});

test('Network management routing shares a request snapshot without caching inbound authorization or later requests', async t => {
  const input = configuredInput();
  input.services.prod = { url: 'https://peer-prod.example.test', callerOid: PROD_OID };
  const store = PeerRoutingStore.memory(input);
  const initial = await store.read();
  const originalRead = store.read.bind(store);
  let reads = 0;
  t.mock.method(store, 'read', async () => { reads++; await delay(5); return originalRead(); });
  const router = new PeerCentralRouter(store, { async getToken() { throw new Error('not used'); } }, 'api://peer');
  const scoped = action => peerReadScope.run({ active: true, routing: new Map(), metadata: new Map() }, action);
  await scoped(async () => {
    const results = await Promise.all(Array.from({ length: 12 }, () => router.forManagement('test')));
    assert.equal(reads, 1);
    assert.ok(results.every(result => result.config.url === input.services.test.url));
    assert.notEqual((await router.forManagement('prod')).central, results[0].central);
    await store.update({
      ...input, services: { ...input.services, test: { ...input.services.test, url: 'https://new-peer.example.test' } },
    }, initial.revision);
    assert.equal((await router.forManagement('test')).config.url, input.services.test.url);
    assert.equal((await router.forScope(SCOPE)).config.url, 'https://new-peer.example.test');
    assert.equal(reads, 2, 'inbound scope lookup remains fresh');
  });
  await scoped(async () => {
    assert.equal((await router.forManagement('test')).config.url, 'https://new-peer.example.test');
    assert.equal(reads, 3);
    await assert.rejects(router.forManagement('missing'), PeerRouteNotConfiguredError);
  });
  await Promise.all([scoped(() => router.forManagement('test')), scoped(() => router.forManagement('test'))]);
  assert.equal(reads, 5, 'concurrent requests do not share snapshots');
  await router.forManagement('test');
  await router.forManagement('test');
  assert.equal(reads, 7, 'outside Network scope behavior is unchanged');
});

test('failed Network routing reads propagate to all waiters and can be retried', async t => {
  const store = PeerRoutingStore.memory(configuredInput());
  const originalRead = store.read.bind(store);
  const failure = new Error('database read failed');
  let reads = 0;
  t.mock.method(store, 'read', async () => {
    reads++;
    await delay(5);
    if (reads === 1) throw failure;
    return originalRead();
  });
  const router = new PeerCentralRouter(store, { async getToken() { throw new Error('not used'); } }, 'api://peer');
  await peerReadScope.run({ active: true, routing: new Map(), metadata: new Map() }, async () => {
    const results = await Promise.allSettled([router.forManagement('test'), router.forManagement('test')]);
    assert.equal(reads, 1);
    assert.ok(results.every(result => result.status === 'rejected' && result.reason === failure));
    assert.equal((await router.forManagement('test')).key, 'test');
    assert.equal(reads, 2);
  });
});
