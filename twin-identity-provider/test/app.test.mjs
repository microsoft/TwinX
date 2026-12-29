// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { once } from 'node:events';
import { createApp, CONNECTOR_SCOPE } from '../src/app.mjs';

const botAppId = '00000000-0000-4000-8000-000000000101';
const serviceClientId = 'aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa';
const tenantId = '11111111-1111-4111-8111-111111111111';
function token(id = botAppId) {
  return `${Buffer.from('{}').toString('base64url')}.${Buffer.from(JSON.stringify({ appid: id, tid: tenantId })).toString('base64url')}.test`;
}
async function fixture(t, options = {}) {
  const entries = [];
  const logger = { info: (event, fields) => entries.push({ event, ...fields }), error: (event, fields) => entries.push({ event, ...fields }) };
  const calls = [];
  const app = createApp({
    logger, allowedCallerOid: 'relay-oid', providerId: 'group-a', serviceClientId, tenantId, deploymentId: 'test-package',
    verifyCaller: async bearer => {
      if (bearer === 'invalid') throw new Error('Invalid JWT');
      return { oid: bearer === 'other-relay' ? 'other' : 'relay-oid', uti: 'test-uti-123', azp: 'caller-app-id', ...(bearer === 'user' ? { scp: 'delegated' } : {}) };
    },
    getToken: async (id, scope) => {
      calls.push({ id, scope });
      if(options.notReady) throw Object.assign(new Error('No User Assigned or Delegated Managed Identity found for specified ClientId'),{name:'CredentialUnavailableError'});
      return { token: token(options.mintedId ?? id), expiresOnTimestamp: Date.now() + 3600000 };
    },
  });
  const server = app.listen(0, '127.0.0.1');
  t.after(() => server.close());
  await once(server, 'listening');
  const base = `http://127.0.0.1:${server.address().port}`;
  const post = (path, body, bearer = 'relay-token') => fetch(`${base}${path}`, {
    method: 'POST', headers: { authorization: `Bearer ${bearer}`, 'content-type': 'application/json', 'x-request-id': 'adcd948a-7fe9-455d-8a47-508b057ec82f' },
    body: JSON.stringify(body),
  });
  return { entries, calls, post, base };
}

test('multi-bot connector and activity protocol is authenticated, scoped, and safely logged', async t => {
  const { post, calls, entries, base } = await fixture(t);
  assert.equal((await (await fetch(`${base}/api/health`)).json()).deploymentId, 'test-package');
  assert.equal((await post('/v1/status', { providerId: 'group-a' })).status, 200);
  const res = await post('/v1/token', { providerId: 'group-a', botAppId, purpose: 'connector' });
  assert.equal(res.status, 200);
  assert.equal((await res.json()).accessToken, token());
  assert.equal(res.headers.get('cache-control'), 'no-store');
  const activity = await post('/v1/activity', { providerId: 'group-a', botAppId, purpose: 'activity' });
  assert.equal(activity.status, 200);
  assert.equal('accessToken' in await activity.json(), false);
  assert.deepEqual(calls.map(c => c.scope), [CONNECTOR_SCOPE, 'https://management.azure.com/.default']);
  for (const event of ['request.received', 'auth.accepted', 'token.acquire.start', 'token.acquire.success', 'request.completed']) {
    assert.ok(entries.some(entry => entry.event === event && entry.requestId === 'adcd948a-7fe9-455d-8a47-508b057ec82f'), event);
  }
  const acceptedLog = entries.find(entry => entry.event === 'auth.accepted');
  assert.equal(acceptedLog.uti, 'test-uti-123');
  assert.equal(acceptedLog.appId, 'caller-app-id');
  assert.ok(acceptedLog.clientIp);
  assert.equal(acceptedLog.uriStem, '/v1/status');
  assert.ok(!JSON.stringify(entries).includes(token()));
  assert.ok(!JSON.stringify(entries).includes('relay-token'));
});

test('reject other callers, users, groups, service identity, and arbitrary scopes before acquisition', async t => {
  const { post, calls } = await fixture(t);
  const body = { providerId: 'group-a', botAppId, purpose: 'connector' };
  assert.equal((await post('/v1/token', body, 'invalid')).status, 401);
  assert.equal((await post('/v1/token', body, 'other-relay')).status, 403);
  assert.equal((await post('/v1/token', body, 'user')).status, 403);
  assert.equal((await post('/v1/token', { ...body, providerId: 'group-b' })).status, 403);
  assert.equal((await post('/v1/token', { ...body, botAppId: serviceClientId })).status, 403);
  assert.equal((await post('/v1/token', { ...body, purpose: 'https://graph.microsoft.com/.default' })).status, 403);
  assert.equal(calls.length, 0);
});

test('platform fallback to the wrong managed identity is rejected', async t => {
  const { post } = await fixture(t, { mintedId: serviceClientId });
  const res = await post('/v1/token', { providerId: 'group-a', botAppId, purpose: 'connector' });
  assert.equal(res.status, 502);
  assert.equal('accessToken' in await res.json(), false);
});

test('newly attached identity propagation has a retryable status, never a fallback token', async t => {
  const { post } = await fixture(t, {notReady:true});
  const res = await post('/v1/token',{providerId:'group-a',botAppId,purpose:'connector'});
  assert.equal(res.status,503);
  assert.equal(res.headers.get('retry-after'),'5');
  const body = await res.json();
  assert.equal(body.error,'IDENTITY_NOT_READY');
  assert.equal('accessToken' in body,false);
});

test('strict app-only claims enforce tid, aud, idtyp, azp/appid, and reject delegated scp tokens', async t => {
  const audience = '22222222-2222-4222-8222-222222222222';
  let mode = 'ok';
  const app = createApp({
    logger: { info() {}, error() {} },
    allowedCallerOid: 'relay-oid',
    providerId: 'group-a',
    serviceClientId,
    tenantId,
    audience,
    deploymentId: 'jose-test',
    strictAppClaims: true,
    verifyCaller: async () => {
      if (mode === 'rejected') throw new Error('Invalid JWT');
      const claims = {
        tid: tenantId,
        oid: 'relay-oid',
        aud: `api://${audience}`,
        idtyp: 'app',
        azp: 'caller-app-id',
      };
      if (mode === 'with-scp') claims.scp = 'twin.connect';
      if (mode === 'user-idtyp') claims.idtyp = 'user';
      if (mode === 'missing-idtyp') delete claims.idtyp;
      if (mode === 'missing-azp') delete claims.azp;
      if (mode === 'wrong-tid') claims.tid = 'other-tenant';
      if (mode === 'wrong-aud') claims.aud = '33333333-3333-4333-8333-333333333333';
      return claims;
    },
    getToken: async () => ({ token: token(), expiresOnTimestamp: Date.now() + 3600000 }),
  });
  const server = app.listen(0, '127.0.0.1');
  t.after(() => server.close());
  await once(server, 'listening');
  const base = `http://127.0.0.1:${server.address().port}`;
  const callStatus = () => fetch(`${base}/v1/status`, {
    method: 'POST',
    headers: { authorization: 'Bearer relay-token', 'content-type': 'application/json' },
    body: JSON.stringify({ providerId: 'group-a' }),
  });

  const health = await (await fetch(`${base}/api/health`)).json();
  assert.equal(health.status, 'ok');
  assert.equal(health.authValidator, 'jose');

  mode = 'ok';
  assert.equal((await callStatus()).status, 200);

  mode = 'rejected';
  assert.equal((await callStatus()).status, 401);

  for (const badMode of ['with-scp', 'user-idtyp', 'missing-idtyp', 'missing-azp', 'wrong-tid', 'wrong-aud']) {
    mode = badMode;
    assert.equal((await callStatus()).status, 403, `expected 403 for ${badMode}`);
  }
});

test('IDP emits standard security headers across health, API, auth error, and 404 responses', async t => {
  const { post, base } = await fixture(t);
  const expectedCsp = "default-src 'none'; base-uri 'none'; form-action 'none'; frame-ancestors 'none'";
  const responses = [
    await fetch(`${base}/api/health`),
    await post('/v1/status', { providerId: 'group-a' }),
    await post('/v1/token', { providerId: 'group-a', botAppId, purpose: 'connector' }, 'invalid'),
    await fetch(`${base}/does-not-exist`),
  ];
  assert.deepEqual(responses.map(r => r.status), [200, 200, 401, 404]);
  for (const res of responses) {
    assert.equal(res.headers.get('strict-transport-security'), 'max-age=31536000', res.url);
    assert.equal(res.headers.get('x-content-type-options'), 'nosniff', res.url);
    assert.equal(res.headers.get('cache-control'), 'no-store', res.url);
    assert.equal(res.headers.get('content-security-policy'), expectedCsp, res.url);
    assert.equal(res.headers.get('x-powered-by'), null, res.url);
  }
});
