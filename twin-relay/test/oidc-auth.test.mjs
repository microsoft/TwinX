// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { generateKeyPair, jwtVerify, SignJWT } from 'jose';
import { authorize } from '../dist/relay/auth.js';

const { privateKey, publicKey } = await generateKeyPair('RS256');
const opts = { tenantId: 'tenant', audience: 'client', requiredScope: 'twin.connect' };
const identity = {
  iss: 'https://login.microsoftonline.com/tenant/v2.0', aud: 'client',
  tid: 'tenant', oid: 'owner', sub: 'subject', exp: Math.floor(Date.now() / 1000) + 600,
};
const sign = claims => new SignJWT({ ...identity, ...claims }).setProtectedHeader({ alg: 'RS256' }).sign(privateKey);
const verify = async token => (await jwtVerify(token, publicKey, {
  issuer: identity.iss, audience: opts.audience, algorithms: ['RS256'],
})).payload;

test('OIDC and access-token contracts stay separate; valid ID-token reuse remains allowed', async () => {
  const idToken = await sign({});
  for (let i = 0; i < 2; i++) {
    assert.equal((await authorize(idToken, verify, opts, 'oidc')).oid, 'owner');
  }
  await assert.rejects(authorize(idToken, verify, opts), err => err.code === 'MISSING_SCOPE');
  const accessToken = await sign({ scp: 'twin.connect' });
  assert.equal((await authorize(accessToken, verify, opts)).oid, 'owner');
  await assert.rejects(authorize(accessToken, verify, opts, 'oidc'), err => err.code === 'INVALID_TOKEN');
});

test('OIDC rejects wrong tenant/audience, expiry, missing identity and signature tampering', async () => {
  for (const [claims, code] of [
    [{ tid: 'other-tenant' }, 'WRONG_TENANT'],
    [{ aud: 'other-client' }, 'INVALID_TOKEN'],
    [{ iss: 'https://other-issuer.invalid' }, 'INVALID_TOKEN'],
    [{ exp: 0 }, 'INVALID_TOKEN'],
    [{ oid: undefined }, 'MISSING_OID'],
    [{ sub: undefined }, 'INVALID_TOKEN'],
    [{ idtyp: 'app' }, 'INVALID_TOKEN'],
  ]) {
    await assert.rejects(authorize(await sign(claims), verify, opts, 'oidc'), err => err.code === code);
  }
  const token = await sign({});
  const pieces = token.split('.');
  pieces[1] = Buffer.from(JSON.stringify({ ...identity, oid: 'attacker' })).toString('base64url');
  await assert.rejects(authorize(pieces.join('.'), verify, opts, 'oidc'), err => err.code === 'INVALID_TOKEN');
});

test('authorize exposes Entra uti and azp/appid claims for security audit logging', async () => {
  const withAzp = await sign({
    scp: 'twin.connect',
    preferred_username: 'owner@example.test',
    uti: 'uti-session-123',
    azp: 'client-app-456',
  });
  assert.deepEqual(await authorize(withAzp, verify, opts), {
    oid: 'owner',
    upn: 'owner@example.test',
    uti: 'uti-session-123',
    appId: 'client-app-456',
  });

  const withAppId = await sign({
    scp: 'twin.connect',
    upn: 'fallback@example.test',
    uti: 'uti-session-789',
    appid: 'legacy-app-999',
  });
  assert.deepEqual(await authorize(withAppId, verify, opts), {
    oid: 'owner',
    upn: 'fallback@example.test',
    uti: 'uti-session-789',
    appId: 'legacy-app-999',
  });
});
