// Headless tests for the UAMI activity-refresh identity guard.
//
// Dependency-free: exercises decodeTokenAppId (used by
// AzureOps.refreshUamiActivity to confirm the platform refreshed the requested
// UAMI, not a fallback identity) against the COMPILED output in dist/. No
// Azure, no AAD.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { decodeTokenAppId } from '../dist/portal/azure-ops.js';

/** Build an unsigned JWT (header.payload.sig) carrying the given claims. */
function jwt(claims) {
  const b64url = (obj) =>
    Buffer.from(JSON.stringify(obj)).toString('base64').replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
  return `${b64url({ alg: 'RS256', typ: 'JWT' })}.${b64url(claims)}.sig`;
}

test('decodeTokenAppId reads the appid claim (ARM v1 token)', () => {
  const clientId = 'e8822f0f-7ae5-4971-9936-e433be9f1de5';
  assert.equal(decodeTokenAppId(jwt({ appid: clientId, oid: 'x' })), clientId);
});

test('decodeTokenAppId falls back to azp when appid is absent', () => {
  const clientId = '76150e26-0c69-42f9-a6dc-375bfd1ee59e';
  assert.equal(decodeTokenAppId(jwt({ azp: clientId })), clientId);
});

test('decodeTokenAppId returns undefined for a token with no app claim', () => {
  assert.equal(decodeTokenAppId(jwt({ oid: 'x', tid: 'y' })), undefined);
});

test('decodeTokenAppId returns undefined for garbage input', () => {
  assert.equal(decodeTokenAppId('not-a-jwt'), undefined);
  assert.equal(decodeTokenAppId(''), undefined);
});
