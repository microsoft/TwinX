// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { createHmac } from 'node:crypto';

// Authenticated routing/owner-gate fixtures only. Durable revocation is exercised
// separately against the real store in portal-signout.test.mjs.
export const generation = 'a'.repeat(32);
// Explicit positive-request helper. Negative token tests and bootstrap tests
// must use raw headers/the production endpoint instead.
export function csrfHeaders(cookie, secret) {
  const cookies = Object.fromEntries(cookie.split(';').map(part => part.trim().split('=')));
  const raw = cookies.twin_portal_session;
  assert.ok(raw);
  return { 'x-twin-csrf': createHmac('sha256', secret).update('portal-csrf-v1:').update(raw).digest('base64url') };
}
export const sessionStore = {
  generation: async () => generation,
  isCurrent: async (_oid, value) => value === generation,
  revoke: async () => assert.fail('Use a durable store for sign-out tests'),
};
