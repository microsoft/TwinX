// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';

import {
  safeErrorClass,
  safeIdpErrorCode,
  sanitizeErrorMessage,
} from '../dist/shared/safe-error.js';

const JWT = 'eyJhbGciOiJSUzI1NiJ9.eyJvaWQiOiJzZWNyZXQifQ.signature';
const GUID = '01234567-89ab-cdef-0123-456789abcdef';
const EMAIL = 'owner@example.test';

test('relay error sanitizer preserves safe diagnostics while removing sensitive input', () => {
  const detail = sanitizeErrorMessage(new Error([
    'Auth unavailable ECONNREFUSED timeout JWT expired signature failure.',
    'https://login.microsoftonline.com/tenant/oauth2/v2.0/token?code=secret-code#fragment;',
    `Authorization: Bearer ${JWT}; Cookie: session=secret-cookie;`,
    'Headers: X-Secret=header value with spaces;',
    `oid=${GUID}; ${EMAIL};`,
    'client_assertion=secret-assertion; client_secret=secret-client; password=secret-password; secret=secret-value;',
    'error_description=raw IdP description must not be logged;',
    'request={"payload":"secret-payload","Authorization":"secret-header"}',
    '\n\u0000',
  ].join(' ')));

  for (const safe of ['Auth unavailable', 'ECONNREFUSED', 'timeout', 'JWT expired', 'signature failure']) {
    assert.match(detail, new RegExp(safe.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')));
  }
  assert.match(detail, /https:\/\/login\.microsoftonline\.com\/tenant\/oauth2\/v2\.0\/token/);
  assert.ok(detail.length <= 160, 'bounds diagnostic length');

  for (const forbidden of [
    JWT,
    'Bearer',
    'Authorization',
    'Cookie',
    'secret-cookie',
    'Headers',
    'header value with spaces',
    GUID,
    EMAIL,
    '?code=',
    '#fragment',
    'client_assertion',
    'client_secret',
    'secret-password',
    'error_description',
    'raw IdP description',
    'secret-payload',
    'secret-header',
    '\n',
    '\u0000',
  ]) {
    assert.ok(!detail.includes(forbidden), `does not retain ${forbidden}`);
  }
});

test('relay sanitizer only exposes recognized error classes and IdP codes', () => {
  const jwtExpired = new Error('expired');
  jwtExpired.name = 'JWTExpired';
  assert.equal(safeErrorClass(jwtExpired), 'JWTExpired');

  const hostileName = new Error('failed');
  hostileName.name = `Bearer ${JWT}`;
  assert.equal(safeErrorClass(hostileName), 'Error');

  assert.equal(safeIdpErrorCode('invalid_client'), 'invalid_client');
  assert.equal(safeIdpErrorCode(`invalid_client ${JWT}`), undefined);
  assert.equal(safeIdpErrorCode('AADSTS7000218'), undefined);
});
