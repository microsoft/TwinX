// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { isAllowedLoopbackHost } from '../dist/server.js';

test('isAllowedLoopbackHost accepts exact loopback hosts and rejects DNS rebinding hosts', () => {
  for (const ok of ['127.0.0.1', '127.0.0.1:7321', 'localhost', 'LOCALHOST:7321', '[::1]', '[::1]:7321']) {
    assert.equal(isAllowedLoopbackHost(ok), true, `expected allowed: ${ok}`);
  }
  for (const bad of [
    undefined,
    '',
    'evil.example',
    'evil.example:7321',
    '127.0.0.1.evil.example',
    'localhost.evil.example:7321',
    '0.0.0.0:7321',
    '192.168.1.10:7321',
    'localhost:abc',
    '[::1]evil',
    '127.0.0.1:7321:80',
  ]) {
    assert.equal(isAllowedLoopbackHost(bad), false, `expected rejected: ${String(bad)}`);
  }
});
