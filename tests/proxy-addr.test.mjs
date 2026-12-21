// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import test from 'node:test';

for (const component of ['twin-relay', 'twin-identity-provider']) {
  const require = createRequire(new URL(`../${component}/package.json`, import.meta.url));
  const expressRequire = createRequire(require.resolve('express'));
  const express = require('express');
  const proxyaddr = expressRequire('proxy-addr');

  test(`${component}: malformed mapped subnets cannot trust a forged forwarded address`, () => {
    for (const trusted of [['::ffff:10.0.0.0/8'], ['::ffff:10.0.0.0/8', '10.0.0.0/8']]) {
      const app = express();
      app.set('trust proxy', trusted);
      for (const remoteAddress of ['203.0.113.7', '::ffff:203.0.113.7']) {
        const request = {
          connection: { remoteAddress },
          headers: { 'x-forwarded-for': '192.0.2.9' },
        };
        assert.equal(proxyaddr(request, app.get('trust proxy fn')), remoteAddress);
      }
    }
  });

  test(`${component}: valid trusted proxy ranges retain their forwarding behavior`, () => {
    for (const trusted of ['10.0.0.0/8', '::ffff:10.0.0.0/104']) {
      const app = express();
      app.set('trust proxy', trusted);
      const request = {
        connection: { remoteAddress: '::ffff:10.1.2.3' },
        headers: { 'x-forwarded-for': '192.0.2.9' },
      };
      assert.equal(proxyaddr(request, app.get('trust proxy fn')), '192.0.2.9');
    }
    const app = express();
    assert.equal(app.get('trust proxy fn')('127.0.0.1'), false);
  });
}
