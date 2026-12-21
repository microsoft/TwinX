// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { createServer } from 'node:http';
import test from 'node:test';
import { Message } from '@a2a-js/sdk';
import { loadConfig } from '../dist/config.js';
import { A2ARelayDeliveryClient } from '../dist/delivery.js';

const sender = '11111111-1111-4111-8111-111111111111';
const target = '22222222-2222-4222-8222-222222222222';
const owner = '33333333-3333-4333-8333-333333333333';
const environment = {
  PEER_PUBLIC_URL: 'https://peer.example.test',
  PEER_AAD_TENANT_ID: owner,
  PEER_AAD_AUDIENCE: 'api://peer',
  PEER_ALLOWED_RELAY_OIDS: sender,
  PEER_ALLOWED_RELAY_ORIGINS: 'https://relay.example.test',
  PEER_TABLES_ENDPOINT: 'https://tables.example.test',
  PEER_TABLE_PREFIX: 'TestPeer',
  PEER_RELAY_AUDIENCE: 'api://relay',
};

test('owner metadata emission defaults off and accepts only explicit boolean configuration', () => {
  assert.equal(loadConfig(environment).sendOwnerOid, false);
  for (const [value, expected] of [['false', false], ['true', true], [' TRUE ', true]]) {
    assert.equal(loadConfig({ ...environment, PEER_SEND_OWNER_OID: value }).sendOwnerOid, expected);
  }
  for (const value of ['', '1', 'enabled']) {
    assert.throws(() => loadConfig({ ...environment, PEER_SEND_OWNER_OID: value }),
      /PEER_SEND_OWNER_OID must be true or false/);
  }
});

for (const kind of ['message', 'task']) {
  for (const [enabled, registeredOwner] of [[undefined, owner], [false, owner], [true, owner], [true, undefined]]) {
    test(`${kind} wire gates owner (${enabled}, registered=${!!registeredOwner})`, async t => {
      const captured = [];
      const server = createServer(async (request, response) => {
        const chunks = [];
        for await (const chunk of request) chunks.push(chunk);
        const rpc = JSON.parse(Buffer.concat(chunks).toString('utf8'));
        captured.push(rpc);
        response.setHeader('content-type', 'application/json');
        response.end(JSON.stringify({
          jsonrpc: '2.0', id: rpc.id,
          error: { code: -32602, message: 'wire captured' },
        }));
      });
      await new Promise(resolve => server.listen(0, '127.0.0.1', resolve));
      t.after(() => new Promise(resolve => server.close(resolve)));
      const scopes = [];
      const delivery = new A2ARelayDeliveryClient({
        async getToken(scope) {
          scopes.push(scope);
          return { token: 'wire-test-token', expiresOnTimestamp: Date.now() + 300000 };
        },
      }, 'api://relay', enabled);
      const message = Message.fromJSON({
        messageId: `owner-${kind}-${enabled}`,
        role: 'ROLE_USER',
        parts: [{ text: 'neutral owner metadata test' }],
      });
      const routing = {
        senderBotId: sender, senderOwnerOid: registeredOwner, targetBotId: target,
        scopeId: 'scope', requestId: 'request', centralTaskId: 'central-task', attemptNumber: 1,
      };
      const url = `http://127.0.0.1:${server.address().port}/a2a`;
      await assert.rejects(kind === 'message'
        ? delivery.send(url, message, routing)
        : delivery.startTask(url, message, routing), /wire captured/);
      assert.equal(captured.length, 1, 'exercise the actual outbound HTTP serialization');
      const metadata = captured[0].params.metadata;
      assert.equal(Object.hasOwn(metadata, 'twin.peer.senderOwnerOid'), enabled === true && !!registeredOwner);
      if (enabled && registeredOwner) assert.equal(metadata['twin.peer.senderOwnerOid'], registeredOwner);
      assert.equal(metadata['twin.peer.senderBotId'], sender);
      assert.equal(metadata['twin.peer.targetBotId'], target);
      assert.equal(metadata['twin.peer.scopeId'], 'scope');
      assert.deepEqual(scopes, ['api://relay/.default']);
    });
  }
}
