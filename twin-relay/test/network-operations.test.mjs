// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { createServer } from 'node:http';
import { setTimeout as delay } from 'node:timers/promises';
import test from 'node:test';
import express from 'express';
import { TableClient } from '@azure/data-tables';
import { createHttpHeaders } from '@azure/core-rest-pipeline';
import { A2APeerCentralClient } from '../dist/peer/client.js';
import { networkDiagnostics, networkTableOptions, traceNetworkOperation } from '../dist/shared/network-diagnostics.js';
import { log } from '../dist/shared/log.js';

function capture(t, debug = true) {
  const previous = process.env.TWIN_LOG_DEBUG;
  if (debug) process.env.TWIN_LOG_DEBUG = '1';
  else delete process.env.TWIN_LOG_DEBUG;
  t.after(() => {
    if (previous === undefined) delete process.env.TWIN_LOG_DEBUG;
    else process.env.TWIN_LOG_DEBUG = previous;
  });
  const events = [];
  const write = (_message, fields) => {
    if (fields?.event === 'portal.network.operation.completed') events.push(structuredClone(fields));
  };
  t.mock.method(log, 'info', write);
  t.mock.method(log, 'warn', write);
  t.mock.method(log, 'debug', write);
  return events;
}

test('Network operation tracing isolates concurrent contexts and preserves failures', async t => {
  const events = capture(t);
  const failure = new Error('private failure detail');
  await Promise.all(['first', 'second'].map(requestId => networkDiagnostics.run({
    requestId, phase: 'cards', finished: false,
  }, async () => {
    await traceNetworkOperation('peer_token', 'getToken', async () => {
      await delay(requestId === 'first' ? 30 : 10);
      return requestId;
    });
    await assert.rejects(traceNetworkOperation('peer_http', 'read', async () => { throw failure; }), error => error === failure);
  })));
  assert.equal(events.length, 4);
  for (const requestId of ['first', 'second']) {
    const own = events.filter(event => event.requestId === requestId);
    assert.equal(own.length, 2);
    assert.ok(own.every(event => event.phase === 'cards'));
    assert.equal(own.find(event => event.kind === 'peer_http').outcome, 'failed');
  }
  assert.doesNotMatch(JSON.stringify(events), /private failure detail/);
  await traceNetworkOperation('peer_http', 'outside', async () => 1);
  await networkDiagnostics.run({ requestId: 'closed', phase: 'send', finished: true },
    () => traceNetworkOperation('peer_http', 'outside', async () => 1));
  assert.equal(events.length, 4, 'unrelated and finished requests do not produce operation logs');
});

test('default Network diagnostics suppress success/token/expected-404 details but preserve failures', async t => {
  const events = capture(t, false);
  const failure = new Error('private failure detail');
  const absent = Object.assign(new Error('expected absent lookup'), { statusCode: 404 });
  await networkDiagnostics.run({ requestId: 'default', phase: 'cards', finished: false }, async () => {
    const value = { unchanged: true };
    assert.equal(await traceNetworkOperation('peer_http', 'success', async () => value, { statusCode: 200 }), value);
    await traceNetworkOperation('peer_token', 'getToken', async () => 'private-token');
    await traceNetworkOperation('peer_http', 'absent-card', async () => undefined, { statusCode: 404 });
    await assert.rejects(traceNetworkOperation('table_http', 'absent-row', async () => { throw absent; }), error => error === absent);
    assert.equal(events.length, 0);
    process.env.TWIN_LOG_DEBUG = '0';
    await traceNetworkOperation('peer_token', 'getToken', async () => 'private-token');
    assert.equal(events.length, 0);
    await traceNetworkOperation('peer_http', 'server-error', async () => value, { statusCode: 503 });
    await assert.rejects(traceNetworkOperation('table_http', 'query', async () => { throw failure; }), error => error === failure);
  });
  assert.equal(events.length, 2);
  assert.ok(events.every(event => event.outcome === 'failed'));
  assert.equal(events[0].statusCode, 503);
  assert.equal(events[1].errorClass, 'Error');
  assert.doesNotMatch(JSON.stringify(events), /private-token|private failure detail/);
  await assert.rejects(traceNetworkOperation('peer_http', 'outside', () => { throw failure; }), error => error === failure);
});

test('Table SDK hook counts actual requests without logging keys, filters, or credentials', async t => {
  const events = capture(t);
  let calls = 0;
  const client = new TableClient('https://storage.test', 'registry', {
    getToken: async () => ({ token: 'fake-private-token', expiresOnTimestamp: Date.now() + 60_000 }),
  }, {
    ...networkTableOptions,
    httpClient: {
      async sendRequest(request) {
        calls++;
        return {
          request, status: 200,
          headers: createHttpHeaders({ 'content-type': 'application/json' }),
          bodyAsText: JSON.stringify({ PartitionKey: 'private-partition', RowKey: 'private-row', value: 'private-value' }),
        };
      },
    },
  });
  const read = () => client.getEntity('private-partition', 'private-row', { queryOptions: { select: ['value'] } });
  assert.equal((await read()).value, 'private-value');
  assert.equal(events.length, 0);
  await networkDiagnostics.run({ requestId: 'table', phase: 'reception', finished: false }, read);
  assert.equal(calls, 2);
  assert.equal(events.length, 1);
  assert.equal(events[0].kind, 'table_http');
  assert.equal(events[0].operation, 'entity');
  assert.equal(events[0].table, 'registry');
  assert.equal(events[0].statusCode, 200);
  assert.doesNotMatch(JSON.stringify(events), /private-partition|private-row|private-value|fake-private-token/);
});

test('Peer HTTP diagnostics count real transport calls and separate credential time', async t => {
  const events = capture(t);
  let calls = 0;
  const app = express();
  app.use((_req, _res, next) => { calls++; next(); });
  app.put('/v1/bots/:id', (_req, res) => res.sendStatus(204));
  app.get('/v1/bots/:id/capability-card', (_req, res) => res.json({ capabilityCard: {
    capabilities: [], interests: [], availability: 'available', published: false, version: 1, updatedAt: 'now',
  } }));
  app.get('/v1/bots/:id/reception', (_req, res) => res.status(503).send('private-error-body'));
  const server = createServer(app);
  await new Promise(resolve => server.listen(0, '127.0.0.1', resolve));
  const client = new A2APeerCentralClient(`http://127.0.0.1:${server.address().port}`, {
    getToken: async () => { await delay(15); return { token: 'fake-private-token' }; },
  }, 'api://peer');
  const botId = '11111111-1111-4111-8111-111111111111';
  try {
    await client.getCapabilityCard(botId);
    assert.equal(events.length, 0);
    await networkDiagnostics.run({ requestId: 'peer', phase: 'cards', finished: false }, async () => {
      await client.registerBot({ botId, displayName: 'Private name', homeRelayUrl: 'https://relay.test' });
      await client.getCapabilityCard(botId);
      await assert.rejects(client.getReception(botId), /HTTP 503/);
    });
    assert.equal(calls, 4);
    const http = events.filter(event => event.kind === 'peer_http');
    assert.equal(http.length, 3);
    assert.deepEqual(http.map(event => event.statusCode), [204, 200, 503]);
    assert.deepEqual(http.map(event => event.method), ['PUT', 'GET', 'GET']);
    assert.equal(events.filter(event => event.kind === 'peer_token').length, 3);
    assert.ok(events.filter(event => event.kind === 'peer_token').every(event => event.durationMs >= 10));
    assert.doesNotMatch(JSON.stringify(events), /11111111-1111|Private name|private-error-body|fake-private-token/);
  } finally {
    await new Promise(resolve => server.close(resolve));
  }
});
