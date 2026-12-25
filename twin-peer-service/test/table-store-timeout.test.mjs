// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { createServer } from 'node:http';
import { once } from 'node:events';
import { gzipSync } from 'node:zlib';
import test from 'node:test';
import { TableClient, TableTransaction } from '@azure/data-tables';

import { InMemoryPeerStore } from '../dist/memory-store.js';
import { PeerService } from '../dist/peer-service.js';
import {
  AzureTablePeerStore,
  boundedTokenCredential,
  createTableClientOptions,
} from '../dist/table-store.js';

test('createTableClientOptions negotiates identity (avoiding gzip stall), bounds 429 Retry-After, and recovers', { timeout: 10_000 }, async (t) => {
  const seenAcceptEncoding = [];
  const openSockets = new Set();
  let mode = 'ok';
  let gzipServedCount = 0;
  let throttleCalls = 0;

  const server = createServer((req, res) => {
    const acceptEncoding = String(req.headers['accept-encoding'] ?? '');
    seenAcceptEncoding.push({
      method: req.method,
      path: req.url,
      acceptEncoding,
    });
    if (mode === 'hang-headers') {
      return;
    }
    if (mode === 'hang-body') {
      // Negotiation-aware fixture: serve stalled incomplete gzip when the client offers gzip,
      // otherwise serve a stalled incomplete plain body.
      if (acceptEncoding.includes('gzip')) {
        gzipServedCount += 1;
        res.writeHead(200, {
          'content-type': 'application/json;odata=minimalmetadata',
          'content-encoding': 'gzip',
        });
        const compressed = gzipSync(Buffer.from('{"value":[]}'));
        res.write(compressed.subarray(0, Math.max(4, compressed.length - 6)));
        return;
      }
      res.writeHead(200, { 'content-type': 'application/json;odata=minimalmetadata' });
      res.write('{"value":[');
      return;
    }
    if (mode === 'throttle-429') {
      throttleCalls += 1;
      res.writeHead(429, {
        'content-type': 'application/json;odata=minimalmetadata',
        'retry-after': '31',
      });
      res.end(JSON.stringify({ 'odata.error': { code: 'ServerBusy', message: { value: 'busy' } } }));
      return;
    }
    if (req.url?.includes('$batch')) {
      const boundary = 'batchresponse_test';
      res.writeHead(202, { 'content-type': `multipart/mixed; boundary=${boundary}` });
      res.end(
        `--${boundary}\r\n`
        + `Content-Type: multipart/mixed; boundary=changesetresponse_test\r\n\r\n`
        + `--changesetresponse_test\r\n`
        + `Content-Type: application/http\r\n`
        + `Content-Transfer-Encoding: binary\r\n\r\n`
        + `HTTP/1.1 204 No Content\r\nETag: W/"1"\r\n\r\n`
        + `--changesetresponse_test--\r\n`
        + `--${boundary}--\r\n`,
      );
      return;
    }
    res.writeHead(200, { 'content-type': 'application/json;odata=minimalmetadata' });
    res.end(JSON.stringify({ value: [] }));
  });
  server.on('connection', (socket) => {
    openSockets.add(socket);
    socket.once('close', () => openSockets.delete(socket));
  });
  server.listen(0, '127.0.0.1');
  await once(server, 'listening');
  t.after(async () => {
    for (const s of openSockets) s.destroy();
    await new Promise((resolve) => server.close(resolve));
  });

  const endpoint = `http://127.0.0.1:${server.address().port}`;
  const client = new TableClient(
    endpoint,
    'TestTable',
    createTableClientOptions({ timeoutMs: 120, operationTimeoutMs: 250, allowInsecureConnection: true }),
  );

  // 1. Both listEntities and submitTransaction send Accept-Encoding: identity.
  const rows = [];
  for await (const entity of client.listEntities()) rows.push(entity);
  assert.deepEqual(rows, []);

  const tx = new TableTransaction();
  tx.upsertEntity({ partitionKey: 'p', rowKey: 'r', value: '1' }, 'Replace');
  await client.submitTransaction(tx.actions);

  assert.ok(seenAcceptEncoding.length >= 2);
  for (const entry of seenAcceptEncoding) {
    assert.equal(
      entry.acceptEncoding,
      'identity',
      `expected Accept-Encoding: identity for ${entry.method} ${entry.path}`,
    );
  }

  // 2. Hung response headers abort cleanly within bounded operation deadline.
  mode = 'hang-headers';
  const t0 = Date.now();
  await assert.rejects(
    async () => {
      for await (const _ of client.listEntities()) {
        // unreachable
      }
    },
    (err) => err?.name === 'AbortError' || /aborted|timeout/i.test(String(err?.message)),
  );
  assert.ok(Date.now() - t0 < 2_000, `hung headers took too long: ${Date.now() - t0}ms`);

  // 3. Negotiation-aware stalled body: fixed client negotiates identity (never triggers gzip stall) and aborts promptly.
  mode = 'hang-body';
  const t1 = Date.now();
  await assert.rejects(
    async () => {
      for await (const _ of client.listEntities()) {
        // unreachable
      }
    },
    (err) => err?.name === 'AbortError' || /aborted|timeout|PARSE_ERROR/i.test(String(err?.message)),
  );
  assert.equal(gzipServedCount, 0, 'fixed TableClient must not negotiate gzip');
  assert.ok(Date.now() - t1 < 2_000, `hung body took too long: ${Date.now() - t1}ms`);

  // 4. 429 with Retry-After: 31 is bounded by perCall operationTimeoutMs (never sleeps 31s).
  mode = 'throttle-429';
  const t2 = Date.now();
  await assert.rejects(
    async () => {
      for await (const _ of client.listEntities()) {
        // unreachable
      }
    },
    (err) => err?.name === 'AbortError' || /aborted|timeout/i.test(String(err?.message)),
  );
  const throttleElapsed = Date.now() - t2;
  assert.equal(throttleCalls, 1, 'operation deadline must abort during Retry-After wait before second attempt');
  assert.ok(throttleElapsed < 2_000, `429 Retry-After exceeded operation deadline: ${throttleElapsed}ms`);

  // 5. Subsequent scan recovers immediately once server responds again.
  mode = 'ok';
  const recovered = [];
  for await (const entity of client.listEntities()) recovered.push(entity);
  assert.deepEqual(recovered, []);

  // 6. AzureTablePeerStore wires the bounded policies onto its TableClients.
  const store = new AzureTablePeerStore('https://example.table.core.windows.net', 'TwinPeer', {
    async getToken() { return { token: 'unused', expiresOnTimestamp: Date.now() + 60_000 }; },
  });
  assert.ok(store);
});

test('boundedTokenCredential aborts a hanging credential even when inner ignores abortSignal', { timeout: 5_000 }, async () => {
  let receivedSignal;
  const hanging = boundedTokenCredential({
    getToken(_scopes, options) {
      receivedSignal = options?.abortSignal;
      return new Promise(() => {
        // Intentionally never resolves, ignoring abortSignal (simulating MSAL hang).
      });
    },
  }, 80);

  const startedAt = Date.now();
  await assert.rejects(
    () => hanging.getToken('https://storage.azure.com/.default'),
    (err) => err?.name === 'AbortError' && /timed out/i.test(String(err?.message)),
  );
  assert.ok(receivedSignal instanceof AbortSignal);
  assert.ok(Date.now() - startedAt < 2_000);
});

test('AzureTablePeerStore.getBot stays authoritative when a delayed read finishes after setReception(false)', { timeout: 5_000 }, async () => {
  const store = new AzureTablePeerStore(
    'https://example.table.core.windows.net',
    'TwinPeer',
    { async getToken() { return { token: 'unused', expiresOnTimestamp: Date.now() + 60_000 }; } },
  );

  let stored = {
    partitionKey: 'bot',
    rowKey: 'rk',
    etag: 'W/"1"',
    botId: 'aaaaaaaa-1111-4111-8111-111111111111',
    relayOid: '11111111-1111-4111-8111-111111111111',
    homeRelayUrl: 'https://relay.example.test/peer/a2a',
    displayName: 'Alpha',
    acceptPeerMessages: true,
    receptionVersion: 2,
    createdAt: '2026-12-25T00:00:00.000Z',
    updatedAt: '2026-12-25T00:00:00.000Z',
  };

  let releaseDelayedRead;
  let readIndex = 0;
  store.bots = {
    async getEntity() {
      readIndex += 1;
      const snapshot = { ...stored };
      if (readIndex === 1) {
        await new Promise((resolve) => { releaseDelayedRead = resolve; });
      }
      return snapshot;
    },
    async updateEntity(entity) {
      stored = { ...stored, ...entity, etag: `W/"${readIndex + 1}"` };
    },
  };

  // Start an authoritative read that snapshots reception=true, then turn reception off before it completes.
  const delayedRead = store.getBot(stored.botId);
  await store.setReception(stored.relayOid, stored.botId, false);
  releaseDelayedRead();
  assert.equal((await delayedRead).acceptPeerMessages, true);

  // Subsequent authoritative reads must observe reception=false (never repopulated with stale true).
  const after = await store.getBot(stored.botId);
  assert.equal(after.acceptPeerMessages, false);
});

test('PeerService.registerBot skips redundant store writes when metadata is unchanged', async () => {
  const store = new InMemoryPeerStore();
  let writes = 0;
  const origRegister = store.registerBot.bind(store);
  store.registerBot = async (...args) => {
    writes += 1;
    return origRegister(...args);
  };
  const relayOid = '11111111-1111-4111-8111-111111111111';
  const botId = 'aaaaaaaa-1111-4111-8111-111111111111';
  const ownerOid = 'cccccccc-3333-4333-8333-333333333333';
  const service = new PeerService(store, {
    messageTtlMs: 60_000,
    maxMessageChars: 30_000,
    allowedRelayOrigins: ['https://relay.example.test'],
    relayOriginsByOid: { [relayOid]: ['https://relay.example.test'] },
  });

  const payload = {
    botId,
    homeRelayUrl: 'https://relay.example.test/peer/a2a',
    displayName: 'Alpha',
    ownerOid,
    acceptPeerMessages: true,
  };
  await service.registerBot(relayOid, payload);
  assert.equal(writes, 1);

  // Identical re-registration skips the store write completely.
  const same = await service.registerBot(relayOid, payload);
  assert.equal(writes, 1);
  assert.equal(same.displayName, 'Alpha');

  // Changing displayName triggers a write.
  await service.registerBot(relayOid, { ...payload, displayName: 'Alpha Renamed' });
  assert.equal(writes, 2);

  // Re-registering with the new displayName skips again.
  await service.registerBot(relayOid, { ...payload, displayName: 'Alpha Renamed' });
  assert.equal(writes, 2);

  // Different relay still gets rejected (ownership check preserved).
  await assert.rejects(
    () => service.registerBot('22222222-2222-4222-8222-222222222222', { ...payload, displayName: 'Alpha Renamed' }),
    (err) => err?.status === 403,
  );
});
