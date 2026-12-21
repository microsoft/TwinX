// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { createServer } from 'node:http';
import test from 'node:test';
import { A2ARelayDeliveryClient } from '../dist/delivery.js';
import { InMemoryPeerStore } from '../dist/memory-store.js';
import { PeerService } from '../dist/peer-service.js';

const relayOid = '11111111-1111-4111-8111-111111111111';
const ids = [
  'aaaaaaaa-1111-4111-8111-111111111111',
  'bbbbbbbb-2222-4222-8222-222222222222',
  'cccccccc-3333-4333-8333-333333333333',
];

test('real HTTP: 0 basic, 1 same-relay, 2 two-relay; failed/old/partial batches retain eligible peers', async () => {
  const requests = [];
  let mode = 'ok';
  const servers = [0, 1].map(relay => createServer(async (req, res) => {
    let text = '';
    for await (const chunk of req) text += chunk;
    const body = JSON.parse(text);
    requests.push({ relay, method: req.method, path: req.url, body });
    assert.equal(req.method, 'POST');
    assert.equal(req.url, '/peer/directory/bots', 'no per-bot fallback');
    assert.equal(req.headers.authorization, 'Bearer fixture');
    assert.equal(body.scopeId, 'scope-a');
    if (mode === 'timeout') return;
    res.setHeader('content-type', 'application/json');
    res.statusCode = mode === 'old' ? 404 : mode === 'failure' ? 503 : 200;
    const bots = body.botIds.map(botId => ({ botId, online: botId === ids[0] }));
    res.end(JSON.stringify(mode === 'malformed' ? null : {
      bots: mode === 'partial' ? bots.slice(0, 1)
        : mode === 'invalid-online' ? [{ botId: body.botIds[0], online: 'false' }]
        : mode === 'unrelated' ? [{ botId: 'unrequested', online: true }]
        : mode === 'duplicate' ? [bots[0], bots[0]]
        : mode === 'legacy-row' ? bots.map(({ botId }) => ({ botId }))
        : mode === 'deprovisioned' ? bots.map(bot => bot.botId === ids[1] ? { ...bot, online: null, status: 'deprovisioned' } : bot)
        : mode === 'retired-source' ? bots.map(bot => bot.botId === ids[0] ? { ...bot, online: null, status: 'deprovisioned' } : bot)
        : mode === 'invalid-status' ? bots.map(bot => ({ ...bot, status: 'deleted-maybe' }))
        : mode === 'retired-online' ? bots.map(bot => ({ ...bot, online: true, status: 'deprovisioned' }))
        : bots,
    }));
  }));
  for (const server of servers) await new Promise(resolve => server.listen(0, '127.0.0.1', resolve));
  const origins = servers.map(server => `http://127.0.0.1:${server.address().port}`);
  const client = new A2ARelayDeliveryClient({
    async getToken() { return { token: 'fixture', expiresOnTimestamp: Date.now() + 60_000 }; },
  }, 'api://relay');
  const store = new InMemoryPeerStore();
  const service = new PeerService(store, {
    messageTtlMs: 60_000, maxMessageChars: 1_000, allowInsecureRelayUrls: true,
  }, client);
  try {
    for (const botId of ids) {
      await service.registerBot(relayOid, {
        botId, displayName: botId, homeRelayUrl: `${origins[0]}/peer/a2a`,
      });
      await service.reportParticipation(relayOid, { botId, scopeId: 'scope-a' });
    }
    const list = (presence = false) => service.listPeers(relayOid, ids[0], 'scope-a', presence);
    assert.deepEqual((await list()).map(p => p.online), [null, null, null]);
    assert.equal(requests.length, 0);
    assert.deepEqual((await list(true)).map(p => p.online), [true, false, false]);
    assert.equal(requests.length, 1);
    assert.deepEqual(requests[0].body.botIds, ids);
    mode = 'deprovisioned';
    const beforeRetired = requests.length;
    const eligible = await list(true);
    assert.deepEqual(eligible.map(peer => peer.botId), [ids[0], ids[2]]);
    assert.deepEqual(eligible.map(peer => peer.online), [true, false]);
    assert.equal(requests.length - beforeRetired, 1);
    assert.ok(await store.getBot(ids[1]), 'historical bot identity is not deleted');
    assert.ok((await store.listParticipants('scope-a')).includes(ids[1]), 'historical participation is not mutated');
    assert.deepEqual((await list()).map(peer => peer.botId), ids, 'basic no-presence lookup remains unchanged');
    assert.equal(requests.length - beforeRetired, 1, 'basic lookup adds no request');
    mode = 'retired-source';
    await assert.rejects(list(true), error => error.status === 403);
    for (mode of ['partial', 'malformed', 'invalid-online', 'unrelated', 'duplicate', 'legacy-row', 'invalid-status', 'retired-online', 'old', 'failure', 'timeout']) {
      const before = requests.length;
      const start = Date.now();
      const peers = await list(true);
      assert.deepEqual(peers.map(p => p.botId), ids, mode);
      assert.deepEqual(peers.map(p => p.online), mode === 'partial' ? [true, null, null] : [null, null, null], mode);
      assert.equal(requests.length - before, 1, `${mode}: one batch, no fallback`);
      assert.ok(Date.now() - start < 10_000, mode);
    }
    mode = 'ok';
    await service.registerBot(relayOid, {
      botId: ids[2], displayName: ids[2], homeRelayUrl: `${origins[1]}/peer/a2a`,
    });
    const before = requests.length;
    assert.deepEqual((await list(true)).map(p => p.online), [true, false, false]);
    assert.equal(requests.length - before, 2);
    assert.deepEqual(requests.slice(before).map(r => r.body.botIds.length).sort(), [1, 2]);
  } finally {
    for (const server of servers) {
      server.closeAllConnections();
      await new Promise(resolve => server.close(resolve));
    }
  }
});
