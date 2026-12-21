// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { createServer } from 'node:http';
import { runInNewContext } from 'node:vm';
import test from 'node:test';
import { Server } from 'socket.io';
import { io as connectClient } from 'socket.io-client';
import { Activity } from '@microsoft/agents-activity';

import { drainBufferTo, mountTwinNamespace, sweepBuffer } from '../dist/relay/ws.js';
import { handleInboundTurn } from '../dist/relay/teams.js';
import { refCacheKey } from '../dist/relay/refs-store.js';
import { BUFFER_TTL_MS, MAX_BUFFERED_ACTIVITIES, getBotBuffer, state } from '../dist/relay/state.js';

const OWNER = 'owner';
const BOT = 'bot';
// Use the bootstrap's actual Socket.IO options without starting Azure-backed services.
const socketStartup = readFileSync(new URL('../dist/index.js', import.meta.url), 'utf8')
  .match(/new SocketIOServer\(httpServer,\s*\{[\s\S]*?\}\)/)?.[0];
assert.ok(socketStartup, 'Socket.IO bootstrap changed; update the integration harness');

function claims(oid = OWNER) {
  return { tid: 'tenant', oid, preferred_username: `${oid}@example.test`, scp: 'twin.connect' };
}

async function waitFor(predicate, timeoutMs = 1_500) {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    if (predicate()) return;
    await new Promise((resolve) => setTimeout(resolve, 10));
  }
  assert.fail('condition was not met before timeout');
}

async function harness() {
  const row = {
    botAppId: BOT,
    ownerOid: OWNER,
    status: 'active',
    adminEnabled: null,
  };
  const repo = {
    reload: async () => {},
    getByBotAppId: (id) => id === BOT && row.status !== 'deprovisioned' ? row : null,
  };
  const http = createServer();
  const notices = [];
  const adapter = { continueConversation: async (_bot, _ref, send) =>
    send({ sendActivity: async msg => { notices.push(msg.text); return { id: 'notice' }; } }) };
  const layer = { adapters: new Map([[BOT, adapter]]), authConfig: { tenantId: 'tenant' } };
  const io = runInNewContext(socketStartup, { SocketIOServer: Server, httpServer: http });
  mountTwinNamespace(io.of('/twin'), {
    tenantId: 'tenant',
    audience: 'resource',
    requiredScope: 'twin.connect',
    joseVerifier: async () => claims(),
    getLayer: () => layer,
    repo,
  });
  await new Promise((resolve) => http.listen(0, '127.0.0.1', resolve));
  const url = `http://127.0.0.1:${http.address().port}/twin`;
  const clients = [];
  return {
    row,
    notices,
    inbound(id, offlineNotice = false) {
      const activity = Activity.fromObject({ id, type: 'message', text: 'hello', channelId: 'msteams',
        serviceUrl: 'https://example.test', from: { id: 'user' }, recipient: { id: `28:${BOT}` },
        conversation: { id: 'chat', tenantId: 'tenant', conversationType: 'personal' } });
      state.conversationRefs.set(refCacheKey(BOT, 'chat'), activity.getConversationReference());
      return handleInboundTurn({ activity, turnState: new Map() }, BOT, layer, repo,
        { getLayer: () => layer, offlineNotice });
    },
    url: url.slice(0, -'/twin'.length),
    connect(auth = {}) {
      const client = connectClient(url, {
        auth: { token: 'token', botAppId: BOT, version: 'test', ...auth },
        transports: ['websocket'],
        reconnection: true,
        reconnectionDelay: 40,
        reconnectionDelayMax: 80,
        randomizationFactor: 0,
        reconnectionAttempts: 20,
      });
      clients.push(client);
      return client;
    },
    async close() {
      for (const client of clients) client.close();
      await new Promise((resolve) => io.close(resolve));
    },
  };
}

test.beforeEach(() => {
  state.bots.clear();
  state.buffer.clear();
  state.conversationRefs.clear();
});

const ackAuth = { caps: ['activity-ack-v1'], activityStoreId: 'fixture-store' };

test('actual Main and Relay negotiate receipts; lost ACK does not repeat admission after reconnect', async t => {
  const { createRelayClient } = await import('../../twin-main/dist/relay-client.js');
  const { ActivityReceipts } = await import('../../twin-main/dist/repo/activity-receipts.js');
  const { openDb, migrate } = await import('../../twin-main/dist/db.js');
  const db = openDb(':memory:');
  migrate(db);
  const h = await harness();
  const receipts = new ActivityReceipts(db, BOT);
  let admissions = 0;
  const gate = Promise.withResolvers();
  const main = createRelayClient({ relayUrl: h.url, botAppId: BOT, activityReceipts: receipts,
    pkce: { ensureToken: async () => ({ accessToken: 'test' }) },
    onActivity: async () => { admissions++; await gate.promise; } });
  t.after(async () => { main.stop(); await h.close(); db.close(); });
  await main.start();
  const bot = state.bots.get(BOT);
  assert.equal(bot.activityStoreId, receipts.storeId);
  await h.inbound('message');
  await waitFor(() => admissions === 1);
  const buf = getBotBuffer(BOT);
  assert.equal(buf.size, 1);
  bot.socket.conn.onClose('ping timeout');
  await waitFor(() => !main.isConnected());
  gate.resolve();
  await waitFor(() => main.isConnected() && !buf.size, 10_000);
  assert.equal(admissions, 1);
});

test('ping timeout during live and drained activity: replay unconfirmed only, notify and clear on ACK', async t => {
  const h = await harness();
  t.after(() => h.close());
  const client = h.connect(ackAuth);
  const received = [];
  client.on('activity', (a, ack) => {
    received.push(a);
    if (a.id === 'confirmed' || received.length === 4) ack({ ok: true });
  });
  await waitFor(() => client.connected);
  await h.inbound('confirmed');
  const buf = getBotBuffer(BOT);
  await waitFor(() => received.length === 1 && !buf.size);
  await h.inbound('stalled', true);
  await waitFor(() => received.length === 2);
  assert.equal(buf.size, 1);
  const other = getBotBuffer('other');
  other.set('other', { id: 'stalled', expiresAt: Date.now() + BUFFER_TTL_MS });
  const first = state.bots.get(BOT).socket;
  first.conn.onClose('ping timeout');
  await waitFor(() => received.length === 3 && h.notices.length === 1);
  assert.equal(buf.size, 1);
  const second = state.bots.get(BOT).socket;
  assert.equal(drainBufferTo(second, BOT).drained, 0);
  second.conn.onClose('ping timeout');
  await waitFor(() => received.length === 4 && !buf.size);
  assert.deepEqual(received.map(a => a.id), ['confirmed', 'stalled', 'stalled', 'stalled']);
  assert.deepEqual(received[1], received[2]);
  assert.deepEqual(received[2], received[3]);
  assert.equal(other.size, 1);
  assert.equal(h.notices.length, 1);
});

test('ACK timeout waits for matching store; legacy sockets retain one-way live and offline delivery', async t => {
  const h = await harness();
  t.after(() => h.close());
  const client = h.connect(ackAuth);
  await waitFor(() => client.connected);
  const socket = state.bots.get(BOT).socket;
  const timeout = socket.timeout.bind(socket);
  t.mock.method(socket, 'timeout', () => timeout(10));
  let attempts = 0;
  client.on('activity', () => attempts++);
  await h.inbound('uncertain');
  await waitFor(() => attempts === 1 && socket.acks.size === 0);
  const buf = getBotBuffer(BOT);
  assert.equal(buf.size, 1);
  client.close();
  await waitFor(() => !state.bots.get(BOT).socket);
  const other = h.connect({ ...ackAuth, activityStoreId: 'different-store' });
  other.on('activity', () => attempts++);
  await waitFor(() => other.connected);
  other.close();
  await waitFor(() => !state.bots.get(BOT).socket);
  await h.inbound('offline');
  await h.inbound('offline');
  assert.equal(buf.size, 2, 'duplicate offline message does not create a second legacy delivery');
  const legacy = h.connect();
  const calls = [];
  legacy.on('activity', (...args) => calls.push(args));
  await waitFor(() => calls.length === 1);
  await h.inbound('online');
  await waitFor(() => calls.length === 2);
  assert.deepEqual(calls.map(args => [args[0].id, args.length, args[0].deliveryId]),
    [['offline', 1, undefined], ['online', 1, undefined]]);
  assert.equal(buf.size, 1);
  assert.equal(attempts, 1);
  legacy.close();
  await waitFor(() => !state.bots.get(BOT).socket);
  const resumed = h.connect(ackAuth);
  resumed.on('activity', (a, ack) => { assert.equal(a.id, 'uncertain'); ack({ ok: true }); });
  await waitFor(() => resumed.connected && buf.size === 0);
});

test('activity queue bounds and expiry are per bot and do not renew on reconnect', async t => {
  const h = await harness();
  t.after(() => h.close());
  const buf = getBotBuffer(BOT);
  for (let i = 0; i < MAX_BUFFERED_ACTIVITIES; i++) buf.set(String(i), { expiresAt: Date.now() + BUFFER_TTL_MS });
  await h.inbound('new');
  assert.equal(buf.size, MAX_BUFFERED_ACTIVITIES);
  assert.ok(!buf.has('0'));
  const last = [...buf.values()].at(-1);
  assert.equal(last.id, 'new');
  assert.equal(sweepBuffer(last.receivedAt + BUFFER_TTL_MS), MAX_BUFFERED_ACTIVITIES);
});
