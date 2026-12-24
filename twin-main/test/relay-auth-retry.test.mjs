// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { once } from 'node:events';
import { setImmediate as flush } from 'node:timers/promises';
import { WebSocketServer } from 'ws';
import { RelayClient } from '../dist/relay/client.js';
import { InteractiveSignInRequired } from '../dist/auth/az-cli-source.js';
import { agentCapabilities } from '../dist/capabilities.js';

async function fixture(t) {
  t.mock.timers.enable({ apis: ['setTimeout', 'setInterval', 'Date'], now: Date.now() });
  t.mock.method(Math, 'random', () => 0);
  const pkce = { ensureToken: async () => ({ accessToken: 'initial' }) };
  const client = new RelayClient({
    relayUrl: 'http://127.0.0.1:1', botAppId: 'fixture-bot', pkce,
    onSocketReady: socket => socket.disconnect(),
  });
  client.machineName = Promise.resolve('fixture-machine');
  t.after(() => client.shutdown());
  await client.connect();
  const socket = client.socket;
  const connect = t.mock.method(socket, 'connect', () => socket);
  return { client, socket, pkce, connect };
}

test('auth refresh retries with capped backoff, coalesces errors and resets only when connected', async t => {
  const { client, socket, pkce, connect } = await fixture(t);
  let calls = 0;
  pkce.ensureToken = async () => {
    calls++;
    if (calls < 7) throw new Error('Connection to login.microsoftonline.com timed out');
    return { accessToken: 'fresh' };
  };
  socket.emitReserved('connect_error', new Error('INVALID_TOKEN'));
  socket.emitReserved('connect_error', new Error('INVALID_TOKEN'));
  for (const delay of [2000, 4000, 8000, 16000, 30000, 30000, 30000]) {
    const before = calls;
    t.mock.timers.tick(delay - 1);
    await flush();
    assert.equal(calls, before);
    t.mock.timers.tick(1);
    await flush();
    assert.equal(calls, before + 1);
  }
  assert.equal(connect.mock.callCount(), 1);
  assert.equal(socket.auth.token, 'fresh');
  assert.equal(socket.auth.machineName, 'fixture-machine');
  assert.deepEqual(socket.auth.caps, agentCapabilities());
  assert.equal(client.isConnected(), false, 'refresh alone is not a successful connection');
  socket.emitReserved('connect');
  assert.equal(client.isConnected(), true);
  socket.emitReserved('disconnect', 'transport close');
  socket.emitReserved('connect_error', new Error('INVALID_TOKEN'));
  t.mock.timers.tick(2000);
  await flush();
  assert.equal(calls, 8, 'a successful connection resets the backoff');
});

test('an interactive sign-in requirement stops retries and notifies the owner', async t => {
  const { client, socket, pkce, connect } = await fixture(t);
  let calls = 0;
  pkce.ensureToken = async () => { calls++; throw new InteractiveSignInRequired('Sign in again'); };
  const required = [];
  client.on('signin-required', reason => required.push(reason));
  socket.emitReserved('connect_error', new Error('INVALID_TOKEN'));
  t.mock.timers.tick(2000);
  await flush();
  t.mock.timers.tick(120000);
  await flush();
  assert.deepEqual(required, ['Sign in again']);
  assert.equal(calls, 1);
  assert.equal(connect.mock.callCount(), 0);
  assert.equal(client.socket, null);
});

test('server kicks and explicit disconnects cancel pending and in-flight retries', async t => {
  for (const reason of [
    'NEW_CONNECTION', 'INVALID_TOKEN', 'NOT_OWNER', 'SHUTDOWN', 'BOT_DISABLED',
    'ADMIN_KICK', 'DEPROVISIONED', 'AUTH_POLICY_CHANGED', 'future-reason', 'io server disconnect',
  ]) {
    await t.test(reason, async t => {
      const { client, socket, pkce, connect } = await fixture(t);
      let finish;
      let calls = 0;
      pkce.ensureToken = () => { calls++; return new Promise(resolve => { finish = resolve; }); };
      const kicked = [];
      client.on('kicked', value => kicked.push(value));
      const stop = () => reason === 'io server disconnect'
        ? socket.emitReserved('disconnect', reason)
        : socket.emitReserved('kick', { reason });
      socket.emitReserved('connect_error', new Error('INVALID_TOKEN'));
      t.mock.timers.tick(2000);
      await flush();
      socket.emitReserved('connect_error', new Error('INVALID_TOKEN'));
      assert.equal(calls, 1, 'only one refresh may be in flight');
      stop();
      finish({ accessToken: 'late-token' });
      await flush();
      t.mock.timers.tick(120000);
      await flush();
      assert.equal(connect.mock.callCount(), 0);
      assert.equal(calls, 1);
      assert.equal(client.socket, null);
      assert.deepEqual(kicked, reason === 'io server disconnect' ? [] : [reason]);
    });
  }
});

test('shutdown cancels a scheduled refresh before it obtains a token', async t => {
  const { client, socket, pkce, connect } = await fixture(t);
  let calls = 0;
  pkce.ensureToken = async () => { calls++; return { accessToken: 'unexpected' }; };
  socket.emitReserved('connect_error', new Error('INVALID_TOKEN'));
  client.shutdown();
  t.mock.timers.tick(120000);
  await flush();
  assert.equal(calls, 0);
  assert.equal(connect.mock.callCount(), 0);
});

test('a stale refresh cannot change or stop a replacement socket', async t => {
  for (const outcome of ['resolve', 'reject']) {
    await t.test(outcome, async t => {
      const { client, socket, pkce, connect } = await fixture(t);
      let finish;
      pkce.ensureToken = () => new Promise((resolve, reject) => {
        finish = outcome === 'resolve'
          ? () => resolve({ accessToken: 'stale' })
          : () => reject(new InteractiveSignInRequired('stale failure'));
      });
      const refresh = client.refreshTokenForNextAttempt();
      client.shutdown();
      client.intentionalShutdown = false;
      client.socket = { auth: { token: 'replacement' }, removeAllListeners() {}, disconnect() {} };
      const replacement = client.socket;
      finish();
      await refresh;
      assert.equal(client.socket, replacement);
      assert.equal(replacement.auth.token, 'replacement');
      assert.equal(connect.mock.callCount(), 0);
      assert.notEqual(client.socket, socket);
    });
  }
});

test('terminal namespace errors stop, while server transient-auth transport retries remain native', async t => {
  for (const reason of ['NOT_OWNER', 'WRONG_TENANT', 'MISSING_SCOPE', 'BOT_DISABLED', 'AUTH_UNAVAILABLE', 'AUTH_POLICY_CHANGED']) {
    await t.test(reason, async t => {
      const { client, socket, pkce, connect } = await fixture(t);
      let calls = 0;
      pkce.ensureToken = async () => { calls++; return { accessToken: 'unexpected' }; };
      socket.emitReserved('connect_error', new Error(reason));
      t.mock.timers.tick(120000);
      await flush();
      assert.equal(calls, 0);
      assert.equal(connect.mock.callCount(), 0);
      assert.equal(client.socket === socket, reason === 'AUTH_UNAVAILABLE' || reason === 'AUTH_POLICY_CHANGED');
    });
  }
});

test('network and auth recovery share one 72-hour deadline, including an in-flight refresh', async t => {
  const { client, socket, pkce, connect } = await fixture(t);
  const hour = 60 * 60 * 1000;
  let finish;
  let calls = 0;
  const reasons = [];
  client.on('disconnected', reason => reasons.push(reason));
  pkce.ensureToken = () => { calls++; return new Promise(resolve => { finish = resolve; }); };
  socket.emitReserved('connect');
  socket.emitReserved('disconnect', 'transport close');
  t.mock.timers.tick(71 * hour);
  socket.emitReserved('disconnect', 'transport close');
  socket.emitReserved('connect_error', new Error('INVALID_TOKEN'));
  t.mock.timers.tick(2000);
  await flush();
  assert.equal(calls, 1);
  t.mock.timers.tick(hour - 2001);
  assert.equal(client.socket, socket);
  t.mock.timers.tick(1);
  assert.equal(client.socket, null);
  assert.equal(socket.io.skipReconnect, true, 'native transport reconnection is stopped too');
  assert.match(reasons.at(-1), /72 hours.*reconnect manually/);
  finish({ accessToken: 'too-late' });
  await flush();
  t.mock.timers.tick(72 * hour);
  assert.equal(connect.mock.callCount(), 0);
  assert.equal(calls, 1);
});

test('the retry deadline covers initial network connection and resets only after real connection', async t => {
  const { client, socket, pkce, connect } = await fixture(t);
  const hour = 60 * 60 * 1000;
  t.mock.timers.tick(71 * hour);
  socket.emitReserved('connect');
  t.mock.timers.tick(2 * hour);
  assert.equal(client.isConnected(), true, 'an old deadline cannot stop a healthy connection');
  socket.emitReserved('disconnect', 'transport close');
  t.mock.timers.tick(71 * hour);
  pkce.ensureToken = async () => ({ accessToken: 'fresh-but-not-accepted' });
  socket.emitReserved('connect_error', new Error('INVALID_TOKEN'));
  t.mock.timers.tick(2000);
  await flush();
  assert.equal(connect.mock.callCount(), 1);
  t.mock.timers.tick(hour - 2000);
  assert.equal(client.socket, null, 'credential success must not extend the deadline');

  await client.connect();
  const replacement = client.socket;
  assert.ok(replacement, 'explicit reconnect starts a new retry window');
  t.mock.timers.tick(72 * hour - 1);
  assert.equal(client.socket, replacement);
  t.mock.timers.tick(1);
  assert.equal(client.socket, null, 'initial connection attempts are also bounded');
});

test('expired wall-clock deadline blocks late attempts even before its timer callback runs', async t => {
  for (const event of ['refresh', 'transport', 'connected']) {
    await t.test(event, async t => {
      const { client, socket, pkce, connect } = await fixture(t);
      let calls = 0;
      pkce.ensureToken = async () => { calls++; return { accessToken: 'too-late' }; };
      t.mock.timers.setTime(Date.now() + 72 * 60 * 60 * 1000);
      if (event === 'refresh') await client.refreshTokenForNextAttempt();
      if (event === 'transport') socket.io.emitReserved('reconnect_attempt', 1);
      if (event === 'connected') socket.emitReserved('connect');
      assert.equal(client.socket, null);
      assert.equal(client.isConnected(), false);
      assert.equal(socket.io.skipReconnect, true);
      assert.equal(calls, 0);
      assert.equal(connect.mock.callCount(), 0);
    });
  }
});

test('real WebSocket: transport loss, stale handshake and token outage recover without manual reconnect', { timeout: 25000 }, async t => {
  // A loopback Engine.IO / Socket.IO wire fixture, not a live Relay or AAD login.
  const server = new WebSocketServer({ host: '127.0.0.1', port: 0 });
  await once(server, 'listening');
  let peer;
  let acceptInitial = true;
  const tokens = [];
  server.on('connection', ws => {
    peer = ws;
    ws.send('0' + JSON.stringify({ sid: 'fixture', upgrades: [], pingInterval: 60000, pingTimeout: 60000 }));
    ws.on('message', data => {
      const message = data.toString();
      if (!message.startsWith('40/twin,')) return;
      const auth = JSON.parse(message.slice('40/twin,'.length));
      tokens.push(auth.token);
      if (!acceptInitial && auth.token === 'initial') {
        ws.send('44/twin,{"message":"INVALID_TOKEN"}');
      } else {
        ws.send('40/twin,{"sid":"fixture-socket"}');
      }
    });
  });
  let calls = 0;
  const client = new RelayClient({
    relayUrl: `http://127.0.0.1:${server.address().port}`, botAppId: 'fixture-bot',
    pkce: { ensureToken: async () => {
      calls++;
      if (calls === 2) throw new Error('Connection to login.microsoftonline.com timed out');
      return { accessToken: calls === 1 ? 'initial' : 'fresh' };
    } },
  });
  client.machineName = Promise.resolve('fixture-machine');
  t.after(async () => {
    client.shutdown();
    for (const ws of server.clients) ws.terminate();
    await new Promise(resolve => server.close(resolve));
  });
  const initial = once(client, 'connected');
  await client.connect();
  await initial;
  acceptInitial = false;
  const recovered = once(client, 'connected');
  peer.terminate();
  await recovered;
  assert.equal(client.isConnected(), true);
  assert.equal(calls, 3);
  assert.deepEqual(tokens, ['initial', 'initial', 'fresh']);
  const stopped = once(client, 'kicked');
  peer.send('42/twin,["kick",{"reason":"NEW_CONNECTION"}]');
  await stopped;
  assert.equal(client.isConnected(), false);
  assert.equal(client.isReconnecting(), false);
  assert.equal(client.socket, null);
});

test('isReconnecting accurately distinguishes ongoing background retries from connected and terminal states', async t => {
  const { client, socket, pkce } = await fixture(t);
  assert.equal(client.isReconnecting(), true, 'initial connecting/retry loop is active');

  socket.emitReserved('connect');
  assert.equal(client.isConnected(), true);
  assert.equal(client.isReconnecting(), false, 'connected socket is not reconnecting');

  socket.emitReserved('disconnect', 'transport close');
  assert.equal(client.isConnected(), false);
  assert.equal(client.isReconnecting(), true, 'transport drop enters automatic retry loop');

  pkce.ensureToken = async () => ({ accessToken: 'refreshed' });
  socket.emitReserved('connect_error', new Error('INVALID_TOKEN'));
  assert.equal(client.isReconnecting(), true, 'auth refresh retry stays active');

  socket.emitReserved('disconnect', 'io server disconnect');
  assert.equal(client.isReconnecting(), false, 'terminal server disconnect stops retries');
});

test('send, update, and delete wait for transient reconnect while typing fails fast', async t => {
  const { client, socket } = await fixture(t);
  const emitted = [];
  t.mock.method(socket, 'emit', (event, payload) => {
    emitted.push({ event, payload });
    if (event === 'sendActivity' || event === 'updateActivity' || event === 'deleteActivity') {
      const cb = client.pendingSends.get(payload.requestId);
      assert.ok(cb);
      client.pendingSends.delete(payload.requestId);
      cb({ messageId: `msg-${event}` });
    }
    return socket;
  });

  const base = { conversationId: '19:conv@thread.tacv2;messageid=1', serviceUrl: 'https://smba.trafficmanager.net/amer/' };

  // Before the first successful connect, sends/updates/deletes fail fast even while initial connect retries are active.
  assert.equal(client.isReconnecting(), true);
  assert.equal((await client.send({ ...base, activity: { type: 'message', text: 'pre-connect' } })).error?.code, 'NOT_CONNECTED');
  assert.equal((await client.update({ ...base, messageId: 'm0', activity: { type: 'message', text: 'pre-connect' } })).error?.code, 'NOT_CONNECTED');
  assert.equal((await client.deleteActivity({ ...base, messageId: 'm0' })).error?.code, 'NOT_CONNECTED');

  socket.emitReserved('connect');
  socket.emitReserved('disconnect', 'transport close');
  assert.equal(client.isReconnecting(), true);

  // Ephemeral typing must fail fast without waiting for reconnect.
  const typingRes = await client.send({ ...base, activity: { type: 'typing' } });
  assert.equal(typingRes.error?.code, 'NOT_CONNECTED');

  // Non-typing send/update/delete wait for reconnect and deliver once connected.
  const sendPromise = client.send({ ...base, activity: { type: 'message', text: 'final reply' } });
  const updatePromise = client.update({ ...base, messageId: 'm1', activity: { type: 'message', text: 'edited' } });
  const deletePromise = client.deleteActivity({ ...base, messageId: 'm1' });
  await flush();
  assert.deepEqual(emitted.filter(e => e.event !== 'ping'), []);

  t.mock.timers.tick(252);
  socket.emitReserved('connect');
  const [sendRes, updateRes, deleteRes] = await Promise.all([sendPromise, updatePromise, deletePromise]);
  assert.equal(sendRes.messageId, 'msg-sendActivity');
  assert.equal(updateRes.messageId, 'msg-updateActivity');
  assert.equal(deleteRes.messageId, 'msg-deleteActivity');
  assert.deepEqual(emitted.map(e => e.event), ['sendActivity', 'updateActivity', 'deleteActivity']);
});

test('chatThread send waits briefly for relayCapabilities after reconnect and enforces capability checks', async t => {
  const { client, socket } = await fixture(t);
  t.mock.method(socket, 'emit', (event, payload) => {
    if (event === 'sendActivity') {
      const cb = client.pendingSends.get(payload.requestId);
      client.pendingSends.delete(payload.requestId);
      cb({ messageId: 'thread-msg-1' });
    }
    return socket;
  });

  socket.emitReserved('connect');
  socket.emitReserved('disconnect', 'transport close');

  const opts = {
    conversationId: '19:chat@thread.v2',
    serviceUrl: 'https://smba.trafficmanager.net/amer/',
    chatThread: { chatId: '19:chat@thread.v2', rootMessageId: 'root-1' },
    activity: { type: 'message', text: 'thread reply' },
  };
  const sendPromise = client.send(opts);
  t.mock.timers.tick(250);
  socket.emitReserved('connect');
  await flush();
  // Capabilities arrive 28ms after connect.
  t.mock.timers.tick(28);
  socket.emitEvent(['relayCapabilities', ['chat-threads-v1']]);
  const res = await sendPromise;
  assert.equal(res.messageId, 'thread-msg-1');

  // Reconnect against an older relay that sends no relayCapabilities within 1s still reports RELAY_UPGRADE_REQUIRED.
  socket.emitReserved('disconnect', 'transport close');
  const oldRelayPromise = client.send(opts);
  t.mock.timers.tick(200);
  socket.emitReserved('connect');
  await flush();
  t.mock.timers.tick(1000);
  const oldRes = await oldRelayPromise;
  assert.equal(oldRes.error?.code, 'RELAY_UPGRADE_REQUIRED');
});
