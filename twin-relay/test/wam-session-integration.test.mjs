// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { createServer } from 'node:http';
import test from 'node:test';
import express from 'express';
import { Server } from 'socket.io';
import { io as connect } from 'socket.io-client';
import { WamSessions } from '../dist/relay/wam-session.js';
import { mountTwinNamespace } from '../dist/relay/ws.js';
import { AuthError } from '../dist/relay/auth.js';
import { state } from '../dist/relay/state.js';

test('session HTTP login/renewal and socket reconnect keep identity and ownership', { timeout: 10_000 }, async t => {
  let subject = 'subject', owner = 'owner';
  const row = { botAppId: 'bot', ownerOid: 'owner', status: 'active' };
  const app = express();
  app.use(express.json());
  const server = createServer(app);
  const io = new Server(server);
  await new Promise(resolve => server.listen(0, '127.0.0.1', resolve));
  const base = `http://127.0.0.1:${server.address().port}`;
  const verify = async () => ({
    tid: 'tenant', oid: 'owner', aud: 'client', sub: 'subject',
    iss: 'https://login.microsoftonline.com/tenant/v2.0',
    exp: Math.floor(Date.now() / 1000) + 60,
  });
  const sessions = new WamSessions({
    enabled: true, signingSecret: 'integration-only-key', issuer: base,
    tenantId: 'tenant', audience: 'client', verifyIdToken: verify,
    authorizeBot: async (bot, oid) => {
      if (bot !== 'bot' || oid !== owner) throw new AuthError('INVALID_TOKEN', 'Not owner');
    },
    fetchImpl: async url => Response.json(String(url).includes('openid-configuration')
      ? { userinfo_endpoint: 'https://graph.microsoft.com/oidc/userinfo' } : { sub: subject }),
  });
  sessions.mount(app);
  mountTwinNamespace(io.of('/twin'), {
    tenantId: 'tenant', audience: 'client', requiredScope: 'twin.connect',
    joseVerifier: verify,
    wamOidcEnabled: true, wamSessions: sessions, getLayer: () => ({}),
    repo: {
      reload: async () => {},
      getByBotAppId: id => id === 'bot' ? row : null,
      readAuthPolicy: async id => id === 'bot' ? row : null,
    },
  });
  const clients = [];
  t.after(async () => {
    for (const socket of clients) socket.close();
    await new Promise(resolve => io.close(resolve));
    state.bots.clear(); state.buffer.clear();
  });
  async function exchange(action, body) {
    const response = await fetch(`${base}/api/auth/wam/${action}`, {
      method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify(body),
    });
    assert.equal(response.headers.get('cache-control'), 'no-store');
    return { status: response.status, body: await response.json() };
  }
  const initial = await exchange('login', { botAppId: 'bot', idToken: 'id-token', accessToken: 'userinfo-token' });
  assert.equal(initial.status, 200);
  const opened = session => {
    const socket = connect(`${base}/twin`, {
      transports: ['websocket'], reconnection: false,
      auth: { token: session, tokenType: 'wam-session', botAppId: 'bot' },
    });
    clients.push(socket);
    return new Promise((resolve, reject) => {
      socket.once('connect', () => resolve(socket));
      socket.once('connect_error', reject);
    });
  };
  const socket = await opened(initial.body.token);
  socket.close();
  const renewed = await exchange('renew', {
    botAppId: 'bot', sessionToken: initial.body.token, accessToken: 'fresh-userinfo-token',
  });
  assert.equal(renewed.status, 200);
  const reconnect = await opened(renewed.body.token);
  assert.equal(reconnect.connected, true);
  subject = 'another-subject';
  assert.equal((await exchange('renew', {
    botAppId: 'bot', sessionToken: renewed.body.token, accessToken: 'wrong-account-token',
  })).status, 401);
  owner = 'other';
  row.ownerOid = owner;
  await assert.rejects(opened(renewed.body.token), /INVALID_TOKEN/);
  assert.equal((await exchange('login', { botAppId: 'bot' })).status, 401);
});
