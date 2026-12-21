// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import express from 'express';
import { WamSessions } from '../dist/relay/wam-session.js';
import { AuthError } from '../dist/relay/auth.js';
import { buildPortalRouter } from '../dist/portal/routes.js';

function setup(overrides = {}) {
  let owner = 'owner', subject = 'subject', fail = false;
  const calls = [];
  const options = {
    enabled: true, tenantId: 'tenant', audience: 'client', issuer: 'https://relay.example',
    signingSecret: 'isolated-test-key',
    verifyIdToken: async () => ({
      tid: 'tenant', oid: 'owner', sub: 'subject', aud: 'client',
      iss: 'https://login.microsoftonline.com/tenant/v2.0',
      exp: Math.floor(Date.now() / 1000) + 60,
    }),
    authorizeBot: async (bot, oid) => {
      if (bot !== 'bot' || oid !== owner) throw new AuthError('INVALID_TOKEN', 'Not owner');
    },
    fetchImpl: async (url, init) => {
      calls.push({ url: String(url), init });
      if (String(url).includes('openid-configuration')) {
        return Response.json({ userinfo_endpoint: 'https://graph.microsoft.com/oidc/userinfo' });
      }
      return fail ? Response.json({}, { status: 401 }) : Response.json({ sub: subject });
    },
    ...overrides,
  };
  return {
    sessions: new WamSessions(options), options, calls,
    changeOwner: value => { owner = value; },
    changeSubject: value => { subject = value; },
    denyMicrosoft: () => { fail = true; },
  };
}

test('WAM login exchanges verified identity for scoped sessions and renews through UserInfo after ID expiry', async t => {
  t.mock.timers.enable({ apis: ['Date'], now: Date.now() });
  const h = setup();
  const initial = await h.sessions.login('id-token', 'opaque-microsoft-token', 'bot');
  assert.equal((await h.sessions.authorize(initial.token, 'bot')).oid, 'owner');
  t.mock.timers.tick(16 * 60_000);
  await assert.rejects(h.sessions.authorize(initial.token, 'bot'), err => err.code === 'INVALID_TOKEN');
  const renewed = await h.sessions.renew(initial.token, 'new-microsoft-token', 'bot');
  assert.equal((await h.sessions.authorize(renewed.token, 'bot')).oid, 'owner');
  assert.ok(renewed.expiresAt > initial.expiresAt);
  assert.equal(h.calls.at(-1).init.headers.authorization, 'Bearer new-microsoft-token');
  assert.equal(h.calls.filter(c => c.url.includes('openid-configuration')).length, 1);
  t.mock.timers.tick(8 * 60 * 60_000);
  await assert.rejects(h.sessions.renew(renewed.token, 'microsoft-token', 'bot'), err => err.code === 'ERR_JWT_EXPIRED');
});

test('renewal and connection reject changed identities and ownership', async () => {
  for (const change of ['changeSubject', 'changeOwner', 'denyMicrosoft']) {
    const h = setup();
    const session = await h.sessions.login('id-token', 'access-token', 'bot');
    h[change]('someone-else');
    await assert.rejects(h.sessions.renew(session.token, 'access-token', 'bot'));
    if (change === 'changeOwner') {
      await assert.rejects(h.sessions.authorize(session.token, 'bot'));
    }
  }
});

test('session keys, issuer, audience, bot binding and activation isolate credentials', async () => {
  const h = setup();
  const session = await h.sessions.login('id-token', 'access-token', 'bot');
  await assert.rejects(h.sessions.authorize(session.token, 'another-bot'));
  for (const config of [
    { enabled: false }, { signingSecret: 'different-key' },
    { issuer: 'https://different-relay.example' }, { audience: 'different-client' },
  ]) await assert.rejects(setup(config).sessions.authorize(session.token, 'bot'));
  const parts = session.token.split('.');
  parts[1] = Buffer.from(JSON.stringify({ oid: 'attacker' })).toString('base64url');
  await assert.rejects(h.sessions.authorize(parts.join('.'), 'bot'));
});

test('initial login rejects expired/unscoped identities, mismatched UserInfo and arbitrary discovery endpoints', async () => {
  for (const override of [{ exp: 0 }, { aud: 'wrong' }, { scp: 'twin.connect' }, { oid: '' }]) {
    const h = setup();
    const verify = h.options.verifyIdToken;
    h.options.verifyIdToken = async () => ({ ...await verify(), ...override });
    await assert.rejects(h.sessions.login('id-token', 'access-token', 'bot'));
  }
  const h = setup();
  h.changeSubject('another-subject');
  await assert.rejects(h.sessions.login('id-token', 'access-token', 'bot'));
  const redirected = setup({
    fetchImpl: async () => Response.json({ userinfo_endpoint: 'https://attacker.invalid' }),
  });
  await assert.rejects(redirected.sessions.login('id-token', 'access-token', 'bot'));
  const disabled = setup({ enabled: false });
  await assert.rejects(disabled.sessions.login('id-token', 'access-token', 'bot'), err => err.code === 'OIDC_DISABLED');
});

test('authorizeBearer validates WAM session tokens with bot scoping, expiry and ownership', async t => {
  t.mock.timers.enable({ apis: ['Date'], now: Date.now() });
  const h = setup();
  const session = await h.sessions.login('id-token', 'access-token', 'bot');
  const anyRoute = await h.sessions.authorizeBearer(session.token);
  assert.equal(anyRoute.oid, 'owner');
  assert.equal(anyRoute.botAppId, 'bot');
  const scoped = await h.sessions.authorizeBearer(session.token, 'bot');
  assert.equal(scoped.oid, 'owner');
  await assert.rejects(h.sessions.authorizeBearer(session.token, 'other-bot'), err => err.code === 'INVALID_TOKEN');
  h.changeOwner('someone-else');
  await assert.rejects(h.sessions.authorizeBearer(session.token, 'bot'), err => err.code === 'INVALID_TOKEN');
  h.changeOwner('owner');
  t.mock.timers.tick(16 * 60_000);
  await assert.rejects(h.sessions.authorizeBearer(session.token, 'bot'), err => err.code === 'INVALID_TOKEN');
});

test('buildPortalRouter allows WAM bearer only on scoped bot/guides/preset routes and rejects others', async t => {
  const h = setup();
  const session = await h.sessions.login('id-token', 'access-token', 'bot');
  const botRow = {
    botAppId: 'bot', ownerOid: 'owner', ownerUpn: 'owner@example.test', ownerDisplayName: 'Owner',
    displayName: 'Test Bot', status: 'active', presetSlug: 'robot', iconColor: null, iconOutline: null,
    createdAt: 1, updatedAt: 1,
  };
  const app = express();
  app.use('/portal', buildPortalRouter({
    cfg: {
      tenantId: 'tenant', appRegClientId: 'client', twinScope: 'twin.connect',
      publicBaseUrl: 'https://relay.example', uamiClientId: '', cookieSecret: 'isolated-test-key',
      admins: ['owner@example.test'], runningOnAzure: false, wamOidcEnabled: true,
    },
    repo: { getByBotAppId: id => (id === 'bot' ? botRow : null), listAll: () => [botRow], reload: async () => {}, refreshOwnerOnSignIn: async () => {} },
    settings: { get: () => ({ allowedCreators: [], dbAdmins: [], networkUsers: [] }) },
    adminSettings: { get: () => ({}) },
    users: { upsertSignIn: async () => {} },
    onRegistryChange: () => {},
    getConnectionInfo: () => null,
    kickBot: () => false,
    sendCommand: () => false,
    azureOperations: {},
    wamSessions: h.sessions,
  }));
  const listener = await new Promise(resolve => { const s = app.listen(0, '127.0.0.1', () => resolve(s)); });
  t.after(() => new Promise(resolve => { listener.closeAllConnections?.(); listener.close(resolve); }));
  const base = `http://127.0.0.1:${listener.address().port}`;
  const headers = { authorization: `Bearer ${session.token}`, accept: 'application/json' };

  const appearance = await fetch(`${base}/portal/bots/bot/appearance`, { headers });
  await appearance.text();
  assert.equal(appearance.status, 200);
  const guides = await fetch(`${base}/portal/guides`, { headers });
  await guides.text();
  assert.equal(guides.status, 200);
  const crossBot = await fetch(`${base}/portal/bots/other-bot/appearance`, { headers });
  await crossBot.text();
  assert.equal(crossBot.status, 401);
  const adminRoute = await fetch(`${base}/portal/admin`, { headers });
  await adminRoute.text();
  assert.equal(adminRoute.status, 401);
  const registerRoute = await fetch(`${base}/portal/register`, { headers });
  await registerRoute.text();
  assert.equal(registerRoute.status, 401);
});
