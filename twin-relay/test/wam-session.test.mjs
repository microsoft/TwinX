import assert from 'node:assert/strict';
import test from 'node:test';
import { WamSessions } from '../dist/relay/wam-session.js';
import { AuthError } from '../dist/relay/auth.js';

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
