// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';

import {
  shell,
  renderBotsList,
  renderAccessDenied,
  resolvePortalShortlink,
  resolveCommunityUrl,
  resolveAdminContacts,
} from '../dist/portal/pages.js';

const session = { oid: 'owner', upn: 'owner@contoso.example', name: 'Owner', exp: Date.now() + 60_000 };
const ENV_KEYS = ['TWIN_PORTAL_SHORTLINK', 'TWIN_COMMUNITY_URL', 'TWIN_ADMIN_CONTACTS'];

function withCleanEnv(t) {
  const prev = Object.fromEntries(ENV_KEYS.map((k) => [k, process.env[k]]));
  for (const k of ENV_KEYS) delete process.env[k];
  t.after(() => {
    for (const k of ENV_KEYS) {
      if (prev[k] === undefined) delete process.env[k];
      else process.env[k] = prev[k];
    }
  });
}

test('portal branding links and admin contacts are omitted when unset', (t) => {
  withCleanEnv(t);

  const shellHtml = shell('Home', session, '<p>body</p>', { isAdmin: false, role: 'viewer' });
  assert.doesNotMatch(shellHtml, /class="portal-link"|class="flash info community-banner"|Join community|>community<\/a>/);

  const botsHtml = renderBotsList({
    session,
    myBots: [],
    canCreate: false,
    isAdmin: false,
    role: 'viewer',
  });
  assert.ok(botsHtml.includes('Ask an admin to add you.'));

  const deniedHtml = renderAccessDenied({
    session,
    title: 'Access denied',
    reason: 'Not on allowlist',
    oid: session.oid,
    upn: session.upn,
  });
  assert.doesNotMatch(deniedHtml, /Ping an admin to get added/);
});

test('portal branding links and admin contacts render external values when configured', (t) => {
  withCleanEnv(t);

  process.env.TWIN_PORTAL_SHORTLINK = 'https://twin.contoso.example';
  process.env.TWIN_COMMUNITY_URL = 'https://teams.microsoft.com/l/channel/contoso-general';
  process.env.TWIN_ADMIN_CONTACTS = 'Alice Admin <alice@contoso.example>, bob@contoso.example';

  const configuredShell = shell('Home', session, '<p>body</p>', { isAdmin: false, role: 'viewer' });
  assert.ok(configuredShell.includes('data-copy="https://twin.contoso.example/"'));
  assert.ok(configuredShell.includes('>twin.contoso.example</span>'));
  assert.ok(configuredShell.includes('href="https://teams.microsoft.com/l/channel/contoso-general"'));
  assert.ok(configuredShell.includes('Join community'));

  const configuredBots = renderBotsList({
    session,
    myBots: [],
    canCreate: false,
    isAdmin: false,
    role: 'viewer',
  });
  assert.ok(configuredBots.includes('Alice Admin ('));
  assert.ok(configuredBots.includes('alice@contoso.example'));
  assert.ok(configuredBots.includes('bob@contoso.example'));

  const configuredDenied = renderAccessDenied({
    session,
    title: 'Access denied',
    reason: 'Not on allowlist',
    oid: session.oid,
    upn: session.upn,
  });
  assert.ok(configuredDenied.includes('Ping an admin to get added:'));
  assert.ok(configuredDenied.includes('alice@contoso.example'));
  assert.ok(configuredDenied.includes('bob@contoso.example'));
});

test('invalid or disabled portal branding env values are safely ignored', () => {
  assert.equal(resolvePortalShortlink({ TWIN_PORTAL_SHORTLINK: 'off' }), undefined);
  assert.equal(resolvePortalShortlink({ TWIN_PORTAL_SHORTLINK: 'javascript:alert(1)' }), undefined);
  assert.equal(resolveCommunityUrl({ TWIN_COMMUNITY_URL: 'http://insecure.example' }), undefined);
  assert.deepEqual(resolveAdminContacts({ TWIN_ADMIN_CONTACTS: 'off' }), []);
  assert.deepEqual(resolveAdminContacts({ TWIN_ADMIN_CONTACTS: 'not-an-email, Valid <v@contoso.example>, plain@contoso.example' }), [
    { name: 'Valid', email: 'v@contoso.example' },
    { email: 'plain@contoso.example' },
  ]);
});
