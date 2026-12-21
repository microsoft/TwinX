// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';

import { buildUserList, queryAdminBots, queryAdminUsers } from '../dist/portal/routes.js';

const OWNER_A = 'aaaaaaaa-0000-4000-8000-000000000001';
const OWNER_B = 'bbbbbbbb-0000-4000-8000-000000000002';

function bot(id, ownerOid = OWNER_A, extra = {}) {
  return {
    botAppId: id, ownerOid, ownerDisplayName: 'Same name', ownerUpn: 'same@example.com',
    displayName: `Bot ${id}`, status: 'active', createdAt: 1, updatedAt: 1, ...extra,
  };
}

function user(oid, extra = {}) {
  return {
    oid, upn: `${oid}@example.com`, displayName: oid, entryLiteral: null,
    roles: ['viewer'], bot: null, botCount: 0, hasSignIn: true,
    lastSeen: 1, signInCount: 1, ...extra,
  };
}

function facet(result, key) {
  const found = result.list.facets.find((item) => item.key === key);
  assert.ok(found, `Missing ${key} facet`);
  return found;
}

function values(result, key) {
  return facet(result, key).options.map((option) => option.value);
}

test('UsersRepo membership alone marks sign-in, preserving canonical aliases, roles and bot counts', () => {
  const bots = [
    bot('a', ` ${OWNER_A.toUpperCase()} `, { ownerUpn: 'Old@Example.com' }),
    bot('b', OWNER_A, { ownerUpn: 'other@example.com' }),
    bot('c', OWNER_B),
  ];
  const built = buildUserList(bots, [
    { oid: OWNER_A, upn: 'NEW@example.com', name: 'New name', lastSeen: NaN, signInCount: -2 },
    { oid: OWNER_A.toUpperCase(), upn: 'new@example.com', name: 'New name', lastSeen: NaN, signInCount: NaN },
    { oid: 'legacy-viewer', upn: 'viewer@example.com', name: 'Viewer', lastSeen: 0, signInCount: 0 },
  ], ['new@EXAMPLE.com', 'allowlisted-admin@example.com'], [OWNER_A.toUpperCase()],
  ['OTHER@example.com', 'creator@example.com', '*@example.com']);

  const owner = built.rows.find((row) => row.oid === OWNER_A);
  assert.equal(owner.botCount, 2);
  assert.equal(owner.hasSignIn, true);
  assert.deepEqual(owner.roles, ['owner', 'admin', 'creator']);
  assert.equal(built.rows.filter((row) => row.oid === OWNER_A).length, 1);
  assert.equal(built.rows.filter((row) => row.upn?.toLowerCase() === 'new@example.com').length, 0);
  assert.equal(built.rows.find((row) => row.oid === OWNER_B).hasSignIn, undefined);
  assert.equal(built.patterns.length, 1);
  const signedIn = queryAdminUsers(built.rows, {});
  assert.equal(signedIn.list.signedInOnly, true);
  assert.deepEqual(new Set(signedIn.rows.map((row) => row.oid)), new Set([OWNER_A, 'legacy-viewer']));
  const all = queryAdminUsers(built.rows, { signedIn: '0' });
  assert.equal(all.list.signedInOnly, false);
  assert.equal(all.list.total, 5);
});

test('signed-in scope requires true rather than counter or timestamp heuristics', () => {
  const rows = [
    user('real', { lastSeen: undefined, signInCount: undefined }),
    user('synthetic', { hasSignIn: undefined, lastSeen: Date.now(), signInCount: 100 }),
    user('not-real', { hasSignIn: false }),
  ];
  assert.deepEqual(queryAdminUsers(rows, {}).rows.map((row) => row.oid), ['real']);
  assert.equal(queryAdminUsers(rows, { signedIn: '0' }).list.total, 3);
  assert.equal(queryAdminUsers(rows, { signedIn: ['0', '1'] }).list.total, 1);
  assert.equal(queryAdminUsers(rows, { signedIn: ['1', '0'] }).list.total, 3);
  assert.equal(queryAdminUsers(rows, { signedIn: 'invalid' }).list.total, 1);
});

test('malformed sign-in metadata does not destabilize sorting or hide actual users', () => {
  const rows = [
    user('c', { lastSeen: NaN, signInCount: NaN }),
    user('b', { lastSeen: Infinity, signInCount: undefined }),
    user('a', { lastSeen: undefined, signInCount: Infinity }),
    user('recent', { lastSeen: 50, signInCount: 50 }),
  ];
  for (const sort of ['lastSeen', 'signIns']) {
    const result = queryAdminUsers(rows, { sort });
    assert.deepEqual(result.rows.map((row) => row.oid), ['recent', 'a', 'b', 'c']);
    assert.deepEqual(queryAdminUsers([...rows].reverse(), { sort }).rows, result.rows);
  }
});

test('Users role OR facet excludes its own column after search and sign-in scope', () => {
  const rows = [
    user('match-a', { roles: ['owner', 'admin'], botCount: 2 }),
    user('match-b', { roles: ['owner', 'creator'], botCount: 10 }),
    user('match-c'),
    user('match-d', { roles: ['creator'], botCount: 2 }),
    user('outside-query', { roles: ['admin'], botCount: 99 }),
    user('match-hidden', { hasSignIn: undefined, roles: ['owner'], botCount: 90 }),
  ];
  const result = queryAdminUsers(rows, { q: 'match', role: ['admin', 'creator'] });
  assert.deepEqual(new Set(result.rows.map((row) => row.oid)), new Set(['match-a', 'match-b', 'match-d']));
  assert.deepEqual(values(result, 'role'), ['admin', 'creator', 'owner', 'viewer']);
  assert.deepEqual(result.list.facets.map((item) => item.key), ['role']);
  assert.deepEqual(facet(result, 'role').selected, ['admin', 'creator']);
  assert.equal(queryAdminUsers(rows, { role: [] }).list.total, 5);
  assert.equal(queryAdminUsers(rows, { role: '' }).list.total, 5);
});

test('Users facets use all matching rows before pagination and preserve bot-count sorting', () => {
  const rows = Array.from({ length: 30 }, (_, i) => user(`user-${String(i).padStart(2, '0')}`, {
    displayName: 'Same name', botCount: i, roles: i === 29 ? ['admin'] : ['viewer'],
  }));
  const raw = { q: 'user', sort: 'name', order: 'desc', page: '2', pageSize: '10' };
  const result = queryAdminUsers(rows, raw);
  assert.equal(result.list.total, 30);
  assert.deepEqual(result.rows.map((row) => row.oid), rows.slice(10, 20).map((row) => row.oid));
  assert.deepEqual(values(result, 'role'), ['admin', 'viewer']);
  assert.deepEqual(queryAdminUsers([...rows].reverse(), raw).rows, result.rows);
  const filtered = queryAdminUsers(rows, { ...raw, role: 'admin' });
  assert.equal(filtered.list.total, 1);
  assert.equal(filtered.list.page, 1);
  assert.deepEqual(filtered.rows.map((row) => row.botCount), [29]);
  assert.deepEqual(queryAdminUsers(rows, { sort: 'bots', order: 'desc', pageSize: '10' }).rows.map((row) => row.botCount),
    [29, 28, 27, 26, 25, 24, 23, 22, 21, 20]);
});

test('bot owner search remains available through q; fleet state remains independent', () => {
  const bots = [
    bot('a', OWNER_A.toUpperCase()),
    bot('b', OWNER_B, { status: 'error' }),
    bot('c', OWNER_A, { status: 'provisioning' }),
    bot('d', 'fixture-owner', { ownerDisplayName: 'Fixture owner' }),
  ];
  const fleet = { a: { connected: true }, b: { connected: true } };
  assert.deepEqual(queryAdminBots(bots, fleet, { q: OWNER_A.toUpperCase() }).rows.map((row) => row.botAppId), ['a', 'c']);
  assert.deepEqual(queryAdminBots(bots, fleet, { q: 'fixture-owner' }).rows.map((row) => row.botAppId), ['d']);
  assert.equal(queryAdminBots(bots, fleet, { q: 'same@example.com' }).list.total, 4);
  const selected = queryAdminBots(bots, fleet, {
    q: 'Bot', status: ['active', 'error'], connection: 'online',
  });
  assert.equal(facet(selected, 'status').label, 'Registry status');
  assert.deepEqual(selected.rows.map((row) => row.botAppId), ['a', 'b']);
  assert.deepEqual(values(selected, 'status'), ['active', 'error']);
  assert.deepEqual(values(selected, 'connection'), ['offline', 'online']);
  const offline = queryAdminBots(bots, fleet, { q: OWNER_A, connection: 'offline' });
  assert.deepEqual(offline.rows.map((row) => row.botAppId), ['c']);
  assert.deepEqual(values(offline, 'connection'), ['offline', 'online']);
  assert.deepEqual(values(offline, 'status'), ['provisioning']);
});

test('unknown selected values stay visible with zero results', () => {
  const rows = [user('a')];
  const unknownUser = queryAdminUsers(rows, { role: 'missing-role' });
  assert.equal(unknownUser.list.total, 0);
  assert.deepEqual(values(unknownUser, 'role'), ['missing-role', 'viewer']);
  const bots = [bot('a')];
  const unknownBot = queryAdminBots(bots, {}, { status: 'missing-state', connection: 'missing-connection' });
  assert.equal(unknownBot.list.total, 0);
  assert.deepEqual(values(unknownBot, 'status'), ['missing-state']);
  assert.deepEqual(values(unknownBot, 'connection'), ['missing-connection']);
});

test('reported bot versions support OR within version and AND across every other filter', () => {
  const bots = [
    bot('a'), bot('b'), bot('c'), bot('d', OWNER_B, { displayName: 'Excluded' }),
    bot('e', OWNER_A, { status: 'error' }), bot('f'), bot('g'),
  ];
  const fleet = {
    a: { connected: true, agentVersion: '1.2.0' },
    b: { connected: false, agentVersion: '1.10.0-beta.1+Build.A' },
    c: { connected: false, agentVersion: ' ' },
    d: { connected: false, agentVersion: '1.2.0' },
    e: { connected: false, agentVersion: '1.2.0' },
    f: { connected: false, agentVersion: '1.10.0-beta.1+build.a' },
  };
  const result = queryAdminBots(bots, fleet, {
    q: 'Bot', status: 'active', connection: 'offline',
    version: ['1.2.0', '1.10.0-beta.1+Build.A'],
  });
  assert.deepEqual(result.rows.map((row) => row.botAppId), ['b']);
  assert.deepEqual(facet(result, 'version').selected, ['1.10.0-beta.1+Build.A', '1.2.0']);
  assert.deepEqual(new Set(values(result, 'version')),
    new Set(['1.2.0', '1.10.0-beta.1+Build.A', '1.10.0-beta.1+build.a', '__unknown__']));
  assert.deepEqual(values(result, 'connection'), ['offline', 'online']);
  assert.deepEqual(values(result, 'status'), ['active', 'error']);
  const unknown = queryAdminBots(bots, fleet, { version: '__unknown__' });
  assert.deepEqual(unknown.rows.map((row) => row.botAppId), ['c', 'g']);
  assert.equal(facet(unknown, 'version').options.find((option) => option.value === '__unknown__').label, 'Unknown');
  const missing = queryAdminBots(bots, fleet, { q: 'no matches', version: ['99.0.0', '__unknown__'] });
  assert.equal(missing.list.total, 0);
  assert.deepEqual(facet(missing, 'version').options, [
    { value: '99.0.0', label: '99.0.0' }, { value: '__unknown__', label: 'Unknown' },
  ]);
});

test('version facets include off-page reported versions, sort numerically and preserve prerelease/build strings', () => {
  const bots = Array.from({ length: 30 }, (_, i) => bot(String(i).padStart(2, '0')));
  const fleet = Object.fromEntries(bots.map((b) => [b.botAppId, { connected: false, agentVersion: '1.2.0' }]));
  fleet['28'].agentVersion = '1.10.0';
  fleet['29'].agentVersion = ' 2.0.0-rc.1+Build.X ';
  const raw = { sort: 'name', order: 'asc', page: '2', pageSize: '10' };
  const result = queryAdminBots(bots, fleet, raw);
  assert.deepEqual(values(result, 'version'), ['1.2.0', '1.10.0', '2.0.0-rc.1+Build.X']);
  assert.deepEqual(result.list.facets.map((item) => item.key), ['status', 'connection', 'version', 'provider']);
  assert.deepEqual(queryAdminBots([...bots].reverse(), fleet, raw), result);
  const selected = queryAdminBots(bots, fleet, { ...raw, version: '2.0.0-rc.1+Build.X' });
  assert.equal(selected.list.total, 1);
  assert.equal(selected.list.page, 1);
  assert.equal(selected.rows[0].botAppId, '29');
  assert.equal(queryAdminBots(bots, fleet, { version: [] }).list.total, 30);
  assert.equal(queryAdminBots(bots, fleet, { version: '2.0.0-rc.1+build.x' }).list.total, 0);
  assert.equal(queryAdminBots(bots, fleet, { q: '2.0.0-rc.1+Build.X' }).list.total, 0,
    'version filtering does not expand the existing global search scope');
});

test('facet inputs are bounded, malformed selections fail closed, and valid unknown strings remain selectable', () => {
  const rows = [user('a')];
  for (const role of [{ nested: 'viewer' }, ['viewer', 1], Array(101).fill('viewer'), 'x'.repeat(129)]) {
    const result = queryAdminUsers(rows, { role });
    assert.equal(result.list.total, 0);
    assert.deepEqual(facet(result, 'role').selected, ['[invalid filter]']);
    assert.ok(values(result, 'role').includes('[invalid filter]'));
  }
  assert.equal(queryAdminUsers(rows, { role: Array(100).fill('viewer') }).list.total, 1);
  const maximum = 'x'.repeat(128);
  assert.deepEqual(facet(queryAdminUsers(rows, { role: maximum }), 'role').selected, [maximum]);
  const unknownVersion = '<script>alert(1)</script>';
  const unknown = queryAdminBots([bot('a')], {}, { version: unknownVersion });
  assert.equal(unknown.list.total, 0);
  assert.ok(values(unknown, 'version').includes(unknownVersion));
  const oversizedVersion = queryAdminBots([bot('a')], {}, { version: 'x'.repeat(129) });
  assert.equal(oversizedVersion.list.total, 0);
  assert.deepEqual(facet(oversizedVersion, 'version').selected, ['[invalid filter]']);
});

test('bot facets and pagination are deterministic and do not mutate source arrays', () => {
  const bots = Array.from({ length: 30 }, (_, i) => bot(String(i).padStart(2, '0'),
    i % 2 ? OWNER_A : OWNER_B, { displayName: 'Same name', status: i === 29 ? 'error' : 'active' }));
  const raw = { sort: 'name', order: 'desc', page: '2', pageSize: '10' };
  const result = queryAdminBots(bots, {}, raw);
  assert.equal(result.list.total, 30);
  assert.deepEqual(result.rows.map((row) => row.botAppId), bots.slice(10, 20).map((row) => row.botAppId));
  assert.deepEqual(values(result, 'status'), ['active', 'error']);
  assert.deepEqual(queryAdminBots([...bots].reverse(), {}, raw), result);
  assert.equal(bots[0].botAppId, '00');
  assert.equal(bots.at(-1).botAppId, '29');
});
