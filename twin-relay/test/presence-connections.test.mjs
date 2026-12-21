// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { mkdtemp, rm } from 'node:fs/promises';
import { join } from 'node:path';
import { JsonBackend } from '../dist/registry/json-backend.js';
import { TableBackend } from '../dist/registry/table-backend.js';
import { PresenceConnections } from '../dist/registry/presence-connections.js';
import { PresenceNotifications, PRESENCE_STARTUP_GRACE_MS } from '../dist/relay/presence.js';
import { getBotConnectionInfo, getBotState, restoreConnectionHistory, state } from '../dist/relay/state.js';
import { renderBotDetail, renderBotsList, renderAdminBots } from '../dist/portal/pages.js';

const botAppId = '11111111-1111-4111-8111-111111111111';
const registration = (connectionId, lastConnectedAt) => ({
  connectionId, lastConnectedAt, machineName: `${connectionId}-host`, agentVersion: '0.6.71',
});
const event = (connectionId, name, confirmedAt, id = name) => ({
  botAppId, connectionId, state: name, confirmedAt, id, previousState: 'online',
});

async function local(t) {
  const dir = await mkdtemp(join(process.cwd(), '.presence-connections-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const options = { botsPath: join(dir, 'registry.json'), settingsPath: join(dir, 'settings.json') };
  const backend = new JsonBackend(options);
  await backend.init();
  return { backend, reopen: () => new JsonBackend(options), connections: new PresenceConnections(backend) };
}

test('new socket fences old-worker metadata, state, history admission and notifications', async t => {
  const { backend, connections: oldWorker, reopen } = await local(t);
  const newWorker = new PresenceConnections(reopen());
  await oldWorker.register(botAppId, registration('A', 1000), () => true);
  assert.equal(await oldWorker.confirm(event('A', 'online', 11_000)), true);
  await newWorker.register(botAppId, registration('B', 12_000), () => true);
  const before = await backend.readPresenceState(botAppId);
  await oldWorker.checkpoint(botAppId, 'A', 99_000, 100_000);
  assert.equal(await oldWorker.confirm(event('A', 'offline', 161_000)), false);
  assert.equal(await oldWorker.isCurrent(event('A', 'online', 11_000)), false);
  assert.deepEqual(await backend.readPresenceState(botAppId), before);
  await newWorker.checkpoint(botAppId, 'B', 50_000, 51_000);
  assert.equal(await newWorker.confirm(event('B', 'offline', 111_000)), true);
  assert.equal(await newWorker.isCurrent(event('B', 'offline', 111_000)), true);
  const saved = (await backend.readPresenceState(botAppId)).row;
  assert.equal(saved.machineName, 'B-host');
  assert.equal(saved.lastConnectedAt, 12_000);
  assert.equal(saved.lastSeenAt, 50_000);
});

test('ETag conflict between ownership read and write cannot be retried as a new owner', async t => {
  const { backend, connections } = await local(t);
  await connections.register(botAppId, registration('A', 1000), () => true);
  const current = await backend.readPresenceState(botAppId);
  const saved = backend.compareAndSetPresenceState.bind(backend);
  let interfere = true;
  backend.compareAndSetPresenceState = async (row, revision) => {
    if (interfere) {
      interfere = false;
      await saved({ ...current.row, ...registration('B', 2000), lastSeenAt: 2000 }, current.revision);
    }
    return saved(row, revision);
  };
  assert.equal(await connections.confirm(event('A', 'online', 11_000)), false);
  assert.equal((await backend.readPresenceState(botAppId)).row.connectionId, 'B');
});

test('restored history never resurrects uptime, a live socket, capability or tunnel', async t => {
  const { connections, reopen } = await local(t);
  await connections.register(botAppId, registration('A', 1000), () => true);
  await connections.checkpoint(botAppId, 'A', 25_000, 30_000);
  state.bots.clear();
  t.after(() => state.bots.clear());
  restoreConnectionHistory(await reopen().loadPresenceStates());
  const info = getBotConnectionInfo(botAppId);
  assert.equal(info.connected, false);
  assert.equal(info.connectedSince, null);
  assert.equal(info.lastConnectedAt, 1000);
  assert.equal(info.lastSeenAt, 25_000);
  assert.equal(info.machineName, 'A-host');
  assert.equal(info.agentVersion, '0.6.71');
  assert.deepEqual(info.caps, []);
  const live = getBotState(botAppId);
  live.socket = { connected: true, id: 'B' };
  live.connectedSince = 100_000;
  live.lastConnectedAt = 100_000;
  live.machineName = 'B-host';
  restoreConnectionHistory(await reopen().loadPresenceStates());
  assert.equal(getBotConnectionInfo(botAppId).connectedSince, 100_000);
  assert.equal(getBotConnectionInfo(botAppId).machineName, 'B-host');
});

test('restored history cannot announce offline even when another worker stops checkpointing', async t => {
  const { connections, reopen } = await local(t);
  await connections.register(botAppId, registration('A', 1000), () => true);
  await connections.confirm(event('A', 'online', 11_000));
  await connections.checkpoint(botAppId, 'A', 300_000);
  let now = 300_000;
  const calls = [];
  const service = new PresenceNotifications({
    startedAt: now, initial: await reopen().loadPresenceStates(), now: () => now,
    save: async row => { calls.push(['save', row]); return connections.confirm(row); },
    send: async row => { calls.push(['send', row]); return { kind: 'sent', messageId: 'test' }; },
  });
  for (const elapsed of [PRESENCE_STARTUP_GRACE_MS, 3_600_000, 86_400_000]) {
    now += elapsed;
    await service.tick();
  }
  assert.deepEqual(calls, []);
  assert.equal((await reopen().readPresenceState(botAppId)).row.state, 'online');
});

test('an unregistered replacement immediately invalidates old notifications and cannot authorize its own', async () => {
  let now = 400_000;
  const calls = [];
  const service = new PresenceNotifications({
    startedAt: 0, initial: [], now: () => now,
    save: async row => { calls.push(row); },
    send: async () => ({ kind: 'sent', messageId: 'test' }),
  });
  const baseline = { botAppId, state: 'online', confirmedAt: 1, connectionId: 'A' };
  service.observe(botAppId, true, 'A', baseline);
  service.observe(botAppId, false, 'A');
  service.observe(botAppId, true, 'B');
  service.restoreBaseline([{ ...baseline, connectionId: 'B', confirmedAt: 2 }]);
  now += 600_000;
  await service.tick();
  service.observe(botAppId, false, 'B');
  now += 60_000;
  await service.tick();
  assert.deepEqual(calls, [], 'neither startup reads nor unregistered disconnects authorize notices');
});

test('async registration enables only the existing local observation without resetting its start', async () => {
  let now = 400_000;
  const calls = [];
  const service = new PresenceNotifications({
    startedAt: 0, initial: [], now: () => now,
    save: async row => { calls.push(row); },
    send: async () => ({ kind: 'sent', messageId: 'test' }),
  });
  service.observe(botAppId, true, 'A');
  now += 10_000;
  await service.tick();
  assert.deepEqual(calls, []);
  service.observe(botAppId, true, 'A', { botAppId, connectionId: 'A', state: 'offline', confirmedAt: 1 });
  await service.tick();
  assert.equal(calls.length, 1);
  assert.equal(calls[0].state, 'online');
  assert.equal(service.observations.get(botAppId).connectedSince, 400_000);
});

test('observed disconnect confirms at 60 seconds even if final checkpoint was lost', async t => {
  const { connections } = await local(t);
  await connections.register(botAppId, registration('A', 1000), () => true);
  await connections.confirm(event('A', 'online', 11_000));
  assert.equal(await connections.confirm({
    ...event('A', 'offline', 61_000), disconnectedAt: 1000,
  }), true);
});

test('committed event resumes history append without creating a second transition', async t => {
  const { backend, connections } = await local(t);
  await connections.register(botAppId, registration('A', 1000), () => true);
  const e = event('A', 'online', 11_000);
  assert.equal(await connections.confirm(e), true);
  const before = await backend.readPresenceState(botAppId);
  assert.equal(await connections.confirm(e), true);
  assert.deepEqual(await backend.readPresenceState(botAppId), before);
  assert.equal(await connections.confirm({ ...e, id: 'duplicate' }), false);
});

test('registration requires a live connection and successful storage admission', async t => {
  const { backend, connections } = await local(t);
  await assert.rejects(connections.register(botAppId, registration('A', 1000), () => false), /closed/);
  assert.equal(await backend.readPresenceState(botAppId), undefined);
  backend.compareAndSetPresenceState = async () => false;
  await assert.rejects(connections.register(botAppId, registration('A', 1000), () => true), /conflicted/);
  backend.readPresenceState = async () => { throw new Error('storage down'); };
  await assert.rejects(connections.isCurrent(event('A', 'online', 10_000)), /storage down/);
});

test('two notification evaluators fence old sockets and retain exact debounce thresholds', async t => {
  const { connections } = await local(t);
  let now = 0;
  const saved = [], sent = [];
  const make = () => new PresenceNotifications({
    startedAt: 0, initial: [], now: () => now,
    save: async row => {
      if (!await connections.confirm(row)) return false;
      saved.push(row);
      return true;
    },
    send: async row => {
      if (await connections.isCurrent(row)) sent.push(row);
      return { kind: 'sent', messageId: 'test' };
    },
  });
  const a = make(), b = make();
  now = PRESENCE_STARTUP_GRACE_MS;
  const ra = await connections.register(botAppId, registration('A', now), () => true);
  a.observe(botAppId, true, 'A', ra);
  now += 9999; await a.tick(); assert.equal(sent.length, 0);
  now++; await a.tick(); assert.equal(sent.length, 1);
  const rb = await connections.register(botAppId, registration('B', now), () => true);
  b.observe(botAppId, true, 'B', rb);
  a.observe(botAppId, false, 'A');
  now += 60_000; await a.tick(); await b.tick();
  assert.equal(saved.length, 1, 'no stale offline or duplicate online');
  b.observe(botAppId, false, 'A');
  now += 60_000; await b.tick(); assert.equal(saved.length, 1);
  b.observe(botAppId, false, 'B');
  now += 59_999; await b.tick(); assert.equal(saved.length, 1);
  now++; await b.tick(); assert.equal(saved.at(-1).state, 'offline');
  assert.equal(sent.at(-1).connectionId, 'B');
});

test('Table writes require exact ETag/create and do not fall back on conflict or outage', async () => {
  const backend = new TableBackend({ endpoint: 'https://example.table.core.windows.net', tableName: 'registrytest' });
  const calls = [];
  const row = { botAppId, state: 'online', confirmedAt: 10, ...registration('A', 1), lastSeenAt: 9 };
  backend.client = {
    getEntity: async () => ({ ...row, etag: 'r1' }),
    createEntity: async e => calls.push(['create', e]),
    updateEntity: async (e, mode, options) => calls.push(['update', e, mode, options]),
  };
  assert.equal((await backend.readPresenceState(botAppId)).revision, 'r1');
  assert.equal(await backend.compareAndSetPresenceState(row, null), true);
  assert.equal(await backend.compareAndSetPresenceState(row, 'r1'), true);
  assert.equal(calls[0][0], 'create');
  assert.equal(calls[1][2], 'Replace');
  assert.equal(calls[1][3].etag, 'r1');
  assert.ok(calls[1][3].abortSignal);
  for (const code of [409, 412, 503]) {
    backend.client.updateEntity = async () => { throw Object.assign(new Error('unavailable'), { statusCode: code }); };
    if (code === 503) await assert.rejects(backend.compareAndSetPresenceState(row, 'r1'), /unavailable/);
    else assert.equal(await backend.compareAndSetPresenceState(row, 'r1'), false);
  }
  await assert.rejects(backend.compareAndSetPresenceState(row, '*'), /invalid presence revision/);
});

test('restored history uses existing portal layout while live since uses only current socket start', () => {
  const session = { oid: 'owner', upn: 'owner@example.test', name: 'Owner' };
  const bot = { botAppId, ownerOid: 'owner', ownerUpn: session.upn, displayName: 'Fixture', status: 'active', createdAt: 1000 };
  const history = { connected: false, connectedSince: null, lastConnectedAt: 1000, lastSeenAt: 2000, machineName: 'A-host', caps: [] };
  const render = connection => renderBotDetail({ session, bot, connection, isOwner: true, isAdmin: false });
  const offline = render(history);
  assert.doesNotMatch(offline, /<th>Last connected<\/th>/);
  assert.match(offline, /A-host/);
  assert.match(offline, /1970-01-01T00:00:02/);
  assert.doesNotMatch(offline.match(/<tr><th>Connection<\/th><td>.*?<\/td><\/tr>/s)?.[0] ?? '', /never connected/);
  const online = render({ ...history, connected: true, connectedSince: 5000 });
  assert.doesNotMatch(online, /<th>Last connected<\/th>/);
  assert.match(online, /1970-01-01T00:00:05/);
  const lists = [
    renderBotsList({ session, myBots: [bot], myBotsConnections: { [botAppId]: history }, canCreate: false, isAdmin: false }),
    renderAdminBots({
      session, bots: [bot], fleetConnections: { [botAppId]: history },
      list: { q: '', sort: 'created', order: 'desc', page: 1, pageSize: 25, total: 1, sortOptions: [] },
    }),
  ];
  for (const html of lists) {
    assert.match(html, /Last reported hosting machine/);
    assert.match(html, /A-host/);
    assert.doesNotMatch(html, /<div class="cell-sub">last seen /);
  }
});
