// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { readFileSync } from 'node:fs';
import { runInNewContext } from 'node:vm';
import { PresenceNotifications, PRESENCE_STARTUP_GRACE_MS } from '../dist/relay/presence.js';
import { PresenceConnections } from '../dist/registry/presence-connections.js';
import { sendPresence } from '../dist/relay/presence-send.js';
import { state } from '../dist/relay/state.js';
import { refCacheKey } from '../dist/relay/refs-store.js';
import { log } from '../dist/shared/log.js';
import { BotsRepo } from '../dist/registry/bots-repo.js';

const botAppId = '11111111-1111-4111-8111-111111111111';
const ownerOid = '22222222-2222-4222-8222-222222222222';
const tenantId = '33333333-3333-4333-8333-333333333333';
const source = readFileSync(new URL('../dist/index.js', import.meta.url), 'utf8');
const wiring = source.slice(source.indexOf('let presenceHistory;'), source.indexOf('// 4. Express + socket.io.'));
const observe = /onConnectionChanged: (\(botAppId, connected, connectionId, baseline\) => presence\.observe\(botAppId, connected, connectionId, baseline\))/.exec(source)?.[1];
const shutdown = source.slice(source.indexOf("process.on('SIGTERM', () => {") + "process.on('SIGTERM', () => {".length,
  source.indexOf("log.info('[boot] SIGTERM');"));
assert.ok(wiring.includes('void initializePresence()'));
assert.ok(observe);
assert.ok(shutdown.includes('presence.stop()'));

async function harness(t, initialState = 'online', failFirst = false, enabled = false) {
  let now = 0, opens = 0, intervalStarts = 0, loads = 0, gateReads = 0;
  const pending = Promise.withResolvers();
  const logs = [], events = [], snapshots = [], timers = [], requests = [];
  const controls = { adminEnabled: enabled, beforeCallback: async () => {}, beforeLoad: async () => {} };
  const botRows = [{ botAppId, ownerOid, displayName: 'Fixture', status: 'active', presenceNotificationsEnabled: enabled }];
  t.mock.method(Date, 'now', () => now);
  t.mock.method(log, 'info', (message, fields) => logs.push({ message, ...fields }));
  t.mock.method(log, 'error', (message, fields) => logs.push({ message, ...fields }));
  t.mock.method(globalThis, 'setInterval', () => { intervalStarts++; return { unref() {} }; });
  t.mock.method(globalThis, 'clearInterval', () => {});
  state.conversationRefs = new Map([[refCacheKey(botAppId, 'a:owner'), {
    channelId: 'msteams', serviceUrl: 'https://smba.trafficmanager.net/amer/',
    agent: { id: `28:${botAppId}` }, user: { id: '29:owner', aadObjectId: ownerOid },
    conversation: { id: 'a:owner', conversationType: 'personal', tenantId, name: 'Personal' },
  }]]);
  const history = { append: async event => events.push({ ...event }), prune: async () => ({ deleted: 0, hasMore: false }) };
  let durable = initialState ? { botAppId, state: enabled ? 'online' : initialState, confirmedAt: 0 } : undefined;
  let revision = 0;
  const backend = {
    describe: () => 'presence-initialization-test',
    loadBots: async () => {
      loads++;
      await controls.beforeLoad();
      return structuredClone(botRows);
    },
    loadPresenceStates: async () => initialState ? [{ botAppId, state: initialState, confirmedAt: 0 }] : [],
    readPresenceState: async () => durable ? { row: { ...durable }, revision: String(revision) } : undefined,
    compareAndSetPresenceState: async (row, expected) => {
      if (expected !== (durable ? String(revision) : null)) return false;
      durable = { ...row }; revision++;
      snapshots.push({ ...row });
      return true;
    },
  };
  const connectorKey = Symbol('connector');
  const adapter = {
    ConnectorClientKey: connectorKey,
    async continueConversation(_botAppId, _reference, callback) {
      await controls.beforeCallback();
      await callback({ turnState: new Map([[connectorKey, { axiosInstance: {
        post: async (_url, body) => {
          requests.push(JSON.parse(body));
          return { status: 200, data: { id: 'presence-message' }, headers: {} };
        },
      } }]]) });
    },
  };
  const result = runInNewContext(`${wiring}
    ({ presence, observe: ${observe}, stop: () => { ${shutdown} }, getHistory: () => presenceHistory });`, {
    backend, state: { startedAt: 0, bots: new Map() }, cfg: { tenantId },
    botEvents: { closeAll() {} },
    teamsLayer: { adapters: new Map([[botAppId, adapter]]) },
    BotsRepo,
    openPresenceHistory: async () => {
      if (failFirst && ++opens === 1) throw new Error('storage temporarily unavailable');
      return pending.promise;
    },
    adminSettings: {
      readPresenceNotificationsEnabled: async () => { gateReads++; return controls.adminEnabled; },
      readPresenceRetention: async () => ({ retentionDays: 7, maxRecordsPerBot: 100 }),
    },
    PresenceNotifications, PresenceConnections, restoreConnectionHistory() {},
    PRESENCE_STARTUP_GRACE_MS, sendPresence, log,
    messageStats: { stop() {} },
    setInterval: () => ({ unref() {} }), clearInterval() {},
    setTimeout: (fn, ms) => { const timer = { fn, ms, unref() {} }; timers.push(timer); return timer; },
    clearTimeout: timer => { timer.cancelled = true; },
  });
  const settle = () => new Promise(resolve => setImmediate(resolve));
  await settle();
  return {
    ...result, logs, events, snapshots, timers, requests, botRows, controls,
    at(value) { now = value; },
    async ready() { pending.resolve(history); await settle(); },
    async tick(value) { now = value; await result.presence.tick(); },
    intervalStarts: () => intervalStarts,
    loads: () => loads,
    gateReads: () => gateReads,
  };
}

test('production presence gates share one cold read across both stages and concurrent notifications until 30 seconds', async t => {
  const h = await harness(t, 'offline', false, true);
  const event = { botAppId, state: 'online', confirmedAt: 0 };
  const send = () => h.presence.options.send(event, () => true);
  assert.equal((await send()).kind, 'sent');
  assert.equal(h.loads(), 1);
  assert.equal(h.gateReads(), 2, 'global gate is still read at both stages');
  h.botRows[0].presenceNotificationsEnabled = false;
  h.at(29_999);
  assert.equal((await send()).kind, 'sent', 'bot preference uses the accepted cached snapshot');
  assert.equal(h.loads(), 1);
  h.at(30_000);
  const blocked = await send();
  assert.equal(blocked.kind, 'skipped');
  assert.equal(blocked.reason, 'bot_disabled');
  assert.equal(h.loads(), 2);
  assert.equal(h.requests.length, 2);

  h.botRows[0].presenceNotificationsEnabled = true;
  h.at(60_000);
  const pendingRead = Promise.withResolvers();
  h.controls.beforeLoad = () => pendingRead.promise;
  const batch = Array.from({ length: 20 }, send);
  assert.equal(h.loads(), 3, 'expired concurrent notifications join one read');
  assert.equal(h.requests.length, 2, 'no send proceeds before the refresh completes');
  pendingRead.resolve();
  assert.ok((await Promise.all(batch)).every(result => result.kind === 'sent'));
  assert.equal(h.loads(), 3);
  assert.equal(h.gateReads(), 45);
});

test('production presence retains live global and generation gates despite a fresh bot cache', async t => {
  const h = await harness(t, 'offline', false, true);
  const event = { botAppId, state: 'online', confirmedAt: 0 };
  h.controls.beforeCallback = () => { h.controls.adminEnabled = false; };
  assert.equal((await h.presence.options.send(event, () => true)).reason, 'admin_disabled');
  assert.equal(h.gateReads(), 2);
  assert.equal(h.loads(), 1);
  assert.equal(h.requests.length, 0);
  h.controls.adminEnabled = true;
  let current = true;
  h.controls.beforeCallback = () => { current = false; };
  assert.equal((await h.presence.options.send(event, () => current)).reason, 'state_changed');
  assert.equal(h.loads(), 1);
  assert.equal(h.requests.length, 0);
});

test('production presence rechecks expired bot ownership and fails closed on an expired read error', async t => {
  const h = await harness(t, 'offline', false, true);
  const event = { botAppId, state: 'online', confirmedAt: 0 };
  h.controls.beforeCallback = () => {
    h.botRows[0].ownerOid = 'new-owner';
    h.at(30_000);
  };
  assert.equal((await h.presence.options.send(event, () => true)).reason, 'owner_changed');
  assert.equal(h.loads(), 2);
  assert.equal(h.requests.length, 0);
  h.at(60_000);
  h.controls.beforeLoad = () => { throw new Error('registry unavailable'); };
  await assert.rejects(h.presence.options.send(event, () => true), /registry unavailable/);
  assert.equal(h.loads(), 3);
  assert.equal(h.requests.length, 0);
});

test('production initialization preserves recent disconnect after delayed baseline beyond startup grace', async t => {
  const h = await harness(t);
  h.at(30_000); h.observe(botAppId, true);
  h.at(329_000); h.observe(botAppId, false);
  h.at(330_000); await h.ready();
  assert.equal(h.intervalStarts(), 1);
  await h.tick(331_000);
  assert.equal(h.events.length, 0, 'two-second disconnect is not sixty seconds');
  await h.tick(388_999);
  assert.equal(h.events.length, 0);
  await h.tick(389_000);
  assert.equal(h.events.length, 1);
  assert.equal(h.snapshots[0].state, 'offline');
  const decision = h.logs.find(row => row.message === '[presence] delivery evaluated');
  assert.equal(decision.targetResult, 'selected');
  assert.equal(decision.targetSource, 'new');
  assert.deepEqual(decision.reasons, ['admin_disabled', 'bot_disabled']);
  await h.tick(450_000);
  assert.equal(h.events.length, 1);
});

test('production retry retains ten-second connection timing and does not backfill earlier transitions', async t => {
  const h = await harness(t, 'offline', true);
  assert.equal(h.intervalStarts(), 0);
  assert.equal(h.timers[0].ms, 30_000);
  h.at(30_000); h.observe(botAppId, true);
  h.at(100_000); h.observe(botAppId, false);
  h.at(329_000); h.observe(botAppId, true);
  h.timers[0].fn();
  h.at(330_000); await h.ready();
  await h.tick(331_000);
  assert.equal(h.events.length, 0);
  await h.tick(338_999);
  assert.equal(h.events.length, 0);
  await h.tick(339_000);
  assert.deepEqual(h.events.map(row => row.state), ['online']);
});

test('production initialization retains tiny-flap failure window in bounded latest per-bot state', async t => {
  const h = await harness(t);
  h.at(30_000); h.observe(botAppId, true);
  h.at(310_000); h.observe(botAppId, false);
  h.at(350_000); h.observe(botAppId, true);
  h.at(355_000); h.observe(botAppId, false);
  h.at(360_000); await h.ready();
  await h.tick(369_999);
  assert.equal(h.events.length, 0);
  await h.tick(370_000);
  assert.equal(h.events.length, 1);
  assert.equal(h.presence.observations.size, 1);
});

test('production shutdown invalidates delayed initialization and later socket callbacks', async t => {
  const h = await harness(t);
  h.at(30_000); h.observe(botAppId, true);
  h.stop();
  h.at(329_000); h.observe(botAppId, false);
  h.at(330_000); await h.ready();
  await h.tick(500_000);
  assert.equal(h.intervalStarts(), 0);
  assert.equal(h.events.length, 0);
  assert.equal(h.getHistory(), undefined);
});
