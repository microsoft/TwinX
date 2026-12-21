// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { once } from 'node:events';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { setImmediate as flush } from 'node:timers/promises';
import { WebSocketServer } from 'ws';
import { SystemWakeDetector } from '../dist/system-wake.js';
import { RelayClient } from '../dist/relay/client.js';
import { agentCapabilities } from '../dist/capabilities.js';
import { openDb, migrate } from '../dist/db.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { SchedulesRepo } from '../dist/schedule/repo.js';
import { ScheduleScanner } from '../dist/schedule/scanner.js';

// ---------------------------------------------------------------------------
// 1. SystemWakeDetector
// ---------------------------------------------------------------------------

test('SystemWakeDetector ignores normal ticks and backward clock steps, fires once per wake jump', (t) => {
  t.mock.timers.enable({ apis: ['setInterval'], now: 1_700_000_000_000 });
  let wall = 1_700_000_000_000;
  let mono = 1_000;
  const events = [];
  const detector = new SystemWakeDetector({
    checkIntervalMs: 10_000,
    jumpThresholdMs: 60_000,
    now: () => wall,
    monotonicNow: () => mono,
    onWake: (ev) => events.push(ev),
  });
  t.after(() => detector.stop());

  // Listener isolation check: a throwing subscriber must not block others.
  detector.subscribe(() => { throw new Error('boom'); });
  const secondary = [];
  detector.subscribe((ev) => secondary.push(ev));

  detector.start();

  // Normal 10s ticks do not fire.
  wall += 10_000; mono += 10_000;
  t.mock.timers.tick(10_000);
  assert.equal(events.length, 0);

  // Backward NTP clock adjustment does not fire.
  wall -= 300_000; mono += 10_000;
  t.mock.timers.tick(10_000);
  assert.equal(events.length, 0);

  // Multi-hour Windows DevBox hibernation jump (3h 37m): checkNow() called
  // first (e.g. from ScheduleScanner.tick) fires once and prevents duplicate
  // firing when the detector's own interval runs immediately after.
  const sleepMs = (3 * 60 + 37) * 60_000;
  wall += sleepMs; mono += 10_000; // e.g. paused QPC / CLOCK_MONOTONIC
  const first = detector.checkNow();
  assert.ok(first);
  assert.equal(first.wallElapsedMs, sleepMs);
  assert.equal(first.jumpMs, sleepMs);
  assert.equal(events.length, 1);
  assert.equal(secondary.length, 1);

  t.mock.timers.tick(10_000);
  assert.equal(events.length, 1, 'subsequent interval must not double-fire for the same wake');

  // Monotonic jump alone (e.g. wall clock stepped back during sleep) still fires.
  mono += 90_000;
  assert.ok(detector.checkNow());
  assert.equal(events.length, 2);

  // After stop(), checkNow() is a no-op.
  detector.stop();
  wall += sleepMs; mono += sleepMs;
  assert.equal(detector.checkNow(), null);
  assert.equal(events.length, 2);
});

// ---------------------------------------------------------------------------
// 2. RelayClient wake recovery
// ---------------------------------------------------------------------------

async function relayFixture(t, { initialExpiresAt } = {}) {
  const startNow = Date.parse('2026-12-19T22:00:00.000Z');
  t.mock.timers.enable({ apis: ['setTimeout', 'setInterval', 'Date'], now: startNow });
  t.mock.method(Math, 'random', () => 0);
  let invalidated = 0;
  let ensureCalls = 0;
  const pkce = {
    invalidateRejectedToken() { invalidated++; },
    async ensureToken() {
      ensureCalls++;
      return {
        accessToken: `token-${ensureCalls}`,
        ...(initialExpiresAt !== undefined ? { expiresAt: initialExpiresAt } : {}),
      };
    },
  };
  const client = new RelayClient({
    relayUrl: 'http://127.0.0.1:1',
    botAppId: 'wake-fixture-bot',
    pkce,
    onSocketReady: (socket) => socket.disconnect(),
  });
  client.machineName = Promise.resolve('devbox-win');
  t.after(() => client.shutdown());
  await client.connect();
  const socket = client.socket;
  const connect = t.mock.method(socket, 'connect', () => socket);
  return {
    client,
    socket,
    pkce,
    connect,
    startNow,
    getInvalidated: () => invalidated,
    getEnsureCalls: () => ensureCalls,
  };
}

test('RelayClient wake while disconnected with expired token resets backoff, refreshes auth immediately, and reconnects', async (t) => {
  const startNow = Date.parse('2026-12-19T22:00:00.000Z');
  const f = await relayFixture(t, { initialExpiresAt: startNow + 60 * 60_000 });
  const { client, socket, pkce, connect } = f;

  // Simulate escalated auth backoff + active Socket.IO _reconnecting state.
  let refreshAttempt = 0;
  pkce.ensureToken = async () => {
    refreshAttempt++;
    if (refreshAttempt <= 3) throw new Error('offline');
    return { accessToken: 'fresh-post-wake', expiresAt: Date.now() + 60 * 60_000 };
  };
  socket.emitReserved('connect_error', new Error('INVALID_TOKEN'));
  t.mock.timers.tick(2000); await flush(); // fail #1 -> schedules 4000ms
  t.mock.timers.tick(4000); await flush(); // fail #2 -> schedules 8000ms
  t.mock.timers.tick(8000); await flush(); // fail #3 -> schedules 16000ms
  assert.equal(refreshAttempt, 3);
  assert.equal(connect.mock.callCount(), 0);

  // Advance clock by 3.5 hours (well past initial 1h token expiry) and simulate wake.
  socket.io._reconnecting = true;
  const invalidatedBefore = f.getInvalidated();
  t.mock.timers.setTime(Date.now() + 3.5 * 60 * 60_000);
  client.handleSystemWake(3.5 * 60 * 60_000);
  await flush();

  assert.equal(socket.io._reconnecting, false, 'Socket.IO reconnecting backoff state must be reset');
  assert.equal(f.getInvalidated(), invalidatedBefore + 1, 'expired token should be invalidated before refresh');
  assert.equal(refreshAttempt, 4, 'refresh runs immediately on wake without waiting for 16s backoff');
  assert.equal(connect.mock.callCount(), 1, 'socket.connect() runs immediately after refresh');
  assert.equal(socket.auth.token, 'fresh-post-wake');
  assert.equal(socket.auth.machineName, 'devbox-win');
  assert.deepEqual(socket.auth.caps, agentCapabilities());

  // Verify authRetryDelayMs was reset back to 2000ms (not 30000ms) on a subsequent error.
  socket.emitReserved('connect_error', new Error('INVALID_TOKEN'));
  t.mock.timers.tick(1999); await flush();
  assert.equal(refreshAttempt, 4);
  t.mock.timers.tick(1); await flush();
  assert.equal(refreshAttempt, 5, 'auth retry backoff reset to 2000ms');
});

test('RelayClient wake while disconnected with a fresh token resets backoff and reconnects without redundant refresh', async (t) => {
  const startNow = Date.parse('2026-12-19T22:00:00.000Z');
  const f = await relayFixture(t, { initialExpiresAt: startNow + 8 * 60 * 60_000 });
  const { client, socket, connect } = f;

  const callsBefore = f.getEnsureCalls();
  const invalidatedBefore = f.getInvalidated();
  socket.io._reconnecting = true;

  // 1 hour elapsed; 7 hours still left on token -> no token refresh needed.
  t.mock.timers.setTime(startNow + 60 * 60_000);
  client.handleSystemWake(60 * 60_000);
  await flush();

  assert.equal(socket.io._reconnecting, false);
  assert.equal(f.getEnsureCalls(), callsBefore);
  assert.equal(f.getInvalidated(), invalidatedBefore);
  assert.equal(connect.mock.callCount(), 1);
});

test('RelayClient wake while half-open connected probes liveness without disconnecting and recovers fast on subsequent transport close', async (t) => {
  const startNow = Date.parse('2026-12-19T22:00:00.000Z');
  const f = await relayFixture(t, { initialExpiresAt: startNow + 60 * 60_000 });
  const { client, socket, pkce, connect } = f;

  let refreshed = 0;
  pkce.ensureToken = async () => {
    refreshed++;
    return { accessToken: 'post-half-open-token', expiresAt: Date.now() + 60 * 60_000 };
  };

  socket.emitReserved('connect');
  assert.equal(client.isConnected(), true);

  // Wake 3 hours later while socket still thinks it is connected.
  t.mock.timers.setTime(startNow + 3 * 60 * 60_000);
  client.handleSystemWake(3 * 60 * 60_000);
  await flush();
  assert.equal(client.isConnected(), true, 'must not tear down a potentially healthy connection');
  assert.equal(refreshed, 0);
  assert.equal(connect.mock.callCount(), 0);

  // 2 seconds later Engine.IO notices the half-open socket died.
  t.mock.timers.tick(2000);
  socket.emitReserved('disconnect', 'ping timeout');
  await flush();
  assert.equal(refreshed, 1, 'post-wake disconnect immediately refreshes expired token');
  assert.equal(connect.mock.callCount(), 1);
  assert.equal(socket.auth.token, 'post-half-open-token');
});

test('RelayClient wake still respects the 72-hour retry deadline and io server disconnect shutdown', async (t) => {
  const startNow = Date.parse('2026-12-19T22:00:00.000Z');
  const f = await relayFixture(t, { initialExpiresAt: startNow + 60 * 60_000 });
  const { client, connect } = f;
  const callsBefore = f.getEnsureCalls();

  t.mock.timers.setTime(startNow + 72 * 60 * 60_000);
  client.handleSystemWake(72 * 60 * 60_000);
  await flush();
  assert.equal(client.socket, null, 'expired 72h retry window stops automatic recovery');
  assert.equal(f.getEnsureCalls(), callsBefore);
  assert.equal(connect.mock.callCount(), 0);
});

test('real loopback WebSocket: wake proactively refreshes expired token and reconnects without hitting INVALID_TOKEN', { timeout: 25_000 }, async (t) => {
  const server = new WebSocketServer({ host: '127.0.0.1', port: 0 });
  await once(server, 'listening');

  let peer = null;
  let acceptInitial = true;
  const seenTokens = [];
  let invalidTokenRejects = 0;

  server.on('connection', (ws) => {
    peer = ws;
    ws.send('0' + JSON.stringify({ sid: 'wake-sid', upgrades: [], pingInterval: 60_000, pingTimeout: 60_000 }));
    ws.on('message', (data) => {
      const msg = data.toString();
      if (!msg.startsWith('40/twin,')) return;
      const auth = JSON.parse(msg.slice('40/twin,'.length));
      seenTokens.push(auth.token);
      if (!acceptInitial && auth.token === 'initial-token') {
        invalidTokenRejects++;
        ws.send('44/twin,{"message":"INVALID_TOKEN"}');
      } else {
        ws.send('40/twin,{"sid":"wake-socket"}');
      }
    });
  });

  let virtualNow = Date.parse('2026-12-19T22:00:00.000Z');
  let tokenCall = 0;
  const client = new RelayClient({
    relayUrl: `http://127.0.0.1:${server.address().port}`,
    botAppId: 'wake-ws-bot',
    now: () => virtualNow,
    pkce: {
      invalidateRejectedToken() {},
      async ensureToken() {
        tokenCall++;
        return {
          accessToken: tokenCall === 1 ? 'initial-token' : 'post-wake-fresh-token',
          expiresAt: virtualNow + 60 * 60_000,
        };
      },
    },
  });
  client.machineName = Promise.resolve('devbox-loopback');
  t.after(async () => {
    const closes = [...server.clients].map((ws) => once(ws, 'close'));
    client.shutdown();
    await Promise.race([Promise.all(closes), new Promise((resolve) => setTimeout(resolve, 1000).unref())]);
    for (const ws of server.clients) ws.terminate();
    await new Promise((resolve) => server.close(() => resolve()));
  });

  const firstConnect = once(client, 'connected');
  await client.connect();
  await firstConnect;
  assert.deepEqual(seenTokens, ['initial-token']);

  // Simulate pre-sleep disconnect + 3.5h hibernation where initial token expired.
  acceptInitial = false;
  const disconnected = once(client, 'disconnected');
  peer.terminate();
  await disconnected;

  virtualNow += 3.5 * 60 * 60_000;
  const reconnected = once(client, 'connected');
  client.handleSystemWake(3.5 * 60 * 60_000);
  await reconnected;

  assert.equal(invalidTokenRejects, 0, 'proactive refresh avoids INVALID_TOKEN kick on reconnect');
  assert.equal(seenTokens.at(-1), 'post-wake-fresh-token');
  assert.equal(client.isConnected(), true);
});

test('real loopback WebSocket: post-wake half-open disconnect with fresh token does not deadlock Socket.IO auto-reconnect', { timeout: 25_000 }, async (t) => {
  let failNextUpgrade = false;
  const server = new WebSocketServer({
    host: '127.0.0.1',
    port: 0,
    verifyClient: (_info, cb) => {
      if (failNextUpgrade) {
        failNextUpgrade = false;
        cb(false, 503, 'Service Unavailable');
        return;
      }
      cb(true);
    },
  });
  await once(server, 'listening');

  let peer = null;
  let connectionCount = 0;
  const seenTokens = [];

  server.on('connection', (ws) => {
    connectionCount++;
    peer = ws;
    ws.send('0' + JSON.stringify({ sid: `fresh-sid-${connectionCount}`, upgrades: [], pingInterval: 60_000, pingTimeout: 60_000 }));
    ws.on('message', (data) => {
      const msg = data.toString();
      if (!msg.startsWith('40/twin,')) return;
      const auth = JSON.parse(msg.slice('40/twin,'.length));
      seenTokens.push(auth.token);
      ws.send('40/twin,{"sid":"fresh-socket"}');
    });
  });

  let virtualNow = Date.parse('2026-12-19T22:00:00.000Z');
  let tokenCalls = 0;
  const client = new RelayClient({
    relayUrl: `http://127.0.0.1:${server.address().port}`,
    botAppId: 'wake-fresh-ws-bot',
    now: () => virtualNow,
    pkce: {
      invalidateRejectedToken() {},
      async ensureToken() {
        tokenCalls++;
        return {
          accessToken: 'still-fresh-token',
          expiresAt: virtualNow + 60 * 60_000,
        };
      },
    },
  });
  client.machineName = Promise.resolve('devbox-loopback');
  t.after(async () => {
    const closes = [...server.clients].map((ws) => once(ws, 'close'));
    client.shutdown();
    await Promise.race([Promise.all(closes), new Promise((resolve) => setTimeout(resolve, 1000).unref())]);
    for (const ws of server.clients) ws.terminate();
    await new Promise((resolve) => server.close(() => resolve()));
  });

  const firstConnect = once(client, 'connected');
  await client.connect();
  await firstConnect;
  assert.equal(tokenCalls, 1);

  // Wake 10 minutes later (token still has 50m remaining -> needsTokenRefresh === false),
  // then simulate half-open socket dropping within the 30s post-wake window while the
  // immediate post-wake reconnect fails once before the network is ready.
  virtualNow += 10 * 60_000;
  client.handleSystemWake(10 * 60_000);
  failNextUpgrade = true;
  const recovered = once(client, 'connected');
  peer.terminate();
  await recovered;

  assert.equal(client.isConnected(), true);
  assert.equal(tokenCalls, 1, 'fresh token must not trigger redundant token refresh');
  assert.equal(client.socket.io._reconnecting, false, 'Manager._reconnecting must not be stuck true after post-wake recovery');

  // Verify a subsequent ordinary disconnect (no wake) still auto-reconnects cleanly.
  const secondRecovery = once(client, 'connected');
  peer.terminate();
  await secondRecovery;

  assert.equal(client.isConnected(), true);
  assert.equal(client.socket.io._reconnecting, false);
  assert.deepEqual(seenTokens, ['still-fresh-token', 'still-fresh-token', 'still-fresh-token']);
});

// ---------------------------------------------------------------------------
// 3. ScheduleScanner wake + Relay-disconnect gating
// ---------------------------------------------------------------------------

function scannerFixture(t, {
  startAt = Date.parse('2026-12-20T01:41:08.000Z'),
  relayConnected = false,
  postWakeDeferMs = 15_000,
  postReconnectSettleMs = 5_000,
  onBeforeTick,
} = {}) {
  t.mock.timers.enable({ apis: ['setTimeout', 'setInterval', 'Date'], now: startAt });
  const dir = mkdtempSync(join(tmpdir(), 'twin-wake-schedule-'));
  const db = openDb(join(dir, 'twin.db'));
  migrate(db);
  const schedules = new SchedulesRepo(db);
  const conversations = new ConversationsRepo(db);
  conversations.upsertOnActivity({
    id: 'conv-wake',
    kind: 'groupChat',
    serviceUrl: 'https://example.test/',
  });

  let connected = relayConnected;
  const dispatched = [];
  const scanner = new ScheduleScanner({
    schedules,
    conversations,
    orchestrator: {
      handle: async (event) => { dispatched.push(event); },
    },
    isRelayConnected: () => connected,
    onBeforeTick,
    postWakeDeferMs,
    postReconnectSettleMs,
    log: () => {},
  });

  t.after(() => {
    scanner.stop();
    db.close();
    rmSync(dir, { recursive: true, force: true });
  });

  const insertOverdue = (name, minutesAgo = 60) => schedules.insert({
    conversationId: 'conv-wake',
    displayName: name,
    cron: '0 8 * * *',
    prompt: `run ${name}`,
    enabled: true,
    nextFireAt: Date.now() - minutesAgo * 60_000,
  });

  return {
    schedules,
    scanner,
    dispatched,
    insertOverdue,
    setConnected: (value) => { connected = value; },
  };
}

test('ScheduleScanner defers overdue cron burst on wake even when scanner tick beats wake timer, and fires only after Relay reconnects and settles', async (t) => {
  const preSleep = Date.parse('2026-12-19T22:03:00.000Z');
  let mono = 1_000;
  const wakeEvents = [];

  // Start before hibernation, with Relay connected.
  const f = scannerFixture(t, {
    startAt: preSleep,
    relayConnected: true,
    postWakeDeferMs: 15_000,
    postReconnectSettleMs: 5_000,
    onBeforeTick: () => detector.checkNow(),
  });
  const detector = new SystemWakeDetector({
    checkIntervalMs: 10_000,
    jumpThresholdMs: 60_000,
    now: () => Date.now(),
    monotonicNow: () => mono,
    onWake: (ev) => {
      wakeEvents.push(ev);
      f.scanner.onSystemWake(ev.jumpMs);
    },
  });
  t.after(() => detector.stop());

  // Seed 4 schedules due during the 3h 38m hibernation window.
  const rows = [1, 2, 3, 4].map((i) => f.schedules.insert({
    conversationId: 'conv-wake',
    displayName: `morning-${i}`,
    cron: '0 8 * * *',
    prompt: `morning ${i}`,
    enabled: true,
    nextFireAt: preSleep + (60 + i) * 60_000,
  }));

  detector.start();
  f.scanner.start();
  const initialActivityAt = f.scanner.lastUpdateActivityAt;

  // Simulate hibernation -> wake at 01:41:08Z with Relay disconnected.
  const wakeAt = Date.parse('2026-12-20T01:41:08.000Z');
  f.setConnected(false);
  t.mock.timers.setTime(wakeAt);
  mono += 10_000;

  // Scanner tick fires FIRST (before detector's 10s interval). onBeforeTick
  // must detect wake and defer all 4 overdue rows without advancing nextFireAt.
  await f.scanner.tick();
  assert.equal(wakeEvents.length, 1);
  assert.equal(f.dispatched.length, 0);
  assert.equal(f.scanner.lastUpdateActivityAt, initialActivityAt, 'deferred tick must not bump update activity');
  for (const r of rows) {
    assert.equal(f.schedules.get(r.id).nextFireAt, r.nextFireAt, 'deferred row preserves nextFireAt');
  }

  // Relay reconnects 4s after wake -> still waits until post-wake 15s window completes.
  t.mock.timers.tick(4_000);
  f.setConnected(true);
  f.scanner.onRelayConnected();
  await flush();
  assert.equal(f.dispatched.length, 0, 'still settling after wake');

  // 10.9s later (14.9s post-wake): still deferred.
  t.mock.timers.tick(10_999);
  await flush();
  assert.equal(f.dispatched.length, 0);

  // At 15s post-wake: resume timer fires and dispatches all 4 overdue rows once.
  t.mock.timers.tick(1);
  await flush();
  assert.equal(f.dispatched.length, 4);
  assert.deepEqual(
    f.dispatched.map((e) => e.scheduleId).sort(),
    rows.map((r) => r.id).sort(),
  );
  for (const r of rows) {
    assert.ok(f.schedules.get(r.id).nextFireAt > Date.now());
  }
});

test('ScheduleScanner post-wake deferral protects against half-open socket appearing connected and honors post-reconnect settle when Relay reconnects late', async (t) => {
  const f = scannerFixture(t, {
    relayConnected: true, // appears connected on half-open socket at wake
    postWakeDeferMs: 15_000,
    postReconnectSettleMs: 5_000,
  });
  const row = f.insertOverdue('half-open-job');
  f.scanner.start();
  // Re-seed overdue after bootstrapNextFire (which skips pre-startup overdue).
  f.schedules.update(row.id, { nextFireAt: Date.now() - 60_000 });

  f.scanner.onSystemWake(3 * 60 * 60_000);

  // Even though Relay momentarily reports connected, post-wake window defers tick.
  t.mock.timers.tick(3_000);
  await f.scanner.tick();
  assert.equal(f.dispatched.length, 0);

  // Half-open socket drops at +5s, stays down past the 15s wake window.
  t.mock.timers.tick(2_000);
  f.setConnected(false);
  t.mock.timers.tick(20_000); // +25s post-wake
  await flush();
  assert.equal(f.dispatched.length, 0, 'stays deferred while Relay is disconnected');

  // Relay finally reconnects at +25s -> enforces 5s post-reconnect settle window.
  f.setConnected(true);
  f.scanner.onRelayConnected();
  t.mock.timers.tick(4_999);
  await flush();
  assert.equal(f.dispatched.length, 0);

  t.mock.timers.tick(1);
  await flush();
  assert.equal(f.dispatched.length, 1);
  assert.equal(f.dispatched[0].scheduleId, row.id);
});

test('ScheduleScanner stops mid-burst if Relay disconnects and manual fireNow bypasses deferral', async (t) => {
  const f = scannerFixture(t, { relayConnected: true });
  const r1 = f.insertOverdue('job-1');
  const r2 = f.insertOverdue('job-2');
  const r3 = f.insertOverdue('job-3');

  // Replace orchestrator handle so Relay drops after job-1 is dispatched.
  let count = 0;
  f.scanner.opts.orchestrator = {
    handle: async (event) => {
      f.dispatched.push(event);
      count++;
      if (count === 1) f.setConnected(false);
    },
  };

  await f.scanner.tick();
  assert.equal(f.dispatched.length, 1, 'remaining rows pause once Relay disconnects mid-burst');
  assert.equal(f.dispatched[0].scheduleId, r1.id);
  assert.equal(f.schedules.get(r2.id).nextFireAt, r2.nextFireAt);
  assert.equal(f.schedules.get(r3.id).nextFireAt, r3.nextFireAt);

  // Manual fireNow still executes even while Relay is disconnected / wake-deferred.
  f.scanner.onSystemWake(3 * 60 * 60_000);
  const manual = await f.scanner.fireNow(r2.id);
  assert.equal(manual.status, 'fired');
  assert.equal(f.dispatched.length, 2);
  assert.equal(f.dispatched[1].scheduleId, r2.id);
});

test('ScheduleScanner clamps wake deferral on backward wall-clock step and clears stale post-wake state when idle', async (t) => {
  const startAt = Date.parse('2026-12-20T01:41:08.000Z');
  const f = scannerFixture(t, {
    startAt,
    relayConnected: true,
    postWakeDeferMs: 15_000,
    postReconnectSettleMs: 5_000,
  });
  f.scanner.start();

  // Wake sets wakeDeferUntil = startAt + 15s, then wall clock steps back 2 hours.
  f.scanner.onSystemWake(3 * 60 * 60_000);
  const steppedBack = startAt - 2 * 60 * 60_000;
  t.mock.timers.setTime(steppedBack);
  const row = f.schedules.insert({
    conversationId: 'conv-wake',
    displayName: 'ntp-step-job',
    cron: '0 8 * * *',
    prompt: 'after step back',
    enabled: true,
    nextFireAt: steppedBack - 60_000,
  });

  // First tick clamps wakeDeferUntil to steppedBack + 15s (not +2h) and reschedules.
  await f.scanner.tick();
  assert.equal(f.dispatched.length, 0);

  t.mock.timers.tick(15_000);
  await flush();
  assert.equal(f.dispatched.length, 1);
  assert.equal(f.dispatched[0].scheduleId, row.id);
});

test('ScheduleScanner pauses remaining due rows when wake happens while awaiting row 1 (direct onSystemWake and onBeforeTick)', async (t) => {
  for (const mode of ['direct-onSystemWake', 'via-onBeforeTick']) {
    await t.test(mode, async (t) => {
      const startAt = Date.parse('2026-12-20T01:00:00.000Z');
      let mono = 1_000;
      let detector;
      const f = scannerFixture(t, {
        startAt,
        relayConnected: true,
        postWakeDeferMs: 15_000,
        postReconnectSettleMs: 5_000,
        ...(mode === 'via-onBeforeTick' ? { onBeforeTick: () => detector.checkNow() } : {}),
      });
      if (mode === 'via-onBeforeTick') {
        detector = new SystemWakeDetector({
          checkIntervalMs: 10_000,
          jumpThresholdMs: 60_000,
          now: () => Date.now(),
          monotonicNow: () => mono,
          onWake: (ev) => f.scanner.onSystemWake(ev.jumpMs),
        });
        t.after(() => detector.stop());
        detector.start();
      }
      f.scanner.start();

      const r1 = f.insertOverdue('row-1', 10);
      const r2 = f.insertOverdue('row-2', 5);
      const r2OriginalNextFireAt = r2.nextFireAt;

      let fired = 0;
      f.scanner.opts.orchestrator = {
        handle: async (event) => {
          f.dispatched.push(event);
          fired++;
          if (fired === 1) {
            // Simulate a 1h hibernation/wake while awaiting row 1; Relay still appears connected.
            t.mock.timers.setTime(Date.now() + 60 * 60_000);
            if (mode === 'direct-onSystemWake') {
              f.scanner.onSystemWake(60 * 60_000);
            }
          }
        },
      };

      await f.scanner.tick();
      assert.equal(f.dispatched.length, 1, 'row 2 must not enter fireSchedule at wake+0');
      assert.equal(f.dispatched[0].scheduleId, r1.id);
      assert.equal(f.schedules.get(r2.id).nextFireAt, r2OriginalNextFireAt, 'row 2 keeps its overdue nextFireAt');

      // Still deferred at wake + 14.999s.
      t.mock.timers.tick(14_999);
      await flush();
      assert.equal(f.dispatched.length, 1);
      assert.equal(f.schedules.get(r2.id).nextFireAt, r2OriginalNextFireAt);

      // Eligible at wake + 15s -> row 2 fires and advances.
      t.mock.timers.tick(1);
      await flush();
      assert.equal(f.dispatched.length, 2);
      assert.equal(f.dispatched[1].scheduleId, r2.id);
      assert.ok(f.schedules.get(r2.id).nextFireAt > Date.now());
    });
  }
});

test('ScheduleScanner restarts the 5s settle window on every post-wake reconnect flap until stable', async (t) => {
  for (const tickWhileDown of [true, false]) {
    await t.test(`tickWhileDown=${tickWhileDown}`, async (t) => {
      const wakeAt = Date.parse('2026-12-20T01:41:08.000Z');
      const f = scannerFixture(t, {
        startAt: wakeAt,
        relayConnected: false,
        postWakeDeferMs: 15_000,
        postReconnectSettleMs: 5_000,
      });
      f.scanner.start();
      const r1 = f.insertOverdue('flap-1', 60);
      const r2 = f.insertOverdue('flap-2', 30);

      // T+0: wake while disconnected.
      f.scanner.onSystemWake(3 * 60 * 60_000);

      // T+20s: first reconnect -> settle deadline becomes T+25s.
      t.mock.timers.tick(20_000);
      f.setConnected(true);
      f.scanner.onRelayConnected();
      await flush();
      assert.equal(f.dispatched.length, 0);

      // T+22s: Relay drops again during settle.
      t.mock.timers.tick(2_000);
      f.setConnected(false);
      if (tickWhileDown) await f.scanner.tick();
      assert.equal(f.dispatched.length, 0);

      // T+24.9s: Relay reconnects -> must restart full 5s settle until T+29.9s.
      t.mock.timers.tick(2_900);
      f.setConnected(true);
      f.scanner.onRelayConnected();
      await flush();

      // T+25.0s: old deadline must NOT admit rows (only 100ms after reconnect).
      t.mock.timers.tick(100);
      await flush();
      assert.equal(f.dispatched.length, 0);

      // T+29.899s: still 1ms shy of 5s after last reconnect.
      t.mock.timers.tick(4_899);
      await flush();
      assert.equal(f.dispatched.length, 0);

      // T+29.9s: full 5s stable since last reconnect -> both overdue rows fire.
      t.mock.timers.tick(1);
      await flush();
      assert.equal(f.dispatched.length, 2);
      assert.deepEqual(
        f.dispatched.map((e) => e.scheduleId).sort(),
        [r1.id, r2.id].sort(),
      );

      // Once settled, a later ordinary disconnect/reconnect resumes promptly without
      // re-applying the 5s post-wake settle window.
      const r3 = f.insertOverdue('post-stable', 1);
      f.setConnected(false);
      await f.scanner.tick();
      assert.equal(f.dispatched.length, 2);
      f.setConnected(true);
      f.scanner.onRelayConnected();
      t.mock.timers.tick(0);
      await flush();
      assert.equal(f.dispatched.length, 3);
      assert.equal(f.dispatched[2].scheduleId, r3.id);
    });
  }
});

test('RelayClient io server disconnect right after wake still shuts down cleanly', async (t) => {
  const startNow = Date.parse('2026-12-19T22:00:00.000Z');
  const f = await relayFixture(t, { initialExpiresAt: startNow + 60 * 60_000 });
  const { client, socket, connect } = f;
  const callsBefore = f.getEnsureCalls();

  socket.emitReserved('connect');
  t.mock.timers.setTime(startNow + 3 * 60 * 60_000);
  client.handleSystemWake(3 * 60 * 60_000);
  socket.emitReserved('disconnect', 'io server disconnect');
  await flush();

  assert.equal(client.socket, null);
  assert.equal(f.getEnsureCalls(), callsBefore);
  assert.equal(connect.mock.callCount(), 0);
});
