// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { EventEmitter } from 'node:events';
import http from 'node:http';
import test from 'node:test';
import {
  BOT_STATE_MAX_BYTES,
  BOT_STATE_MAX_TOPICS_PER_BOT,
  BOT_STATE_RATE_MAX_UPDATES,
  BotEventBus,
  MAX_SSE_SUBSCRIBERS_PER_OWNER,
  SSE_MAX_QUEUED_BYTES,
  parseTopicFilterQuery,
  sanitizeBotStateData,
} from '../dist/relay/bot-events.js';

function createMockSseResponse() {
  const ee = new EventEmitter();
  const chunks = [];
  const headers = new Map();
  let ended = false;
  const res = {
    get writableEnded() { return ended; },
    destroyed: false,
    headers,
    chunks,
    setHeader(name, value) { headers.set(name.toLowerCase(), value); },
    flushHeaders() {},
    write(chunk) {
      if (ended) throw new Error('write after end');
      chunks.push(String(chunk));
      return true;
    },
    end() {
      if (ended) return;
      ended = true;
      ee.emit('close');
    },
    once(event, listener) {
      ee.once(event, listener);
      return res;
    },
    emitClose() {
      ended = true;
      ee.emit('close');
    },
  };
  return res;
}

function emptyPresence(online = true) {
  return {
    online,
    connectedSince: online ? 1_700_000_000_000 : null,
    agentVersion: '0.8.52',
    machineName: 'HOST-01',
    devBoxUniqueId: null,
    devTunnel: { status: 'unavailable', url: null, tunnelId: null },
  };
}

test('BotEventBus isolates events strictly by ownerOid and delivers initial snapshot + live state frames', () => {
  let clock = 1_700_000_000_000;
  const bus = new BotEventBus({ now: () => clock, keepaliveMs: 60_000 });
  try {
    const ownerA = createMockSseResponse();
    const ownerB = createMockSseResponse();

    bus.setBotTopic('bot-a', 'owner-a', 'activity', { activeTurns: 1, activeThreads: [] });

    bus.subscribe('owner-a', ownerA, {
      ts: clock,
      bots: [{
        botAppId: 'bot-a',
        displayName: 'Alpha',
        portalUrl: 'https://relay.example/portal/bots/bot-a',
        presence: emptyPresence(true),
        topics: bus.getBotTopics('bot-a'),
      }],
    });
    bus.subscribe('owner-b', ownerB, { ts: clock, bots: [] });

    assert.equal(ownerA.headers.get('content-type'), 'text/event-stream; charset=utf-8');
    assert.equal(ownerA.chunks.length, 1);
    assert.match(ownerA.chunks[0], /^event: snapshot\ndata: /);
    assert.ok(ownerA.chunks[0].includes('"activeTurns":1'));

    clock += 500;
    assert.equal(bus.setBotTopic('bot-a', 'owner-a', 'activity', { activeTurns: 2, activeThreads: [] }), true);
    assert.equal(ownerA.chunks.length, 2);
    assert.match(ownerA.chunks[1], /^event: state\ndata: /);
    assert.ok(ownerA.chunks[1].includes('"topic":"activity"'));
    assert.ok(ownerA.chunks[1].includes('"activeTurns":2'));
    // Owner B must never receive Owner A's frames.
    assert.equal(ownerB.chunks.length, 1);

    // Disconnect presence clears ephemeral topics automatically.
    bus.publishPresence('bot-a', 'owner-a', emptyPresence(false));
    assert.deepEqual(bus.getBotTopics('bot-a'), {});
    assert.equal(ownerA.chunks.length, 3);
    assert.ok(ownerA.chunks[2].includes('"topic":"presence"'));
    assert.ok(ownerA.chunks[2].includes('"online":false'));
  } finally {
    bus.closeAll();
  }
});

test('BotEventBus enforces reserved topics, payload cap, prototype safety, and topic count cap', () => {
  const bus = new BotEventBus({ keepaliveMs: 60_000 });
  try {
    // Reserved topic 'presence' cannot be written via botState.
    assert.equal(bus.setBotTopic('bot-1', 'owner-1', 'presence', { online: true }), false);
    assert.equal(bus.setBotTopic('bot-1', 'owner-1', '../bad', { ok: true }), false);

    // Prototype pollution keys are stripped safely.
    const dirty = JSON.parse('{"ok":true,"__proto__":{"polluted":1},"nested":{"constructor":"bad","safe":2}}');
    const clean = sanitizeBotStateData(dirty);
    assert.deepEqual(clean, { ok: true, nested: { safe: 2 } });

    // 40 KiB payload fits inside 100 KiB cap; > 100 KiB rejected.
    assert.equal(BOT_STATE_MAX_BYTES, 100 * 1024);
    assert.equal(bus.setBotTopic('bot-1', 'owner-1', 'activity', { blob: 'x'.repeat(40 * 1024) }), true);
    assert.equal(bus.setBotTopic('bot-1', 'owner-1', 'activity', null), true);
    const huge = { blob: 'x'.repeat(BOT_STATE_MAX_BYTES + 128) };
    assert.equal(bus.setBotTopic('bot-1', 'owner-1', 'activity', huge), false);

    // Max topics per bot enforced; null clears a topic and frees a slot.
    for (let i = 0; i < BOT_STATE_MAX_TOPICS_PER_BOT; i++) {
      assert.equal(bus.setBotTopic('bot-1', 'owner-1', `topic-${i}`, { i }), true);
    }
    assert.equal(bus.setBotTopic('bot-1', 'owner-1', 'topic-overflow', { extra: true }), false);
    assert.equal(bus.setBotTopic('bot-1', 'owner-1', 'topic-0', null), true);
    assert.equal(bus.setBotTopic('bot-1', 'owner-1', 'topic-overflow', { extra: true }), true);
  } finally {
    bus.closeAll();
  }
});

test('BotEventBus filters topics per subscriber and evicts oldest subscriber beyond per-owner cap', () => {
  const bus = new BotEventBus({ keepaliveMs: 60_000 });
  try {
    const filter = parseTopicFilterQuery('activity');
    assert.ok(filter?.has('activity'));
    const subFiltered = createMockSseResponse();
    bus.subscribe('owner-1', subFiltered, { ts: 1, bots: [] }, { topics: filter });

    bus.publishPresence('bot-1', 'owner-1', emptyPresence(true));
    assert.equal(subFiltered.chunks.length, 1); // presence filtered out
    bus.setBotTopic('bot-1', 'owner-1', 'activity', { activeTurns: 1 });
    assert.equal(subFiltered.chunks.length, 2); // activity delivered

    // Open MAX_SSE_SUBSCRIBERS_PER_OWNER more streams — oldest (subFiltered) must be evicted.
    const extras = [];
    for (let i = 0; i < MAX_SSE_SUBSCRIBERS_PER_OWNER; i++) {
      const r = createMockSseResponse();
      extras.push(r);
      bus.subscribe('owner-1', r, { ts: 1, bots: [] });
    }
    assert.equal(subFiltered.writableEnded, true);
    assert.equal(bus.subscriberCount('owner-1'), MAX_SSE_SUBSCRIBERS_PER_OWNER);
  } finally {
    bus.closeAll();
  }
});

test('BotEventBus closes stalled SSE subscribers on drain timeout or backlog overflow while delivering >512 KiB initial snapshot to healthy reader', async () => {
  // 1. Stalled consumer closes on backlog overflow (> SSE_MAX_QUEUED_BYTES while draining) and on drain timeout.
  const stalledBus = new BotEventBus({ keepaliveMs: 60_000, drainTimeoutMs: 40 });
  try {
    const ee = new EventEmitter();
    let ended = false;
    const stalledRes = {
      get writableEnded() { return ended; },
      destroyed: false,
      writableLength: 0,
      setHeader() {},
      flushHeaders() {},
      write() { return false; },
      end() {
        if (ended) return;
        ended = true;
        ee.emit('close');
      },
      once(event, listener) { ee.once(event, listener); return stalledRes; },
    };

    stalledBus.subscribe('owner-bp', stalledRes, { ts: 1, bots: [] });
    assert.equal(ended, false);
    assert.equal(stalledBus.subscriberCount('owner-bp'), 1);

    // If 'drain' fires before deadline, subscriber stays healthy.
    ee.emit('drain');
    stalledBus.setBotTopic('bot-bp', 'owner-bp', 'activity', { activeTurns: 1 });
    assert.equal(ended, false);

    // Without 'drain', drainTimeoutMs closes the stalled stream cleanly.
    await new Promise((r) => setTimeout(r, 80));
    assert.equal(ended, true);
    assert.equal(stalledBus.subscriberCount('owner-bp'), 0);

    // Also verify backlog overflow closes immediately without waiting for timeout.
    const ee2 = new EventEmitter();
    let ended2 = false;
    const overflowBus = new BotEventBus({ keepaliveMs: 60_000, drainTimeoutMs: 10_000 });
    try {
      const stalledRes2 = {
        get writableEnded() { return ended2; },
        destroyed: false,
        setHeader() {},
        flushHeaders() {},
        write() { return false; },
        end() { if (!ended2) { ended2 = true; ee2.emit('close'); } },
        once(event, listener) { ee2.once(event, listener); return stalledRes2; },
      };
      overflowBus.subscribe('owner-ov', stalledRes2, { ts: 1, bots: [] });
      const big = { blob: 'a'.repeat(90 * 1024) };
      for (let i = 0; i < Math.ceil(SSE_MAX_QUEUED_BYTES / (90 * 1024)) + 1; i++) {
        overflowBus.setBotTopic('bot-ov', 'owner-ov', 'activity', { ...big, i });
      }
      assert.equal(ended2, true);
      assert.equal(overflowBus.subscriberCount('owner-ov'), 0);
    } finally {
      overflowBus.closeAll();
    }
  } finally {
    stalledBus.closeAll();
  }

  // 2. Real loopback HTTP server: 11 bots × ~52 KiB (~573 KiB > 512 KiB) initial snapshot + live state 50ms later.
  const liveBus = new BotEventBus({ keepaliveMs: 60_000, drainTimeoutMs: 5_000 });
  const bigTopic = { activeTurns: 1, blob: '中'.repeat(17_000) }; // ~51 KiB UTF-8
  const snapshotBots = Array.from({ length: 11 }, (_, i) => {
    const botId = `bot-large-${i}`;
    assert.equal(liveBus.setBotTopic(botId, 'owner-large', 'activity', bigTopic), true);
    return {
      botAppId: botId,
      displayName: `Bot ${i}`,
      portalUrl: `https://relay.example/portal/bots/${botId}`,
      presence: emptyPresence(true),
      topics: liveBus.getBotTopics(botId),
    };
  });

  const server = http.createServer((_req, res) => {
    liveBus.subscribe('owner-large', res, { ts: Date.now(), bots: snapshotBots });
  });
  await new Promise((resolve) => server.listen(0, '127.0.0.1', resolve));
  const { port } = server.address();
  const ac = new AbortController();
  try {
    const resp = await fetch(`http://127.0.0.1:${port}/events`, { signal: ac.signal });
    assert.equal(resp.status, 200);
    const reader = resp.body.getReader();
    const decoder = new TextDecoder();
    let text = '';
    let sentLive = false;
    while (true) {
      const { value, done } = await reader.read();
      if (done) break;
      text += decoder.decode(value, { stream: true });
      if (!sentLive && text.includes('event: snapshot') && text.includes('bot-large-10')) {
        sentLive = true;
        assert.equal(liveBus.subscriberCount('owner-large'), 1);
        liveBus.setBotTopic('bot-large-0', 'owner-large', 'activity', { activeTurns: 2, activeThreads: [] });
      }
      if (sentLive && text.includes('event: state') && text.includes('"activeTurns":2')) {
        break;
      }
    }
    assert.ok(Buffer.byteLength(text, 'utf8') > SSE_MAX_QUEUED_BYTES, 'snapshot exceeded 512 KiB');
    assert.ok(text.includes('event: state') && text.includes('"activeTurns":2'), 'healthy reader received subsequent live state');
    assert.equal(liveBus.subscriberCount('owner-large'), 1);
  } finally {
    ac.abort();
    liveBus.closeAll();
    await new Promise((resolve) => server.close(resolve));
  }
});

test('BotEventBus applies idle null immediately after burst and flushes trailing non-idle state after rate window without reconnect', async () => {
  const bus = new BotEventBus({ keepaliveMs: 60_000, rateWindowMs: 80 });
  try {
    const sub = createMockSseResponse();
    bus.subscribe('owner-burst', sub, { ts: Date.now(), bots: [] });

    // Exhaust the entire 40-update sliding window in a burst.
    for (let i = 1; i <= BOT_STATE_RATE_MAX_UPDATES; i++) {
      assert.equal(bus.setBotTopic('bot-burst', 'owner-burst', 'activity', { activeTurns: 1, seq: i }), true);
    }

    // 41st non-idle update is rate-limited right now, but coalesced for trailing flush once window opens.
    assert.equal(bus.setBotTopic('bot-burst', 'owner-burst', 'activity', { activeTurns: 3, seq: 41 }), false);
    assert.equal(bus.setBotTopic('bot-burst', 'owner-burst', 'activity', { activeTurns: 4, seq: 42 }), false);
    assert.equal(bus.getBotTopics('bot-burst').activity.data.seq, BOT_STATE_RATE_MAX_UPDATES);

    await new Promise((r) => setTimeout(r, 120));
    assert.equal(bus.getBotTopics('bot-burst').activity.data.activeTurns, 4);
    assert.equal(bus.getBotTopics('bot-burst').activity.data.seq, 42);
    assert.ok(sub.chunks.some((c) => c.includes('"seq":42') && c.includes('"activeTurns":4')));

    // Another burst followed immediately by idle (null clear): clears synchronously and cancels any trailing update.
    for (let i = 1; i <= BOT_STATE_RATE_MAX_UPDATES; i++) {
      bus.setBotTopic('bot-burst', 'owner-burst', 'activity', { activeTurns: 1, seq: 100 + i });
    }
    assert.equal(bus.setBotTopic('bot-burst', 'owner-burst', 'activity', { activeTurns: 2, seq: 999 }), false);
    assert.equal(bus.setBotTopic('bot-burst', 'owner-burst', 'activity', null), true);
    assert.deepEqual(bus.getBotTopics('bot-burst'), {});

    // Wait past window — cancelled seq:999 must NOT resurrect active state after idle clear!
    await new Promise((r) => setTimeout(r, 120));
    assert.deepEqual(bus.getBotTopics('bot-burst'), {});
  } finally {
    bus.closeAll();
  }
});

test('BotEventBus retains explicit idle activity payload across initial SSE snapshots, reconnects, and rate-limited bursts while omitting legacy bots', async () => {
  const bus = new BotEventBus({ keepaliveMs: 60_000, rateWindowMs: 80 });
  try {
    // New bot publishes explicit idle payload on connect; legacy bot never publishes activity.
    assert.equal(bus.setBotTopic('bot-idle', 'owner-1', 'activity', { activeTurns: 0, activeThreads: [] }), true);

    const buildSnapshot = () => ({
      ts: Date.now(),
      bots: [
        {
          botAppId: 'bot-idle',
          displayName: 'Idle Bot',
          portalUrl: 'https://relay.example/portal/agent/bot-idle/',
          presence: emptyPresence(true),
          topics: bus.getBotTopics('bot-idle'),
        },
        {
          botAppId: 'bot-legacy',
          displayName: 'Legacy Bot',
          portalUrl: 'https://relay.example/portal/agent/bot-legacy/',
          presence: emptyPresence(true),
          topics: bus.getBotTopics('bot-legacy'),
        },
      ],
    });

    // Initial SSE connection snapshot includes idle activity for bot-idle, omits activity for bot-legacy.
    const sub1 = createMockSseResponse();
    bus.subscribe('owner-1', sub1, buildSnapshot());
    const snap1 = JSON.parse(sub1.chunks[0].replace(/^event: snapshot\ndata: /, '').trim());
    assert.deepEqual(snap1.bots[0].topics.activity.data, { activeTurns: 0, activeThreads: [] });
    assert.equal(snap1.bots[1].topics.activity, undefined);

    // Exhaust the rate window in a burst, then return to explicit idle payload: trailing flush must deliver idle.
    for (let i = 1; i <= BOT_STATE_RATE_MAX_UPDATES; i++) {
      bus.setBotTopic('bot-idle', 'owner-1', 'activity', { activeTurns: 1, seq: i });
    }
    assert.equal(bus.setBotTopic('bot-idle', 'owner-1', 'activity', { activeTurns: 2, seq: 99 }), false);
    assert.equal(bus.setBotTopic('bot-idle', 'owner-1', 'activity', { activeTurns: 0, activeThreads: [] }), false);

    await new Promise((r) => setTimeout(r, 120));
    assert.deepEqual(bus.getBotTopics('bot-idle').activity.data, { activeTurns: 0, activeThreads: [] });

    // SSE reconnect receives a fresh snapshot that still retains the explicit idle activity payload.
    sub1.emitClose();
    const sub2 = createMockSseResponse();
    bus.subscribe('owner-1', sub2, buildSnapshot());
    const snap2 = JSON.parse(sub2.chunks[0].replace(/^event: snapshot\ndata: /, '').trim());
    assert.deepEqual(snap2.bots[0].topics.activity.data, { activeTurns: 0, activeThreads: [] });
    assert.equal(snap2.bots[1].topics.activity, undefined);
  } finally {
    bus.closeAll();
  }
});
