// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import {
  PresenceNotifications, PRESENCE_STARTUP_GRACE_MS, PRESENCE_OFFLINE_MS, PRESENCE_ONLINE_MS,
} from '../dist/relay/presence.js';

const botAppId = 'presence-test-bot';
const baseline = (state) => ({ botAppId, state, confirmedAt: -100 });

function harness(initial = [], sendResult = () => ({ kind: 'sent', messageId: 'test-message' })) {
  let now = 0;
  const saved = [];
  const sends = [];
  const options = {
    startedAt: 0, initial, now: () => now,
    save: async (row) => { saved.push({ ...row }); },
    send: async (row, isCurrent, suppressionReason) => {
      assert.equal(isCurrent(), true);
      if (suppressionReason) return { kind: 'skipped', reason: suppressionReason };
      sends.push({ ...row });
      return sendResult(row);
    },
  };
  const service = new PresenceNotifications(options);
  return {
    service, options, saved, sends,
    async advance(ms) { now += ms; await service.tick(); },
    observe(connected) { service.observe(botAppId, connected); },
  };
}

test('production timing is five minutes startup, ten seconds online, sixty seconds offline', () => {
  assert.equal(PRESENCE_STARTUP_GRACE_MS, 300_000);
  assert.equal(PRESENCE_ONLINE_MS, 10_000);
  assert.equal(PRESENCE_OFFLINE_MS, 60_000);
});

test('startup does not overwrite online baseline; reconnect before grace end is silent', async () => {
  const h = harness([baseline('online')]);
  await h.advance(299_999);
  assert.equal(h.saved.length, 0);
  h.observe(true);
  await h.advance(1);
  assert.equal(h.saved.length, 0);
  await h.advance(10_000);
  assert.equal(h.saved.length, 0);
  assert.equal(h.sends.length, 0);
});

test('unclean restart restores history but never infers that another worker connection is offline', async () => {
  const h = harness([baseline('online')]);
  await h.advance(299_999);
  assert.equal(h.sends.length, 0);
  await h.advance(1);
  assert.equal(h.sends.length, 0);
  await h.advance(300_000);
  await h.advance(86_400_000);
  assert.equal(h.sends.length, 0);
  assert.equal(h.saved.length, 0);
});

test('restart preserves offline baseline and announces newly stable online after grace', async () => {
  const h = harness([baseline('offline')]);
  h.observe(true);
  await h.advance(299_999);
  assert.equal(h.saved.length, 0);
  await h.advance(1);
  assert.deepEqual(h.sends.map(r => r.state), ['online']);
});

test('first stable online is a transition; never-connected or unconfirmed short connection is not offline', async () => {
  const h = harness();
  await h.advance(300_001);
  h.observe(false);
  await h.advance(60_000);
  assert.equal(h.saved.length, 0);
  h.observe(true);
  await h.advance(5_000);
  h.observe(false);
  await h.advance(60_000);
  assert.equal(h.saved.length, 0);
  h.observe(true);
  await h.advance(9_999);
  assert.equal(h.saved.length, 0);
  await h.advance(1);
  assert.deepEqual(h.sends.map(r => r.state), ['online']);
  await h.advance(60_000);
  assert.equal(h.sends.length, 1);
});

test('short disconnect/replacement keeps ONLINE and produces no second online', async () => {
  const h = harness([baseline('online')]);
  h.observe(true);
  await h.advance(300_001);
  h.observe(false);
  await h.advance(59_000);
  h.observe(true);
  h.observe(true); // Duplicate connection observation must not reset the clock.
  await h.advance(10_000);
  assert.equal(h.sends.length, 0);
  h.observe(false);
  h.observe(true);
  await h.advance(10_000);
  assert.equal(h.sends.length, 0);
});

test('tiny reconnects do not reset sustained failure; stable reconnect does', async () => {
  const h = harness([baseline('online')]);
  h.observe(true);
  await h.advance(300_001);
  h.observe(false);
  await h.advance(50_000);
  h.observe(true);
  await h.advance(5_000);
  h.observe(false);
  await h.advance(5_000);
  assert.deepEqual(h.sends.map(r => r.state), ['offline']);
  h.observe(true);
  await h.advance(10_000);
  assert.deepEqual(h.sends.map(r => r.state), ['offline', 'online']);
  h.observe(false);
  await h.advance(59_999);
  assert.equal(h.sends.length, 2);
  await h.advance(1);
  assert.deepEqual(h.sends.map(r => r.state), ['offline', 'online', 'offline']);
});

test('online is independent of whether offline notification succeeded', async () => {
  const h = harness([baseline('online')], () => ({ kind: 'failed', code: 'HTTP_403' }));
  h.observe(true);
  h.observe(false);
  await h.advance(300_001);
  h.observe(true);
  await h.advance(10_000);
  assert.deepEqual(h.sends.map(r => r.state), ['offline', 'online']);
  await h.advance(100_000);
  assert.equal(h.sends.length, 2);
});

test('latest persisted state is sufficient for a quiet subsequent process startup', async () => {
  const first = harness();
  first.observe(true);
  await first.advance(300_001);
  first.service.stop();
  first.observe(false);
  await first.advance(60_000);
  assert.equal(first.saved.length, 1);
  const next = harness([first.saved.at(-1)]);
  next.observe(true);
  await next.advance(300_001);
  assert.equal(next.saved.length, 0);
  assert.equal(next.sends.length, 0);
});

test('settings changes cancel pending deliveries and do not replay pre-enable transitions', async () => {
  const h = harness([baseline('online')], () => ({ kind: 'failed', code: 'HTTP_503', retryAfterMs: 10_000 }));
  h.observe(true);
  h.observe(false);
  await h.advance(300_001);
  assert.equal(h.sends.length, 1);
  h.service.settingsChanged();
  await h.advance(10_000);
  assert.equal(h.sends.length, 1);
  h.observe(true);
  await h.advance(5_000);
  h.service.settingsChanged(botAppId);
  await h.advance(5_000);
  assert.equal(h.saved.at(-1).state, 'online');
  assert.equal(h.sends.length, 1);
  h.observe(false);
  await h.advance(60_000);
  assert.equal(h.sends.length, 2);
});

test('transient retries are bounded and reconnect invalidates pending offline immediately', async () => {
  const h = harness([baseline('online')], () => ({ kind: 'failed', code: 'HTTP_429', retryAfterMs: 10_000 }));
  h.observe(true);
  h.observe(false);
  await h.advance(300_001);
  await h.advance(10_000);
  await h.advance(10_000);
  await h.advance(10_000);
  assert.equal(h.sends.length, 3);
  const interrupted = harness([baseline('online')], () => ({ kind: 'failed', code: 'HTTP_503', retryAfterMs: 10_000 }));
  interrupted.observe(true);
  interrupted.observe(false);
  await interrupted.advance(300_001);
  interrupted.observe(true);
  await interrupted.advance(10_000);
  assert.deepEqual(interrupted.sends.map(r => r.state), ['offline', 'online']);
});

test('retry-after beyond delivery TTL expires rather than replaying a stale notice', async () => {
  const h = harness([baseline('online')], () => ({ kind: 'failed', code: 'HTTP_429', retryAfterMs: 700_000 }));
  h.observe(true);
  h.observe(false);
  await h.advance(300_001);
  await h.advance(700_000);
  assert.equal(h.sends.length, 1);
});

test('settings change or shutdown during baseline persistence cannot send', async () => {
  for (const stop of [false, true]) {
    const h = harness();
    h.options.save = async (row) => {
      h.saved.push(row);
      if (stop) h.service.stop();
      else h.service.settingsChanged(botAppId);
    };
    h.observe(true);
    await h.advance(300_001);
    assert.equal(h.sends.length, 0);
    assert.equal(h.saved.length, 1);
  }
});

test('failed baseline persistence does not send or consume transition', async (t) => {
  const h = harness();
  const { log } = await import('../dist/shared/log.js');
  t.mock.method(log, 'error', () => {});
  let attempts = 0;
  const attemptedEvents = [];
  h.options.save = async (row) => {
    attemptedEvents.push({ ...row });
    if (++attempts === 1) throw new Error('store unavailable');
    h.saved.push(row);
  };
  h.observe(true);
  await h.advance(300_001);
  assert.equal(h.sends.length, 0);
  await h.advance(1_000);
  assert.equal(h.sends.length, 1);
  assert.equal(h.saved.length, 1);
  assert.deepEqual(attemptedEvents[0], attemptedEvents[1], 'persistence retry reuses event ID and timestamp');
});

test('partially persisted transition finishes before successor; sends never retry stale state', async (t) => {
  const h = harness([baseline('online')]);
  h.observe(true);
  h.observe(false);
  const { log } = await import('../dist/shared/log.js');
  t.mock.method(log, 'error', () => {});
  const history = new Map();
  let failure = true;
  h.options.save = async (event) => {
    history.set(event.id, { ...event });
    if (failure) { failure = false; throw new Error('latest baseline write failed after history append'); }
    h.saved.push({ ...event });
  };
  await h.advance(300_001);
  assert.equal(history.size, 1);
  h.observe(true);
  await h.advance(10_000);
  assert.equal(history.size, 1, 'pending event was not regenerated after transport changed');
  assert.deepEqual(h.saved.map(r => r.state), ['offline']);
  assert.equal(h.sends.length, 0);
  await h.advance(1_000);
  assert.deepEqual([...history.values()].map(r => r.state), ['offline', 'online']);
  assert.deepEqual(h.saved.map(r => r.state), ['offline', 'online']);
  assert.deepEqual(h.sends.map(r => r.state), ['online']);
});
