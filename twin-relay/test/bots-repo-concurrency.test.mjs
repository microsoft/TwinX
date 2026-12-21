// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { BotRevisionConflictError, BotsRepo } from '../dist/registry/bots-repo.js';
import { log } from '../dist/shared/log.js';
import {
  createPeerReceptionEligibilitySync,
  enableEligibleBotReception,
} from '../dist/peer/service.js';

const original = {
  ownerOid: 'owner', ownerUpn: 'owner@example.test', ownerDisplayName: 'Owner',
  botAppId: 'bot', uamiName: 'uami', uamiResourceId: 'resource',
  azureBotName: 'azure-bot', displayName: 'Bot', manifestId: 'manifest',
  iconColor: null, iconOutline: null, status: 'pending', revision: 'e1',
  createdAt: 1, updatedAt: 1,
};

function deferred() {
  let resolve;
  const promise = new Promise((r) => { resolve = r; });
  return { promise, resolve };
}

async function setup() {
  const rows = new Map([
    ['bot', structuredClone(original)],
    ['other', { ...original, botAppId: 'other', status: 'active', revision: 'other-e1' }],
  ]);
  let revision = 1;
  let loads = 0;
  const hooks = { load: async () => {}, write: async () => {}, response: async () => {} };
  const writes = [];
  const repo = new BotsRepo({
    describe: () => 'isolated-concurrency-test',
    loadBots: async () => {
      loads++;
      const snapshot = structuredClone([...rows.values()]);
      await hooks.load();
      return snapshot;
    },
    upsertBot: async (row, expectedRevision) => {
      writes.push({ row: structuredClone(row), expectedRevision });
      await hooks.write(row);
      if (expectedRevision && rows.get(row.botAppId)?.revision !== expectedRevision) {
        throw Object.assign(new Error('changed'), { statusCode: 412 });
      }
      const etag = `e${++revision}`;
      rows.set(row.botAppId, { ...structuredClone(row), revision: etag });
      await hooks.response();
      return etag;
    },
  });
  await repo.init();
  return { repo, rows, hooks, writes, get loads() { return loads; } };
}

test('delay shares the startup snapshot across bots until exactly 30 seconds, including removals', async t => {
  t.mock.timers.enable({ apis: ['Date'], now: 100_000 });
  const f = await setup();
  f.rows.get('bot').status = 'disabled';
  f.rows.delete('other');
  await f.repo.reload('delay');
  t.mock.timers.tick(29_999);
  await f.repo.reload('delay');
  assert.equal(f.loads, 1);
  assert.equal(f.repo.getByBotAppId('bot').status, 'pending');
  assert.ok(f.repo.getByBotAppId('other'));
  t.mock.timers.tick(1);
  await f.repo.reload('delay');
  assert.equal(f.loads, 2);
  assert.equal(f.repo.getByBotAppId('bot').status, 'disabled');
  assert.equal(f.repo.getByBotAppId('other'), null);
});

test('one reload log per backend read, never per cache hit or joined caller, including failed attempts', async t => {
  t.mock.timers.enable({ apis: ['Date'], now: 100_000 });
  const entries = [];
  t.mock.method(log, 'info', (message, fields) => {
    if (message === '[bots-repo] reload') entries.push(fields);
  });
  const f = await setup();
  await f.repo.reload('delay');
  assert.equal(entries.length, 1, 'startup is a real forced read; cache hit is not');
  t.mock.timers.tick(30_000);
  const gate = deferred();
  f.hooks.load = () => gate.promise;
  const callers = Array.from({ length: 50 }, () => f.repo.reload('delay'));
  assert.equal(entries.length, 2, 'log at read start, even while storage is pending');
  gate.resolve();
  await Promise.all(callers);
  f.hooks.load = async () => { throw new Error('logged failed attempt'); };
  await assert.rejects(f.repo.reload(), /logged failed attempt/);
  assert.equal(entries.length, f.loads);
  assert.deepEqual(entries.map(entry => [entry.mode, entry.sequence]), [
    ['force', 1], ['delay', 2], ['force', 3],
  ]);
  assert.ok(entries.every(entry => entry.phase === 'start'
    && entry.backend === 'isolated-concurrency-test' && entry.processId === process.pid));
});

test('delay loads an uninitialized repository and caches an empty fleet independently', async t => {
  t.mock.timers.enable({ apis: ['Date'], now: 100_000 });
  const f = await setup();
  f.rows.clear();
  const other = new BotsRepo(f.repo.backend);
  await other.reload('delay');
  assert.equal(f.loads, 2);
  assert.deepEqual(other.listAll(), []);
  await other.reload('delay');
  await f.repo.reload('delay');
  assert.equal(f.loads, 2);
  assert.equal(f.repo.listAll().length, 2, 'different repositories do not share cache state');
  t.mock.timers.tick(30_000);
  await f.repo.reload('delay');
  await other.reload('delay');
  assert.equal(f.loads, 4);
});

test('500 expired delay callers await one read instead of proceeding with old rows', async t => {
  t.mock.timers.enable({ apis: ['Date'], now: 100_000 });
  const f = await setup();
  t.mock.timers.tick(30_000);
  f.rows.get('bot').status = 'active';
  const gate = deferred();
  f.hooks.load = () => gate.promise;
  let completed = 0;
  const requests = Array.from({ length: 500 }, async () => {
    await f.repo.reload('delay');
    assert.equal(f.repo.getByBotAppId('bot').status, 'active');
    completed++;
  });
  await Promise.resolve();
  assert.equal(f.loads, 2);
  assert.equal(completed, 0);
  gate.resolve();
  await Promise.all(requests);
  assert.equal(completed, 500);
  assert.equal(f.loads, 2);
});

test('failed delayed refresh rejects every waiter without renewing the cache and can retry', async t => {
  t.mock.timers.enable({ apis: ['Date'], now: 100_000 });
  const f = await setup();
  t.mock.timers.tick(30_000);
  f.hooks.load = async () => { throw new Error('store unavailable'); };
  const results = await Promise.allSettled(Array.from({ length: 50 }, () => f.repo.reload('delay')));
  assert.equal(f.loads, 2);
  assert.ok(results.every(result => result.status === 'rejected' && result.reason.message === 'store unavailable'));
  assert.equal(f.repo.getByBotAppId('bot').status, 'pending');
  f.rows.get('bot').status = 'disabled';
  f.hooks.load = async () => {};
  await f.repo.reload('delay');
  assert.equal(f.loads, 3);
  assert.equal(f.repo.getByBotAppId('bot').status, 'disabled');
});

for (const firstMode of ['force', 'delay']) {
  test(`force starts a fresh read during ${firstMode} and an older completion cannot roll it back`, async t => {
    t.mock.timers.enable({ apis: ['Date'], now: 100_000 });
    const f = await setup();
    await f.repo.reload();
    assert.equal(f.loads, 2, 'default force does not use a fresh startup snapshot');
    t.mock.timers.tick(30_000);
    const gate = deferred();
    let calls = 0;
    f.hooks.load = () => ++calls === 1 ? gate.promise : Promise.resolve();
    const older = f.repo.reload(firstMode);
    f.rows.get('bot').status = 'disabled';
    await f.repo.reload('force');
    assert.equal(f.loads, 4, 'force must not join an older in-flight read');
    assert.equal(f.repo.getByBotAppId('bot').status, 'disabled');
    t.mock.timers.tick(20_000);
    gate.resolve();
    await older;
    assert.equal(f.repo.getByBotAppId('bot').status, 'disabled');
    await f.repo.reload('delay');
    assert.equal(f.loads, 4);
    t.mock.timers.tick(10_000);
    await f.repo.reload('delay');
    assert.equal(f.loads, 5, 'ignored late read must not extend freshness');
  });
}

test('an expired delay caller can join a fresh force read; an old completion cannot clear a newer read', async t => {
  t.mock.timers.enable({ apis: ['Date'], now: 100_000 });
  const f = await setup();
  t.mock.timers.tick(30_000);
  const gates = [deferred(), deferred()];
  let calls = 0;
  f.hooks.load = () => gates[calls++].promise;
  const first = f.repo.reload();
  const second = f.repo.reload();
  gates[0].resolve();
  await first;
  t.mock.timers.tick(30_000);
  const delayed = f.repo.reload('delay');
  assert.equal(f.loads, 3);
  gates[1].resolve();
  await Promise.all([second, delayed]);
  assert.equal(f.loads, 3);
});

test('single-bot writes and policy point reads do not renew the full-fleet delay window', async t => {
  t.mock.timers.enable({ apis: ['Date'], now: 100_000 });
  const f = await setup();
  t.mock.timers.tick(29_999);
  await f.repo.setStatus('bot', 'disabled', 'e1');
  f.repo.backend.loadBotAuthPolicy = async id => f.rows.get(id);
  await f.repo.readAuthPolicy('bot');
  await f.repo.reload('delay');
  assert.equal(f.repo.getByBotAppId('bot').status, 'disabled', 'local writes remain immediately visible');
  assert.equal(f.loads, 1);
  f.rows.get('other').status = 'disabled';
  t.mock.timers.tick(1);
  await f.repo.reload('delay');
  assert.equal(f.loads, 2);
  assert.equal(f.repo.getByBotAppId('other').status, 'disabled');
});

test('slow reads, forced-read failures and a backwards clock cannot extend snapshot freshness', async t => {
  t.mock.timers.enable({ apis: ['Date'], now: 100_000 });
  const f = await setup();
  t.mock.timers.tick(29_999);
  f.hooks.load = async () => { throw new Error('force failed'); };
  await assert.rejects(f.repo.reload(), /force failed/);
  t.mock.timers.tick(1);
  const gate = deferred();
  f.hooks.load = () => gate.promise;
  const delayed = f.repo.reload('delay');
  assert.equal(f.loads, 3);
  t.mock.timers.tick(30_000);
  gate.resolve();
  await delayed;
  f.hooks.load = async () => {};
  await f.repo.reload('delay');
  assert.equal(f.loads, 4, 'slow read cannot restart a fresh 30-second window on completion');
  t.mock.timers.setTime(100_000);
  await f.repo.reload('delay');
  assert.equal(f.loads, 5);
});

test('activation survives reload before write completes, then activity refresh preserves active', async () => {
  const { repo, rows, hooks, writes } = await setup();
  const gate = deferred();
  hooks.write = () => gate.promise;
  const other = structuredClone(rows.get('other'));
  const activating = repo.setStatus('bot', 'active', 'e1');
  await repo.reload();
  gate.resolve();
  await activating;
  assert.equal(repo.getByBotAppId('bot').status, 'active');
  assert.equal(repo.getByBotAppId('bot').revision, rows.get('bot').revision);
  await repo.setLastRefreshedAt('bot', 12345);
  assert.equal(rows.get('bot').status, 'active');
  assert.equal(rows.get('bot').lastRefreshedAt, 12345);
  assert.equal(writes[1].expectedRevision, writes[1].row.revision);
  assert.equal(repo.getByBotAppId('bot').revision, rows.get('bot').revision);
  assert.deepEqual(rows.get('other'), other);
});

test('Peer reception is explicit for new bots and absent legacy values resolve off', async () => {
  const { repo } = await setup();
  assert.equal(repo.getByBotAppId('bot').peerReceptionEnabled, false);
  const base = {
    ...original,
    botAppId: 'new-bot',
    manifestId: 'new-manifest',
    revision: undefined,
  };
  const enabled = await repo.create({ ...base, peerReceptionEnabled: true });
  assert.equal(enabled.peerReceptionEnabled, true);
  assert.equal(enabled.peerReceptionEligibilityApplied, false);
});

test('Network eligibility enables every matching existing bot once and preserves later owner OFF', async () => {
  const { repo, rows } = await setup();
  rows.set('other', {
    ...rows.get('other'),
    ownerOid: 'other-owner',
    ownerUpn: 'other@outside.test',
  });
  rows.set('oid-match', {
    ...original, botAppId: 'oid-match', manifestId: 'oid-manifest',
    ownerOid: 'eligible-oid', ownerUpn: 'oid@outside.test', revision: 'oid-e1',
  });
  rows.set('email-match', {
    ...original, botAppId: 'email-match', manifestId: 'email-manifest',
    ownerOid: 'email-owner', ownerUpn: 'exact@allowed.test', revision: 'email-e1',
  });
  await repo.reload();

  const writes = [];
  const result = await enableEligibleBotReception(
    repo,
    ['*@example.test', 'eligible-oid', 'exact@allowed.test'],
    async (botAppId) => { writes.push(botAppId); return true; },
  );
  assert.deepEqual(result, { enabled: 3, failed: 0 });
  assert.deepEqual(writes.sort(), ['bot', 'email-match', 'oid-match']);
  assert.equal(repo.getByBotAppId('other').peerReceptionEnabled, false);
  for (const botAppId of writes) {
    assert.equal(rows.get(botAppId).peerReceptionEnabled, true);
    assert.equal(rows.get(botAppId).peerReceptionEligibilityApplied, true);
  }

  const bot = repo.getByBotAppId('bot');
  await repo.setPeerReceptionEnabled('bot', false, bot.revision);
  writes.length = 0;
  assert.deepEqual(await enableEligibleBotReception(
    repo,
    ['*@example.test'],
    async (botAppId) => { writes.push(botAppId); return true; },
  ), { enabled: 0, failed: 0 });
  assert.deepEqual(writes, []);
  assert.equal(repo.getByBotAppId('bot').peerReceptionEnabled, false);
});

test('failed eligibility enable is not marked and retries through the configured callback', async () => {
  const { repo, rows } = await setup();
  rows.delete('other');
  await repo.reload();
  let attempts = 0;
  const enable = async () => {
    attempts += 1;
    if (attempts === 1) throw new Error('test Peer unavailable');
    return true;
  };

  assert.deepEqual(
    await enableEligibleBotReception(repo, ['owner@example.test'], enable),
    { enabled: 0, failed: 1 },
  );
  assert.equal(rows.get('bot').peerReceptionEligibilityApplied, undefined);
  assert.deepEqual(
    await enableEligibleBotReception(repo, ['owner@example.test'], enable),
    { enabled: 1, failed: 0 },
  );
  assert.equal(rows.get('bot').peerReceptionEligibilityApplied, true);
});

test('a delayed automatic enable cannot undo a successful owner OFF across repositories', async () => {
  const shared = await setup();
  shared.rows.delete('other');
  const second = new BotsRepo(shared.repo.backend);
  await second.init();
  const late = deferred();
  const started = deferred();
  let central = { enabled: false, version: 1 };
  let automaticCalls = 0;
  const automaticEnable = async () => {
    automaticCalls += 1;
    if (automaticCalls === 2) {
      started.resolve();
      await late.promise;
    }
    if (central.version < 2) central = { enabled: true, version: 2 };
    return central.enabled;
  };

  const first = enableEligibleBotReception(shared.repo, ['owner@example.test'], automaticEnable);
  const delayed = enableEligibleBotReception(second, ['owner@example.test'], automaticEnable);
  await started.promise;
  await first;
  const bot = shared.repo.getByBotAppId('bot');
  central = { enabled: false, version: 2 };
  await shared.repo.setPeerReceptionEnabled('bot', false, bot.revision);
  late.resolve();
  await delayed;

  assert.deepEqual(central, { enabled: false, version: 2 });
  assert.equal(shared.rows.get('bot').peerReceptionEnabled, false);
  assert.equal(shared.rows.get('bot').peerReceptionEligibilityApplied, true);
});

test('the real sync wrapper queues a fresh allowlist and registry pass', async () => {
  const { repo, rows } = await setup();
  rows.delete('other');
  await repo.reload();
  const firstEnable = deferred();
  const firstStarted = deferred();
  const enabled = [];
  let networkUsers = ['owner@example.test'];
  const sync = createPeerReceptionEligibilitySync(
    repo,
    () => networkUsers,
    async (botAppId) => {
      enabled.push(botAppId);
      if (enabled.length === 1) {
        firstStarted.resolve();
        await firstEnable.promise;
      }
      return true;
    },
  );

  const startup = sync();
  await firstStarted.promise;
  rows.set('bob', {
    ...original,
    botAppId: 'bob',
    manifestId: 'bob-manifest',
    ownerOid: 'bob-owner',
    ownerUpn: 'bob@example.test',
    revision: 'bob-e1',
  });
  networkUsers = ['owner@example.test', 'bob@example.test'];
  const save = sync();
  firstEnable.resolve();

  assert.deepEqual(await startup, { enabled: 1, failed: 0 });
  assert.deepEqual(await save, { enabled: 1, failed: 0 });
  assert.deepEqual(enabled, ['bot', 'bob']);
  assert.equal(rows.get('bob').peerReceptionEnabled, true);
  assert.equal(rows.get('bob').peerReceptionEligibilityApplied, true);
});

test('a queued sync still runs fresh after the active pass fails', async () => {
  const { repo, hooks } = await setup();
  const failed = deferred();
  const release = deferred();
  let loads = 0;
  hooks.load = async () => {
    loads += 1;
    if (loads === 1) {
      failed.resolve();
      await release.promise;
      throw new Error('first load failed');
    }
  };
  const sync = createPeerReceptionEligibilitySync(
    repo,
    () => ['owner@example.test'],
    async () => true,
  );

  const active = sync();
  await failed.promise;
  const queued = sync();
  release.resolve();

  await assert.rejects(active, /first load failed/);
  assert.deepEqual(await queued, { enabled: 2, failed: 0 });
  assert.equal(loads, 2);
});

test('late stale reload cannot make the activity write persist pending over active', async () => {
  const { repo, rows, hooks } = await setup();
  const gate = deferred();
  hooks.load = () => gate.promise;
  const reloading = repo.reload();
  await repo.setStatus('bot', 'active', 'e1');
  gate.resolve();
  await reloading;
  assert.equal(repo.getByBotAppId('bot').status, 'pending');
  await assert.rejects(repo.setLastRefreshedAt('bot', 12345), BotRevisionConflictError);
  assert.equal(rows.get('bot').status, 'active');
  assert.equal(rows.get('bot').lastRefreshedAt, undefined);
  assert.equal(repo.getByBotAppId('bot').lastRefreshedAt, undefined);
  await repo.reload();
  await repo.setLastRefreshedAt('bot', 12345);
  assert.equal(rows.get('bot').status, 'active');
});

test('a delayed activation response does not overwrite a newer cached policy revision', async () => {
  const { repo, rows, hooks } = await setup();
  const committed = deferred();
  const response = deferred();
  hooks.response = async () => { committed.resolve(); await response.promise; };
  const activating = repo.setStatus('bot', 'active', 'e1');
  await committed.promise;
  rows.set('bot', { ...rows.get('bot'), status: 'disabled', revision: 'external-e3' });
  await repo.reload();
  response.resolve();
  const saved = await activating;
  assert.equal(saved.status, 'active');
  assert.equal(repo.getByBotAppId('bot').status, 'disabled');
  assert.equal(repo.getByBotAppId('bot').revision, 'external-e3');
});

test('confirmed Peer migration clears only legacy Relay card fields', async () => {
  const { repo, rows } = await setup();
  rows.set('bot', {
    ...rows.get('bot'),
    capabilityCardJson: JSON.stringify({
      capabilities: ['Legacy'],
      interests: [],
      availability: 'limited',
      published: false,
      version: 2,
      updatedAt: 1,
    }),
    capabilityCardSyncedVersion: 1,
  });
  await repo.reload();
  const before = repo.getByBotAppId('bot');
  const saved = await repo.clearLegacyCapabilityCard('bot', before.revision);
  assert.equal(saved.capabilityCard, undefined);
  assert.equal(saved.capabilityCardSyncedVersion, undefined);
  assert.equal(rows.get('bot').capabilityCardJson, undefined);
  assert.equal(rows.get('bot').capabilityCardSyncedVersion, undefined);
  assert.equal(rows.get('bot').status, 'pending');
});

const mutations = [
  ['status', (repo) => repo.setStatus('bot', 'active')],
  ['activity', (repo) => repo.setLastRefreshedAt('bot', 12345)],
  ['icons', (repo) => repo.setIcons('bot', null, null)],
  ['admin policy', (repo) => repo.setAdminEnabled('bot', false, 'e1')],
  ['presence preference', (repo) => repo.setPresenceNotificationsEnabled('bot', true, 'e1')],
  ['owner profile', (repo) => repo.refreshOwnerOnSignIn('owner', 'new@example.test', 'New name')],
];

for (const [name, mutate] of mutations) {
  test(`${name} rejects a stale replacement without modifying persisted or cached policy`, async () => {
    const { repo, rows, writes } = await setup();
    const beforeCache = repo.getByBotAppId('bot');
    const external = { ...rows.get('bot'), status: 'disabled', adminEnabled: false, revision: 'external-e2' };
    rows.set('bot', external);
    // The profile refresher deliberately reports per-row failures and continues.
    if (name === 'owner profile') {
      await mutate(repo);
    } else {
      await assert.rejects(mutate(repo), BotRevisionConflictError);
    }
    assert.deepEqual(rows.get('bot'), external);
    assert.deepEqual(repo.getByBotAppId('bot'), beforeCache);
    assert.equal(writes.find((w) => w.row.botAppId === 'bot').expectedRevision, 'e1');
  });

  test(`${name} leaves cache unchanged on storage failure`, async () => {
    const { repo, hooks, rows } = await setup();
    const beforeCache = repo.getByBotAppId('bot');
    const beforeStore = structuredClone(rows.get('bot'));
    hooks.write = async () => { throw new Error('storage unavailable'); };
    if (name === 'owner profile') {
      assert.equal(await mutate(repo), 0);
    } else {
      await assert.rejects(mutate(repo), /storage unavailable/);
    }
    assert.deepEqual(repo.getByBotAppId('bot'), beforeCache);
    assert.deepEqual(rows.get('bot'), beforeStore);
  });
}

test('a blocked write does not serialize unrelated bot updates or authorization reloads', async () => {
  const { repo, hooks, rows } = await setup();
  const gate = deferred();
  hooks.write = (row) => row.botAppId === 'bot' ? gate.promise : Promise.resolve();
  const activating = repo.setStatus('bot', 'active', 'e1');
  await repo.setStatus('other', 'disabled', 'other-e1');
  await repo.reload();
  assert.equal(repo.getByBotAppId('other').status, 'disabled');
  gate.resolve();
  await activating;
  assert.equal(rows.get('other').status, 'disabled');
  assert.equal(repo.getByBotAppId('bot').status, 'active');
});

test('metadata updates advance the cached revision and timestamp for the next guarded write', async () => {
  const { repo, rows } = await setup();
  const previousTime = Date.now() + 1000;
  rows.set('bot', { ...rows.get('bot'), updatedAt: previousTime });
  await repo.reload();
  await repo.setLastRefreshedAt('bot', 12345);
  const refreshed = repo.getByBotAppId('bot');
  assert.ok(refreshed.updatedAt > previousTime);
  assert.equal(refreshed.revision, rows.get('bot').revision);
  await repo.setStatus('bot', 'active', refreshed.revision);
  assert.ok(repo.getByBotAppId('bot').updatedAt > refreshed.updatedAt);
  assert.equal(rows.get('bot').status, 'active');
});
