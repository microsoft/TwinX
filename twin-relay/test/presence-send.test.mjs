// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { TableConversationRefsStore, refCacheKey } from '../dist/relay/refs-store.js';
import { state } from '../dist/relay/state.js';
import { ownerPresenceRef, sendPresence, presenceNotificationText } from '../dist/relay/presence-send.js';
import { log } from '../dist/shared/log.js';
import { messageStats } from '../dist/shared/message-stats.js';
import { PresenceNotifications } from '../dist/relay/presence.js';
import { JsonPresenceHistoryStore } from '../dist/registry/presence-history.js';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';

const botAppId = '11111111-1111-4111-8111-111111111111';
const ownerOid = '22222222-2222-4222-8222-222222222222';
const tenantId = '33333333-3333-4333-8333-333333333333';
const bot = { botAppId, ownerOid, displayName: 'Private Twin', presenceNotificationsEnabled: true };
const row = { botAppId, state: 'online', confirmedAt: 300_000 };
const ref = (id = 'a:owner') => ({
  agent: { id: `28:${botAppId}` },
  user: { id: '29:owner', aadObjectId: ownerOid },
  conversation: { id, conversationType: 'personal', tenantId, name: 'Personal chat' },
  channelId: 'msteams', serviceUrl: 'https://smba.trafficmanager.net/amer/',
});

test('durable connection ownership is checked again after connector authentication', async () => {
  await loadRefs([[botAppId, ref()]]);
  let checks = 0;
  const h = sender();
  h.options.isPersistedCurrent = async () => ++checks === 1;
  const result = await sendPresence(h.options, { ...row, connectionId: 'old' }, () => true);
  assert.equal(result.kind, 'skipped');
  assert.equal(result.reason, 'connection_superseded');
  assert.equal(checks, 2);
  assert.equal(h.requests.length, 0);
});

test('durable ownership read failure cannot become a successful notification', async () => {
  await loadRefs([[botAppId, ref()]]);
  const h = sender();
  h.options.isPersistedCurrent = async () => { throw new Error('storage unavailable'); };
  await assert.rejects(sendPresence(h.options, row, () => true), /storage unavailable/);
  assert.equal(h.requests.length, 0);
});

test('system notification keeps Markdown-like names inside a safe code span', async () => {
  const { default: MarkdownIt } = await import('markdown-it');
  const markdown = new MarkdownIt();
  for (const name of ['Normal', '`[click](https://bad.example)`', '``x` <img src=x> **bold**', 'line\nbreak']) {
    const text = presenceNotificationText(name, { ...row, state: 'offline' });
    const html = markdown.renderInline(text);
    assert.match(html, /<code>/);
    assert.doesNotMatch(html, /<a |<img |<strong>/);
    assert.match(text, /^System Notification: ⚠️ Your bot /);
    assert.match(text, / is offline at 1970-01-01 00:05:00 \(UTC\+0\)\.$/);
    assert.equal(text.includes('\n'), false);
  }
});

async function loadRefs(entries) {
  const client = {
    async *listEntities() {
      for (const [botId, value, timestamp = new Date(0)] of entries) yield {
        partitionKey: botId ?? 'legacy',
        rowKey: Buffer.from(value.conversation.id).toString('base64url'),
        conversationId: value.conversation.id, value: JSON.stringify(value), timestamp,
      };
    },
    async getEntity() { return { completedAt: new Date(0), imported: 0 }; },
    async upsertEntity() { assert.fail('reader must not write'); },
    async submitTransaction() { assert.fail('reader must not migrate after marker'); },
  };
  state.conversationRefs = (await new TableConversationRefsStore(client, 'unused').load()).refs;
}

test('actual existing loader supports legacy-only, new-only and same-chat new precedence', async () => {
  for (const key of [undefined, botAppId]) {
    await loadRefs([[key, ref()]]);
    assert.equal(ownerPresenceRef(state.conversationRefs, botAppId, ownerOid, tenantId)?.conversation.id, 'a:owner');
  }
  const newer = { ...ref(), locale: 'en-US' };
  await loadRefs([[undefined, ref()], [botAppId, newer]]);
  assert.equal(ownerPresenceRef(state.conversationRefs, botAppId, ownerOid, tenantId)?.locale, 'en-US');
});

test('bot-specific references outrank legacy; latest updated eligible chat wins', async () => {
  await loadRefs([[undefined, ref('a:old')], [botAppId, ref('a:new')]]);
  assert.equal(ownerPresenceRef(state.conversationRefs, botAppId, ownerOid, tenantId)?.conversation.id, 'a:new');
  await loadRefs([[undefined, ref('a:old'), new Date(300)], [botAppId, ref('a:new'), new Date(200)], [botAppId, ref('a:another'), new Date(100)]]);
  assert.equal(ownerPresenceRef(state.conversationRefs, botAppId, ownerOid, tenantId)?.conversation.id, 'a:new');
  await loadRefs([[undefined, ref('a:old'), new Date(100)], [undefined, ref('a:another'), new Date(200)]]);
  assert.equal(ownerPresenceRef(state.conversationRefs, botAppId, ownerOid, tenantId)?.conversation.id, 'a:another');
});

test('latest storage update wins after reload and notification sends do not reorder references', async () => {
  await loadRefs([[botAppId, ref('a:session-b'), new Date(200)], [botAppId, ref('a:session-a'), new Date(100)]]);
  assert.equal(ownerPresenceRef(state.conversationRefs, botAppId, ownerOid, tenantId)?.conversation.id, 'a:session-b');
  const keys = [...state.conversationRefs.keys()];
  const h = sender();
  assert.equal((await sendPresence(h.options, row, () => true)).kind, 'sent');
  assert.equal(h.requests.length, 1);
  assert.equal(h.requests[0].url, 'v3/conversations/a%3Asession-b/activities');
  assert.deepEqual([...state.conversationRefs.keys()], keys);
});

test('equal storage times have a stable target independent of storage iteration order', async () => {
  const a = ref('a:a');
  const b = ref('a:b');
  let selected;
  for (const entries of [[[botAppId, a], [botAppId, b]], [[botAppId, b], [botAppId, a]]]) {
    await loadRefs(entries);
    const id = ownerPresenceRef(state.conversationRefs, botAppId, ownerOid, tenantId)?.conversation.id;
    assert.ok(id);
    selected ??= id;
    assert.equal(id, selected);
  }
});

test('an invalid exact reference does not resurrect a shadowed legacy reference for the same chat', async () => {
  await loadRefs([
    [undefined, ref()],
    [botAppId, { ...ref(), user: { id: '29:other', aadObjectId: 'other-owner' } }],
  ]);
  assert.equal(ownerPresenceRef(state.conversationRefs, botAppId, ownerOid, tenantId), undefined);
});

test('selection rejects foreign bot, tenant, owner, group scope, unsafe URL and conflicting context', async () => {
  for (const change of [
    { agent: { id: '28:other-bot' } },
    { user: { id: '29:owner', name: 'Same name' } },
    { user: { id: '29:other', aadObjectId: 'other-owner' } },
    { conversation: { ...ref().conversation, tenantId: 'foreign' } },
    { conversation: { ...ref().conversation, conversationType: 'groupChat' } },
    { channelId: 'other-channel' },
    { serviceUrl: 'http://untrusted.example' },
    { user: { ...ref().user, tenantId: 'foreign' } },
    { memberContext: { botAppId, conversationId: 'a:other', tenantId, scope: 'chat' } },
  ]) {
    await loadRefs([[undefined, { ...ref(), ...change }, new Date(999)]]);
    assert.equal(ownerPresenceRef(state.conversationRefs, botAppId, ownerOid, tenantId), undefined);
  }
  state.conversationRefs = new Map([[refCacheKey('foreign-bot', 'a:owner'), ref()]]);
  assert.equal(ownerPresenceRef(state.conversationRefs, botAppId, ownerOid, tenantId), undefined);
});

function sender({ response = { status: 200, data: { id: 'message-1' }, headers: {} },
  readGates = async () => ({ adminEnabled: true, botEnabled: true }), beforeCallback, post } = {}) {
  const requests = [];
  let continuations = 0;
  const key = Symbol('connector');
  const adapter = {
    ConnectorClientKey: key,
    async continueConversation(id, reference, callback) {
      continuations++;
      assert.equal(id, botAppId);
      assert.equal(reference.user.aadObjectId, ownerOid);
      await beforeCallback?.();
      const connector = { axiosInstance: { async post(url, body, config) {
        requests.push({ url, body: JSON.parse(body), config });
        if (post) return post();
        return response;
      } } };
      await callback({ turnState: new Map([[key, connector]]) });
    },
  };
  return {
    requests, get continuations() { return continuations; },
    options: { repo: { getByBotAppId: () => bot }, tenantId, getLayer: () => ({ adapters: new Map([[botAppId, adapter]]) }), readGates },
  };
}

test('direct presence counters include successful retries but exclude failures and suppression', async () => {
  await loadRefs([[botAppId, ref()]]);
  const count = () => messageStats.snapshot().bots.find(bot => bot.botAppId === botAppId)?.cumulative.teams.sent ?? 0;
  const before = count();
  const success = sender({ response: { status: 200, data: { id: 'stats-presence-success' }, headers: {} } });
  await sendPresence(success.options, row, () => true);
  await sendPresence(success.options, row, () => true);
  for (const response of [
    { status: 200, data: {}, headers: {} },
    { status: 503, data: {}, headers: {} },
  ]) await sendPresence(sender({ response }).options, row, () => true);
  await sendPresence(sender().options, row, () => false);
  assert.equal(count(), before + 2);
});

test('missing ref logs only: no connector call or user-facing fallback', async (t) => {
  await loadRefs([]);
  const infos = [];
  t.mock.method(log, 'info', (...args) => infos.push(args));
  const h = sender();
  const result = await sendPresence(h.options, row, () => true);
  assert.equal(result.kind, 'skipped');
  assert.equal(h.continuations, 0);
  assert.equal(h.requests.length, 0);
  assert.deepEqual(infos[0][1].reasons, ['no_owner_conversation']);
  assert.equal(infos[0][1].targetResult, 'missing');
});

test('relay sends fixed plain notice using bot identity without laptop socket', async () => {
  await loadRefs([[botAppId, ref()]]);
  state.bots.clear();
  const h = sender();
  assert.deepEqual(await sendPresence(h.options, row, () => true), { kind: 'sent', messageId: 'message-1' });
  const sent = h.requests[0];
  assert.equal(sent.body.from.id, `28:${botAppId}`);
  assert.equal(sent.body.recipient.aadObjectId, ownerOid);
  assert.equal(sent.body.text, 'System Notification: ✅ Your bot `Private Twin` is online at 1970-01-01 00:05:00 (UTC+0).');
  assert.equal(sent.body.textFormat, 'markdown');
  assert.equal(sent.body.replyToId, undefined);
  assert.equal(sent.config.maxRedirects, 0);
  assert.equal(sent.config.validateStatus(403), true);
  assert.equal(sent.url, 'v3/conversations/a%3Aowner/activities');
  await sendPresence(h.options, { ...row, state: 'offline' }, () => true);
  assert.equal(h.requests[1].body.text, 'System Notification: ⚠️ Your bot `Private Twin` is offline at 1970-01-01 00:05:00 (UTC+0).');
});

test('gates and generation are rechecked after adapter await and before POST', async () => {
  await loadRefs([[botAppId, ref()]]);
  let enabled = true;
  const h = sender({ readGates: async () => ({ adminEnabled: enabled, botEnabled: true }), beforeCallback: () => { enabled = false; } });
  assert.equal((await sendPresence(h.options, row, () => true)).kind, 'skipped');
  assert.equal(h.requests.length, 0);
  let current = true;
  const stale = sender({ beforeCallback: () => { current = false; } });
  assert.equal((await sendPresence(stale.options, row, () => current)).kind, 'skipped');
  assert.equal(stale.requests.length, 0);
});

test('403 is terminal; only explicit throttling/server responses retry; empty success is failure', async () => {
  await loadRefs([[botAppId, ref()]]);
  for (const status of [401, 403, 404, 429, 503]) {
    const h = sender({ response: { status, data: {}, headers: { 'retry-after': '17' } } });
    const result = await sendPresence(h.options, row, () => true);
    assert.equal(result.code, `HTTP_${status}`);
    assert.equal(result.retryAfterMs, status === 429 || status === 503 ? 17_000 : undefined);
  }
  const empty = sender({ response: { status: 200, data: {}, headers: {} } });
  assert.deepEqual(await sendPresence(empty.options, row, () => true), { kind: 'failed', code: 'EMPTY_MESSAGE_ID' });
});

test('SDK callback failures are not swallowed as success or endlessly retried', async (t) => {
  await loadRefs([[botAppId, ref()]]);
  t.mock.method(log, 'error', () => {});
  const h = sender({ post: () => { throw new Error('connection ended without response'); } });
  assert.deepEqual(await sendPresence(h.options, row, () => true), { kind: 'failed', code: 'OUTCOME_UNKNOWN' });
});

test('adapter returning without its send callback is a failed send, never success', async () => {
  await loadRefs([[botAppId, ref()]]);
  const h = sender();
  h.options.getLayer = () => ({ adapters: new Map([[botAppId, { continueConversation: async () => {} }]]) });
  assert.deepEqual(await sendPresence(h.options, row, () => true), { kind: 'failed', code: 'NO_SEND_RESULT' });
  assert.equal(h.requests.length, 0);
});

for (const [adminEnabled, botEnabled] of [[false, true], [true, false], [false, false], [true, true]]) {
  for (const source of ['new', 'legacy']) {
    test(`full pipeline: admin=${adminEnabled}, bot=${botEnabled}, ${source} target`, async (t) => {
      const logs = [];
      t.mock.method(log, 'info', (message, fields) => logs.push({ message, ...fields }));
      await loadRefs([[source === 'new' ? botAppId : undefined, ref()]]);
      let now = 0;
      const saved = [];
      const directory = await mkdtemp(join(tmpdir(), 'presence-gates-history-'));
      t.after(() => rm(directory, { recursive: true, force: true }));
      const history = new JsonPresenceHistoryStore(join(directory, 'events.json'));
      const h = sender({ readGates: async () => ({ adminEnabled, botEnabled }) });
      const service = new PresenceNotifications({
        startedAt: 0, initial: [{ botAppId, state: 'offline', confirmedAt: -1 }],
        now: () => now, save: async r => { await history.append(r); saved.push({ ...r }); },
        send: (r, current, suppression) => sendPresence(h.options, r, current, suppression),
      });
      service.observe(botAppId, true);
      now = 299_999;
      await service.tick();
      assert.equal(saved.length, 0, 'startup baseline preserved with gates off too');
      now = 300_000;
      await service.tick();
      assert.equal(saved[0].state, 'online');
      now++;
      service.observe(botAppId, false);
      now += 59_999;
      await service.tick();
      assert.equal(saved.length, 1);
      now++;
      await service.tick();
      assert.deepEqual(saved.map(r => r.state), ['online', 'offline']);
      const persisted = await history.list(botAppId, { limit: 25 });
      assert.deepEqual(persisted.events.map(r => r.state), ['offline', 'online']);
      assert.equal(new Set(persisted.events.map(r => r.id)).size, 2);
      const evaluated = logs.filter(r => r.message === '[presence] delivery evaluated' && r.stage === 'eligibility');
      assert.equal(evaluated.length, 2);
      for (const item of evaluated) {
        assert.equal(item.adminEnabled, adminEnabled);
        assert.equal(item.botEnabled, botEnabled);
        assert.equal(item.targetResult, 'selected');
        assert.equal(item.targetSource, source);
        assert.equal(item.decision, adminEnabled && botEnabled ? 'send' : 'suppressed');
        assert.deepEqual(item.reasons, [
          ...(!adminEnabled ? ['admin_disabled'] : []), ...(!botEnabled ? ['bot_disabled'] : []),
        ]);
      }
      assert.equal(h.requests.length, adminEnabled && botEnabled ? 2 : 0);
      assert.equal(h.continuations, adminEnabled && botEnabled ? 2 : 0);
      assert.deepEqual(logs.filter(r => r.message === '[presence] startup protection').map(r => r.phase), ['active', 'ended']);
      const confirmations = logs.filter(r => r.message === '[presence] confirmed');
      assert.deepEqual(confirmations.map(r => r.previousState), ['offline', 'online']);
      assert.equal(confirmations[1].stableForMs, 60_000);
      assert.equal(confirmations[1].persisted, true);
      const count = logs.length;
      now += 600_000;
      await service.tick();
      assert.equal(logs.length, count, 'no tick/heartbeat log spam or dry-run retries');
      assert.equal((await history.list(botAppId, { limit: 25 })).events.length, 2);
    });
  }
}

test('both disabled gates and missing target remain independently visible with multiple sessions', async (t) => {
  const logs = [];
  t.mock.method(log, 'info', (_message, fields) => logs.push(fields));
  for (const entries of [[], [[botAppId, ref('a:one')], [botAppId, ref('a:two')]]]) {
    await loadRefs(entries);
    const h = sender({ readGates: async () => ({ adminEnabled: false, botEnabled: false }) });
    const result = await sendPresence(h.options, row, () => true);
    assert.equal(result.kind, 'skipped');
    const decision = logs.at(-1);
    assert.deepEqual(decision.reasons, ['admin_disabled', 'bot_disabled',
      ...(entries.length ? [] : ['no_owner_conversation'])]);
    assert.equal(decision.targetResult, entries.length ? 'selected' : 'missing');
    assert.equal(h.continuations, 0);
    assert.equal(h.requests.length, 0);
  }
});

test('missing target still records history and pruning never removes the restart baseline', async (t) => {
  await loadRefs([]);
  const directory = await mkdtemp(join(tmpdir(), 'presence-missing-history-'));
  t.after(() => rm(directory, { recursive: true, force: true }));
  const history = new JsonPresenceHistoryStore(join(directory, 'events.json'));
  let now = 300_001;
  let latest;
  const h = sender({ readGates: async () => ({ adminEnabled: false, botEnabled: false }) });
  const options = {
    startedAt: 0, initial: [], now: () => now,
    save: async event => { await history.append(event); latest = { ...event }; },
    send: (r, current, suppression) => sendPresence(h.options, r, current, suppression),
  };
  const service = new PresenceNotifications(options);
  service.observe(botAppId, true);
  now += 10_000;
  await service.tick();
  assert.equal((await history.list(botAppId, { limit: 25 })).events.length, 1);
  assert.equal(latest.state, 'online');
  assert.equal(h.requests.length, 0);
  service.observe(botAppId, false);
  now += 5_000;
  service.observe(botAppId, true);
  now += 10_000;
  await service.tick();
  assert.equal((await history.list(botAppId, { limit: 25 })).events.length, 1, 'short flap has no event');
  // These synthetic 1970 timestamps expire under both the default and minimum age limits.
  await new Promise(resolve => setTimeout(resolve, 2));
  await history.prune({ retentionDays: 7, maxRecordsPerBot: 100 });
  assert.equal((await history.list(botAppId, { limit: 25 })).events.length, 0);
  assert.equal(latest.state, 'online');
  service.stop();
  const restarted = new PresenceNotifications({ ...options, startedAt: now, initial: [latest] });
  restarted.observe(botAppId, true);
  now += 300_000;
  await restarted.tick();
  assert.equal((await history.list(botAppId, { limit: 25 })).events.length, 0, 'unchanged restart does not fabricate history');
});

for (const gate of ['adminEnabled', 'botEnabled']) {
  test(`${gate} changes cancel only delivery, still resolve targets and never replay`, async (t) => {
    const logs = [];
    t.mock.method(log, 'info', (message, fields) => logs.push({ message, ...fields }));
    t.mock.method(log, 'warn', () => {});
    await loadRefs([[undefined, ref()]]);
    const gates = { adminEnabled: true, botEnabled: true };
    let now = 300_001;
    const saved = [];
    const h = sender({
      readGates: async () => ({ ...gates }),
      response: { status: 503, headers: {}, data: {} },
    });
    const service = new PresenceNotifications({
      startedAt: 0, initial: [], now: () => now, save: async r => saved.push({ ...r }),
      send: (r, current, suppression) => sendPresence(h.options, r, current, suppression),
    });
    service.observe(botAppId, true);
    now += 10_000;
    await service.tick();
    assert.equal(h.requests.length, 1, '503 queued a retry');
    gates[gate] = false;
    service.settingsChanged(gate === 'botEnabled' ? botAppId : undefined);
    now += 10_000;
    await service.tick();
    assert.equal(h.requests.length, 1, 'disabled gate cancelled queued retry');
    service.observe(botAppId, false);
    now += 30_000;
    service.settingsChanged(gate === 'botEnabled' ? botAppId : undefined);
    now += 30_000;
    await service.tick();
    assert.equal(saved.at(-1).state, 'offline', 'settings change did not reset debounce');
    const evaluation = logs.filter(r => r.message === '[presence] delivery evaluated').at(-1);
    assert.equal(evaluation.targetSource, 'legacy');
    assert.equal(evaluation.targetResult, 'selected');
    assert.ok(evaluation.reasons.includes(gate === 'adminEnabled' ? 'admin_disabled' : 'bot_disabled'));
    assert.ok(evaluation.reasons.includes('settings_changed'));
    gates[gate] = true;
    service.settingsChanged(gate === 'botEnabled' ? botAppId : undefined);
    now += 100_000;
    await service.tick();
    assert.equal(h.requests.length, 1, 'reenable never backfills offline');
    service.observe(botAppId, true);
    now += 10_000;
    await service.tick();
    assert.deepEqual(saved.map(r => r.state), ['online', 'offline', 'online']);
    assert.equal(h.requests.length, 2, 'new transition sends with both gates on');
  });

  test(`${gate} disabled immediately before POST prevents all external sending`, async () => {
    await loadRefs([[botAppId, ref()]]);
    const gates = { adminEnabled: true, botEnabled: true };
    const h = sender({
      readGates: async () => ({ ...gates }),
      beforeCallback: () => { gates[gate] = false; },
    });
    assert.equal((await sendPresence(h.options, row, () => true)).kind, 'skipped');
    assert.equal(h.requests.length, 0);
  });
}
