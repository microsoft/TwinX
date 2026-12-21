// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { randomUUID } from 'node:crypto';
import { Readable } from 'node:stream';
import { mkdtemp, rm } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { execFileSync } from 'node:child_process';
import test from 'node:test';
import { build } from 'esbuild';
import axios, { AxiosError } from 'axios';
import { Activity } from '@microsoft/agents-activity';
import { ConnectorClient, MsalTokenProvider } from '@microsoft/agents-hosting';
import { connectorFallbackUrls, installConnectorFallback } from '../dist/relay/connector-fallback.js';
import { buildTeamsLayer } from '../dist/relay/teams.js';
import { log } from '../dist/shared/log.js';

const tenantId = 'aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa';
const botAppId = 'bbbbbbbb-bbbb-4bbb-8bbb-bbbbbbbbbbbb';
const baseURL = `https://smba.trafficmanager.net/apac/${tenantId}/`;
const path = 'v3/conversations/a%3Atest/activities/123';
const context = { botAppId, tenantId, conversationId: 'a:test' };

function transport(statuses, calls) {
  return async config => {
    calls.push({ url: axios.getUri(config), data: config.data,
      authorization: config.headers.get('Authorization'), timeout: config.timeout,
      maxRedirects: config.maxRedirects, method: config.method });
    const status = statuses[Math.min(calls.length - 1, statuses.length - 1)];
    if (status instanceof Error) throw status;
    const response = { status, statusText: String(status), config,
      headers: { 'x-ms-request-id': `upstream-${calls.length}` },
      data: JSON.stringify(status === 201 ? { id: 'teams-result-1' } : { message: 'test error' }) };
    if (config.validateStatus && !config.validateStatus(status)) {
      throw new AxiosError(`HTTP ${status}`, AxiosError.ERR_BAD_RESPONSE, config, undefined, response);
    }
    return response;
  };
}

function fixture(statuses, options = {}, readEnabled = async () => true, identity = { ...context, botAppId: randomUUID() }) {
  const calls = [];
  const client = axios.create({ baseURL, adapter: transport(statuses, calls),
    headers: { Authorization: 'Bearer fake-test-token' }, ...options });
  installConnectorFallback(client, identity, readEnabled);
  return { client, calls, identity };
}

test('fallback prefers pilot1, excludes EMEA targets, and preserves original EMEA support', () => {
  const originals = [
    ['smba.trafficmanager.net', 'amer'], ['smba.trafficmanager.net', 'apac'],
    ['smba.trafficmanager.net', 'emea'], ['pilot1.botapi.skype.com', 'amer'],
  ];
  const targets = [
    ['pilot1.botapi.skype.com', 'amer'],
    ['smba.trafficmanager.net', 'apac'],
    ['smba.trafficmanager.net', 'amer'],
  ];
  for (const [host, region] of originals) {
    const original = `https://${host}/${region}/${tenantId}/${path}?page=2`;
    const urls = connectorFallbackUrls(original, tenantId);
    assert.deepEqual(urls, targets.filter(([h, r]) => h !== host || r !== region)
      .map(([h, r]) => `https://${h}/${r}/${tenantId}/${path}?page=2`));
    assert.equal(new Set([original, ...urls]).size, urls.length + 1);
    for (const candidate of urls) {
      const url = new URL(candidate);
      assert.equal(url.pathname.split(`/${tenantId}/`)[1], path);
      assert.equal(url.search, '?page=2');
      assert.ok(targets.some(([h, r]) => url.hostname === h && url.pathname.startsWith(`/${r}/`)));
      assert.notEqual(url.pathname.split('/')[1], 'emea');
    }
  }
  for (const invalid of [
    'invalid', baseURL.replace('https:', 'http:') + path,
    baseURL.replace('smba.trafficmanager.net', 'smba.trafficmanager.net.evil.test') + path,
    baseURL.replace('https://', 'https://user:password@') + path,
    baseURL.replace('/apac/', ':8443/apac/') + path,
    baseURL + path + '#fragment', baseURL.replace(tenantId, botAppId) + path,
    baseURL.replace('/apac/', '/teams/') + path,
    baseURL.replace('smba.trafficmanager.net', 'pilot1.botapi.skype.com') + path,
  ]) assert.deepEqual(connectorFallbackUrls(invalid, tenantId), []);
});

test('success does not retry; a 401 retries once with identical auth and serialized body', async t => {
  const entries = [];
  for (const level of ['info', 'warn']) t.mock.method(log, level, (_message, fields) => entries.push(fields));
  const { client, calls } = fixture([401, 201]);
  installConnectorFallback(client, context, async () => true);
  const body = { type: 'message', text: 'do not log this text', replyToId: '123' };
  const result = await client.post(path, body);
  assert.equal(result.data.id, 'teams-result-1');
  assert.equal(calls.length, 2);
  assert.equal(calls[0].data, calls[1].data);
  assert.equal(calls[0].authorization, calls[1].authorization);
  assert.equal(calls[1].url, `https://pilot1.botapi.skype.com/amer/${tenantId}/${path}`);
  assert.equal(calls[1].maxRedirects, 0);
  assert.ok(calls[1].timeout > 0 && calls[1].timeout <= 15_000);
  assert.ok(entries.some(e => e.messageId === 'teams-result-1' && e.responseRequestId === 'upstream-2'));
  assert.doesNotMatch(JSON.stringify(entries), /fake-test-token|do not log this text/);
  const healthy = fixture([201]);
  await healthy.client.post(path, body);
  assert.equal(healthy.calls.length, 1);
});

test('exhausted fallback tries each candidate once and preserves rejected/resolved 401 semantics', async () => {
  const failed = fixture([401]);
  await assert.rejects(failed.client.post(path, { type: 'message' }), error => error.response?.status === 401);
  assert.equal(failed.calls.length, 3);
  assert.equal(new Set(failed.calls.map(c => c.url)).size, 3);
  const resolved = fixture([401], { validateStatus: () => true });
  const response = await resolved.client.get('v3/conversations/a%3Atest/members');
  assert.equal(response.status, 401);
  assert.equal(resolved.calls.length, 3);
});

test('non-401 errors and ambiguous transport outcomes stop without trying the next endpoint', async () => {
  for (const status of [400, 403, 404, 429, 500, new AxiosError('timeout', 'ECONNABORTED')]) {
    const first = fixture([status]);
    await assert.rejects(first.client.post(path, { type: 'message' }));
    assert.equal(first.calls.length, 1);
    const later = fixture([401, status, 201]);
    await assert.rejects(later.client.post(path, { type: 'message' }));
    assert.equal(later.calls.length, 2);
  }
  const resolved = fixture([401, 403, 201], { validateStatus: () => true });
  assert.equal((await resolved.client.post(path, {})).status, 403);
  assert.equal(resolved.calls.length, 2);
});

test('fallback stops on deadline and does not replay streams or untrusted URLs', async t => {
  t.mock.timers.enable({ apis: ['Date'], now: 100_000 });
  const calls = [];
  const fake = transport([401], calls);
  const client = axios.create({ baseURL, adapter: async config => {
    if (calls.length) t.mock.timers.tick(15_000);
    return fake(config);
  } });
  installConnectorFallback(client, context, async () => true);
  await assert.rejects(client.post(path, {}), error => error.response?.status === 401);
  assert.equal(calls.length, 2);
  const stream = fixture([401, 201]);
  await assert.rejects(stream.client.post(path, Readable.from(['hello'])));
  assert.equal(stream.calls.length, 1);
  const untrusted = fixture([401, 201], { baseURL: 'https://example.test/' });
  await assert.rejects(untrusted.client.post(path, {}));
  assert.equal(untrusted.calls.length, 1);
});

test('SDK middleware applies the instance-wide flag to every bot and direct Connector operations', async t => {
  t.mock.method(MsalTokenProvider.prototype, 'getAccessToken', async () => 'fake-test-token');
  const create = ConnectorClient.createClientWithToken.bind(ConnectorClient);
  const calls = [];
  t.mock.method(ConnectorClient, 'createClientWithToken', (...args) => {
    const client = create(...args);
    const attempts = [];
    client.axiosInstance.defaults.adapter = config => transport([
      axios.getUri(config).startsWith('https://pilot1.botapi.skype.com/') ? 201 : 401,
    ], attempts)(config);
    calls.push(attempts);
    return client;
  });
  const bots = [botAppId, 'cccccccc-cccc-4ccc-8ccc-cccccccccccc'].map(id => ({ botAppId: id }));
  const ref = {
    channelId: 'msteams', serviceUrl: baseURL, activityId: '123',
    agent: { id: `28:${botAppId}` }, user: { id: 'user' },
    conversation: { id: 'a:test', conversationType: 'personal', tenantId },
  };
  const off = buildTeamsLayer(bots, tenantId);
  await assert.rejects(off.adapters.get(botAppId).continueConversation(botAppId, ref, async ctx => {
    await ctx.sendActivity(Activity.fromObject({ type: 'message', text: 'hello' }));
  }));
  assert.equal(calls[0].length, 1);
  const on = buildTeamsLayer(bots, tenantId, undefined, async () => true);
  for (const bot of bots) {
    const adapter = on.adapters.get(bot.botAppId);
    await adapter.continueConversation(bot.botAppId, { ...ref, agent: { id: `28:${bot.botAppId}` } }, async ctx => {
      const result = await ctx.sendActivity(Activity.fromObject({ type: 'message', text: 'hello' }));
      assert.equal(result.id, 'teams-result-1');
    });
    assert.equal(calls.at(-1).length, 2);
  }
  const adapter = on.adapters.get(botAppId);
  await adapter.continueConversation(botAppId, ref, async ctx => {
    const result = await ctx.sendActivity(Activity.fromObject({ type: 'message', text: 'reuse cached route' }));
    assert.equal(result.id, 'teams-result-1');
  });
  assert.equal(calls.at(-1).length, 1, 'a fresh SDK Connector client reuses the same bot route');
  assert.ok(calls.at(-1)[0].url.startsWith('https://pilot1.botapi.skype.com/'));
  await adapter.continueConversation(botAppId, ref, async ctx => {
    const connector = ctx.turnState.get(adapter.ConnectorClientKey);
    const response = await connector.axiosInstance.post('v3/conversations/a:test/activities?directProbe=1',
      JSON.stringify({ type: 'message', text: 'direct notification' }), { validateStatus: () => true });
    assert.equal(response.status, 201);
  });
  assert.equal(calls.at(-1).length, 2);
});

test('an existing Connector client sees off/on/off without reinstalling the hook', async () => {
  let enabled = false;
  const { client, calls } = fixture([401], {}, async () => enabled);
  const request = () => assert.rejects(client.post(path, {}), err => err.response?.status === 401);
  await request();
  assert.equal(calls.length, 1);
  enabled = true;
  await request();
  assert.equal(calls.length, 4);
  enabled = false;
  await request();
  assert.equal(calls.length, 5);
});

test('disabling between fallback attempts stops the current retry chain', async () => {
  let reads = 0;
  const { client, calls } = fixture([401], {}, async () => ++reads === 1);
  await assert.rejects(client.post(path, {}), err => err.response?.status === 401);
  assert.equal(calls.length, 2);
  assert.equal(reads, 2);
});

test('unavailable settings never use a cached enabled value and report the read error', async t => {
  const warnings = [];
  t.mock.method(log, 'warn', (message, fields) => warnings.push({ message, fields }));
  const { client, calls } = fixture([401], {}, async () => { throw new Error('settings unavailable'); });
  await assert.rejects(client.post(path, {}), err => err.response?.status === 401);
  assert.equal(calls.length, 1);
  assert.ok(warnings.some(e => e.message === '[connector-fallback] setting unavailable'
    && e.fields.error === 'settings unavailable'));
  const healthy = fixture([201], {}, async () => { assert.fail('Healthy sends must not read settings'); });
  await healthy.client.post(path, {});
  assert.equal(healthy.calls.length, 1);
});

test('cache hits skip the original, preserve request bytes, and expire at exactly five minutes without renewal', async t => {
  t.mock.timers.enable({ apis: ['Date'], now: 1_000_000 });
  const { client, calls } = fixture([401, 201]);
  await client.post(path, { text: 'first' });
  const successfulUrl = calls[1].url;
  t.mock.timers.tick(299_999);
  const result = await client.post(path, { text: 'different body' });
  assert.equal(result.data.id, 'teams-result-1');
  assert.equal(calls.length, 3);
  assert.equal(calls[2].url, successfulUrl);
  assert.equal(calls[2].data, JSON.stringify({ text: 'different body' }));
  assert.equal(calls[2].authorization, calls[0].authorization);
  assert.equal(calls[2].maxRedirects, 0);
  t.mock.timers.tick(1);
  await client.post(path, {});
  assert.equal(calls.length, 4);
  assert.equal(calls[3].url, baseURL + path);
  await client.post(path, {});
  assert.equal(calls.at(-1).url, baseURL + path, 'an original success does not create a cache entry');
});

test('only a cached 401 invalidates and restarts original then the full normal fallback list', async () => {
  for (const options of [{}, { validateStatus: () => true }]) {
    const { client, calls } = fixture([401, 201, 401, 401, 401, 201, 201], options);
    await client.post(path, {});
    const pilot = calls[1].url;
    const recovered = await client.post(path, {});
    assert.equal(recovered.status, 201);
    assert.deepEqual(calls.slice(2).map(c => c.url), [
      pilot, baseURL + path, pilot, `https://smba.trafficmanager.net/amer/${tenantId}/${path}`,
    ]);
    await client.post(path, {});
    assert.equal(calls.length, 7);
    assert.equal(calls[6].url, calls[5].url, 'learn the newly successful endpoint');
  }
  const { client, calls } = fixture([401, 201, 401, 201]);
  await client.post(path, {});
  await client.post(path, {});
  await client.post(path, {});
  assert.deepEqual(calls.slice(2).map(c => c.url), [calls[1].url, baseURL + path, baseURL + path]);
});

test('non-401 cached failures retain the route and never restart the original request', async t => {
  t.mock.method(log, 'warn', () => {});
  for (const status of [400, 403, 404, 429, 500, new AxiosError('timeout', 'ECONNABORTED'), new AxiosError('network', 'ERR_NETWORK')]) {
    const { client, calls } = fixture([401, 201, status, 201]);
    await client.post(path, {});
    await assert.rejects(client.post(path, {}));
    assert.equal(calls.length, 3);
    assert.equal(calls[2].url, calls[1].url);
    await client.post(path, {});
    assert.equal(calls.length, 4);
    assert.equal(calls[3].url, calls[1].url);
  }
  const resolved = fixture([401, 201, 400, 201], { validateStatus: () => true });
  await resolved.client.post(path, {});
  assert.equal((await resolved.client.post(path, {})).status, 400);
  await resolved.client.post(path, {});
  assert.equal(resolved.calls.length, 4);
  assert.equal(resolved.calls[3].url, resolved.calls[1].url);
});

test('learned routes are isolated by bot, tenant and full original URL, not Axios instance', async () => {
  const first = fixture([401, 201]);
  await first.client.post(path, {});
  const sameBot = fixture([201], {}, undefined, first.identity);
  await sameBot.client.post(path, {});
  assert.equal(sameBot.calls[0].url, first.calls[1].url);
  const otherBot = fixture([201]);
  await otherBot.client.post(path, {});
  assert.equal(otherBot.calls[0].url, baseURL + path);
  const otherTenant = fixture([201], {}, undefined, { ...first.identity, tenantId: botAppId });
  await otherTenant.client.post(path, {});
  assert.equal(otherTenant.calls[0].url, baseURL + path);
  for (const different of [path + '?page=2', path.replace('/123', '/456'), path.replace('a%3Atest', 'a%3Aother')]) {
    await sameBot.client.post(different, {});
    assert.equal(sameBot.calls.at(-1).url, baseURL + different);
  }
});

test('the current admin gate and replayability rules apply before using a learned route', async t => {
  t.mock.method(log, 'warn', () => {});
  let gate = true;
  const { client, calls } = fixture([401, 201], {}, async () => {
    if (gate instanceof Error) throw gate;
    return gate;
  });
  await client.post(path, {});
  gate = false;
  await client.post(path, {});
  assert.equal(calls[2].url, baseURL + path);
  gate = new Error('settings unavailable');
  await client.post(path, {});
  assert.equal(calls[3].url, baseURL + path);
  gate = true;
  await client.post(path, Readable.from(['stream']));
  assert.equal(calls[4].url, baseURL + path);
  await client.post(path, {});
  assert.equal(calls[5].url, calls[1].url);
});

test('an older cached 401 cannot discard a concurrently learned route', async () => {
  const first = fixture([401, 201]);
  await first.client.post(path, {});
  const pending = Promise.withResolvers();
  const entered = Promise.withResolvers();
  const oldCalls = [];
  const original = transport([401, 201], oldCalls);
  const old = fixture([], { adapter: async config => {
    if (!oldCalls.length) { entered.resolve(); await pending.promise; }
    return original(config);
  } }, undefined, first.identity);
  const oldRequest = old.client.post(path, {});
  await entered.promise;
  const newer = fixture([401, 401, 401, 201], {}, undefined, first.identity);
  await newer.client.post(path, {});
  const newlyLearned = newer.calls.at(-1).url;
  pending.resolve();
  await oldRequest;
  const latest = fixture([201], {}, undefined, first.identity);
  await latest.client.post(path, {});
  assert.equal(latest.calls[0].url, newlyLearned);
});

test('fallback can load from the node_modules-free relay bundle', async t => {
  const dir = await mkdtemp(join(tmpdir(), 'connector-fallback-bundle-'));
  t.after(() => rm(dir, { recursive: true, force: true }));
  const outfile = join(dir, 'fallback.mjs');
  await build({
    entryPoints: [fileURLToPath(new URL('../dist/relay/connector-fallback.js', import.meta.url))],
    outfile, bundle: true, platform: 'node', format: 'esm',
    banner: { js: 'import { createRequire } from \"node:module\"; const require = createRequire(import.meta.url);' },
  });
  const code = `const m = await import(${JSON.stringify(pathToFileURL(outfile).href)});`
    + `if (m.connectorFallbackUrls(${JSON.stringify(baseURL + path)}, ${JSON.stringify(tenantId)}).length !== 2) process.exit(1);`;
  execFileSync(process.execPath, ['--input-type=module', '-e', code], { stdio: 'pipe' });
});
