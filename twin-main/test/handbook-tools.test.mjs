// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { readdirSync, readFileSync } from 'node:fs';
import { join } from 'node:path';
import test from 'node:test';
import { createServer } from 'node:http';
import { RelayClient as Inner } from '../dist/relay/client.js';
import { RelayClient } from '../dist/relay-client.js';
import { BUILTIN_SKILLS_DIR, buildHandbookTools, mergeSkillDirectories } from '../dist/agent/handbook-tools.js';

const revision = 'a'.repeat(64);
const invocation = { toolName: 'get_twin_handbook', toolCallId: 'handbook-test', sessionId: 'handbook-test' };
const chapter = (slug, props = {}) => ({ slug, title: `Chapter ${slug}`, summary: 'Memory and tools', ...props });
async function fixture(t) {
  const chapters = Array.from({ length: 7 }, (_, i) => chapter(`c${i}`));
  const requests = [];
  const state = { status: 200, body: undefined, location: undefined, tokenReads: 0, authError: undefined };
  const server = createServer((req, res) => {
    requests.push({ path: req.url, authorization: req.headers.authorization });
    const slug = new URL(req.url, 'http://localhost').pathname.split('/')[3];
    const body = slug
      ? { ok: true, revision, chapter: { ...chapter(slug), html: '<p>Complete <strong>guide</strong>.</p>' } }
      : { ok: true, revision, chapters };
    res.writeHead(state.status, { 'Content-Type': 'application/json', ...(state.location ? { Location: state.location } : {}) });
    res.end(typeof state.body === 'string' ? state.body : JSON.stringify(state.body ?? body));
  });
  await new Promise(resolve => server.listen(0, '127.0.0.1', resolve));
  t.after(() => new Promise(resolve => { server.closeAllConnections(); server.close(resolve); }));
  const base = `http://127.0.0.1:${server.address().port}`;
  const inner = new Inner({ relayUrl: base.replace('http:', 'ws:'), botAppId: 'fixture', pkce: {
    ensureToken: async () => {
      state.tokenReads++;
      if (state.authError) throw state.authError;
      return { accessToken: 'handbook-fixture-token', expiresAt: Date.now() + 60_000 };
    },
  } });
  const relay = new RelayClient({ inner, log() {} });
  const [tool] = buildHandbookTools({ conversationId: 'fixture', readHandbook: slug => relay.readHandbook(slug) });
  const invoke = async args => {
    const result = await tool.handler(args, invocation);
    return { type: result.resultType, ...JSON.parse(result.textResultForLlm) };
  };
  return { chapters, requests, state, base, invoke, relay };
}

test('independent Handbook contents preserve order, paginate and read a complete chapter without dates', async t => {
  const f = await fixture(t);
  const first = await f.invoke({});
  assert.equal(first.type, 'success');
  assert.equal(first.source, 'active-handbook');
  assert.equal(first.revision, revision);
  assert.deepEqual(first.chapters.map(c => c.slug), ['c0', 'c1', 'c2', 'c3', 'c4']);
  assert.equal(first.nextOffset, 5);
  assert.equal(first.chapters[0].url, `${f.base}/portal/guides/c0`);
  assert.deepEqual((await f.invoke({ offset: first.nextOffset })).chapters.map(c => c.slug), ['c5', 'c6']);
  const full = await f.invoke({ slug: 'c0' });
  assert.equal(full.chapter.html, '<p>Complete <strong>guide</strong>.</p>');
  assert.equal(full.chapter.format, 'html');
  assert.equal(full.chapter.url, `${f.base}/portal/guides/c0`);
  assert.equal(full.chapter.updatedAt, undefined);
  assert.equal(full.chapter.createdAt, undefined);
  f.chapters.unshift(chapter('new-active'));
  assert.equal((await f.invoke({})).chapters[0].slug, 'new-active');
  assert.ok(f.requests.every(req => req.path.startsWith('/portal/guides')
    && req.path.endsWith('?format=json') && req.authorization === 'Bearer handbook-fixture-token'));
});

test('Handbook search is case-insensitive over titles and summaries', async t => {
  const f = await fixture(t);
  f.chapters[0].title = 'Schedules';
  f.chapters[0].summary = 'A recurring digest';
  assert.deepEqual((await f.invoke({ query: ' DIGEST ' })).chapters.map(c => c.slug), ['c0']);
  assert.deepEqual((await f.invoke({ query: 'schedule' })).chapters.map(c => c.slug), ['c0']);
  assert.deepEqual((await f.invoke({ query: 'unrelated' })).chapters, []);
});

test('invalid Handbook reads fail before auth and cannot request arbitrary paths or combine a slug with search', async t => {
  const f = await fixture(t);
  for (const args of [
    { slug: '../secret' }, { slug: 'a/b' }, { slug: 'a?format=html' }, { slug: 'a'.repeat(121) },
    { slug: 'c0', query: 'memory' }, { slug: 'c0', offset: 0 }, { query: ' ' },
    { offset: -1 }, { offset: 0.1 }, { url: 'https://other.invalid' },
  ]) assert.equal((await f.invoke(args)).error, 'INVALID_ARGUMENTS');
  assert.equal(f.state.tokenReads, 0);
  assert.deepEqual(f.requests, []);
});

test('Handbook errors, old-server 404s, malformed payloads and redirects never fall back to Notes', async t => {
  const f = await fixture(t);
  for (const status of [401, 403, 404, 503]) {
    f.state.status = status;
    const failure = await f.invoke({});
    assert.equal(failure.error, 'HANDBOOK_READ_FAILED');
    assert.match(failure.message, new RegExp(`HTTP ${status}`));
  }
  f.state.status = 200;
  for (const body of ['<html>Sign in</html>', { ok: true }, { ok: true, revision: 'invalid', chapters: [] }]) {
    f.state.body = body;
    assert.equal((await f.invoke({})).error, 'HANDBOOK_READ_FAILED');
  }
  f.state.body = { ok: true, revision, chapter: { ...chapter('other'), html: '<p>Other chapter</p>' } };
  assert.equal((await f.invoke({ slug: 'c0' })).error, 'CHAPTER_MISMATCH');
  f.state.status = 302;
  f.state.location = '/portal/other?format=json';
  assert.equal((await f.invoke({})).error, 'HANDBOOK_READ_FAILED');
  assert.ok(f.requests.every(req => req.path.startsWith('/portal/guides')));
  const before = f.requests.length;
  f.state.authError = new Error('Normal browser sign-in required');
  assert.equal((await f.invoke({})).error, 'HANDBOOK_READ_FAILED');
  assert.equal(f.requests.length, before);
});

test('bundled local Handbook reader serves version-matched Markdown offline with optional Portal links', async () => {
  const [withPortal] = buildHandbookTools({
    conversationId: 'local-conv',
    portalBaseUrl: 'https://relay.example/portal',
  });
  const call = async (tool, args) => {
    const res = await tool.handler(args, invocation);
    return { type: res.resultType, ...JSON.parse(res.textResultForLlm) };
  };

  const list = await call(withPortal, {});
  assert.equal(list.type, 'success');
  assert.equal(list.source, 'bundled-handbook');
  assert.match(list.revision, /^[a-f0-9]{64}$/);
  assert.equal(list.chapters.length, 5);
  assert.equal(list.chapters[0].url, `https://relay.example/portal/guides/${list.chapters[0].slug}`);

  const search = await call(withPortal, { query: 'feature' });
  assert.ok(search.chapters.some(c => c.slug === 'feature-guide'));

  const chapter = await call(withPortal, { slug: 'updates-and-maintenance' });
  assert.equal(chapter.type, 'success');
  assert.equal(chapter.source, 'bundled-handbook');
  assert.equal(chapter.chapter.format, 'markdown');
  assert.equal(chapter.chapter.url, 'https://relay.example/portal/guides/updates-and-maintenance');
  assert.match(chapter.chapter.markdown, /24\+ hours/);
  assert.equal(chapter.chapter.updatedAt, undefined);

  // Offline without portalBaseUrl omits URLs cleanly.
  const [offline] = buildHandbookTools({ conversationId: 'offline-conv' });
  const offlineChapter = await call(offline, { slug: 'feature-guide' });
  assert.equal(offlineChapter.type, 'success');
  assert.equal(offlineChapter.chapter.url, undefined);
  assert.equal(offlineChapter.chapter.format, 'markdown');

  // Unknown slug fails cleanly; invalid paths fail before reading disk.
  assert.equal((await call(offline, { slug: 'does-not-exist' })).error, 'HANDBOOK_READ_FAILED');
  assert.equal((await call(offline, { slug: '../contents' })).error, 'INVALID_ARGUMENTS');

  // Built skill directory contains SKILL.md and references/*.md for bundled chapters.
  const skillDir = join(BUILTIN_SKILLS_DIR, 'twin-handbook');
  assert.deepEqual(readdirSync(skillDir).sort(), ['SKILL.md', 'references']);
  const refFiles = readdirSync(join(skillDir, 'references')).sort();
  assert.ok(refFiles.includes('feature-guide.md'));
  assert.ok(refFiles.length >= 20);

  // mergeSkillDirectories prepends built-in skills root without duplicates.
  assert.deepEqual(mergeSkillDirectories(BUILTIN_SKILLS_DIR, [BUILTIN_SKILLS_DIR, 'C:\\custom-skills']),
    [BUILTIN_SKILLS_DIR, 'C:\\custom-skills']);
});
