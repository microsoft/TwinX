// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { openDb, migrate } from '../dist/db.js';
import { EventsRepo } from '../dist/repo/events.js';
import { MessageChecks } from '../dist/agent/message-checks.js';
import { messageCheckCard } from '../dist/agent/message-check-card.js';
import { patchLocalOverridesMessageChecks, readLocalOverrides } from '../dist/config.js';
import { mountMessageChecks } from '../src/web/static/message-checks.js';

const noopReviewer = {
  async shutdown() {},
  async check() { throw new Error('unused'); },
};

function pathsIn(dir) {
  return {
    dataDir: dir,
    configPath: join(dir, 'config.json'),
    overridesPath: join(dir, 'local-overrides.json'),
    tokenCachePath: join(dir, 'token-cache.json'),
  };
}

test('MessageChecks defaults to mode=on with retryRejectedOutput=true on fresh instances without persisting consent', (t) => {
  const db = openDb(':memory:');
  t.after(() => db.close());
  migrate(db);
  const events = new EventsRepo(db);
  const saved = [];

  const checks = new MessageChecks(events, {}, noopReviewer, async (cfg) => { saved.push(cfg); });
  const status = checks.status();
  assert.equal(status.mode, 'on');
  assert.equal(status.retryRejectedOutput, true);
  assert.equal(status.costConsent, undefined);
  assert.equal(checks.enabled('19:group@thread.v2', false), true);
  assert.equal(saved.length, 0);
});

test('explicit MessageChecks overrides (off, per-conv, retry=false, reviewerModel) persist across restarts', async (t) => {
  const db = openDb(':memory:');
  t.after(() => db.close());
  migrate(db);
  const events = new EventsRepo(db);
  const dir = mkdtempSync(join(tmpdir(), 'twinx-mc-defaults-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const paths = pathsIn(dir);

  const persist = async (cfg) => { await patchLocalOverridesMessageChecks(paths, cfg); };
  const reload = async () => new MessageChecks(
    events,
    (await readLocalOverrides(paths, true))?.messageChecks ?? {},
    noopReviewer,
    persist,
  );

  // 1. Fresh boot defaults ON + retry
  let checks = await reload();
  assert.equal(checks.status().mode, 'on');
  assert.equal(checks.status().retryRejectedOutput, true);

  // 2. Explicit Off persists across restart without re-triggering default-on
  await checks.configure({ mode: 'off' }, false);
  checks = await reload();
  assert.equal(checks.status().mode, 'off');
  assert.equal(checks.status().retryRejectedOutput, undefined);
  assert.equal(checks.status().defaultedFromDogfood, undefined);
  assert.equal(checks.enabled('19:group@thread.v2', true), false);

  // 3. Explicit per-conv persists across restart without enabling retry
  await checks.configure({ mode: 'per-conv' }, true);
  checks = await reload();
  assert.equal(checks.status().mode, 'per-conv');
  assert.equal(checks.status().retryRejectedOutput, undefined);
  assert.equal(checks.enabled('19:group@thread.v2', false), false);
  assert.equal(checks.enabled('19:group@thread.v2', true), true);

  // 4. Explicit mode=on with retry disabled and custom reviewerModel persists across restart
  await checks.configure({ mode: 'on', retryRejectedOutput: false, reviewerModel: 'gpt-5' }, true);
  checks = await reload();
  assert.equal(checks.status().mode, 'on');
  assert.equal(checks.status().retryRejectedOutput, false);
  assert.equal(checks.status().reviewerModel, 'gpt-5');
  assert.equal(checks.status().defaultedFromDogfood, undefined);
});

test('mountMessageChecks renders product-default copy without Preview-channel wording', async () => {
  const prevDocument = globalThis.document;
  const prevNode = globalThis.Node;
  class FakeNode {}
  function makeNode(tag) {
    const attrs = new Map();
    return Object.assign(new FakeNode(), {
      tagName: String(tag).toUpperCase(),
      children: [],
      attrs,
      value: '',
      checked: false,
      disabled: false,
      textContent: '',
      setAttribute(k, v) { attrs.set(k, String(v)); },
      getAttribute(k) { return attrs.get(k) ?? null; },
      removeAttribute(k) { attrs.delete(k); },
      appendChild(c) { this.children.push(c); return c; },
      append(...items) { this.children.push(...items); },
      replaceChildren(...items) { this.children = [...items]; },
      addEventListener() {},
    });
  }
  const textOf = (n) => {
    if (typeof n === 'string') return n;
    if (!n) return '';
    if (n.nodeValue !== undefined) return String(n.nodeValue);
    return (n.textContent || '') + (n.children ?? []).map(textOf).join('');
  };
  globalThis.Node = FakeNode;
  globalThis.document = {
    createElement: (tag) => makeNode(tag),
    createTextNode: (v) => Object.assign(new FakeNode(), { nodeValue: String(v) }),
  };
  try {
    const container = makeNode('div');
    let reportedStatus = null;
    await mountMessageChecks(container, {
      get: async (url) => url === '/api/twin/message-checks/status'
        ? { config: { mode: 'on', retryRejectedOutput: true, defaultedFromDogfood: true } }
        : { models: [] },
      put: async () => ({}),
      post: async () => ({}),
      onStatus: (s) => { reportedStatus = s; },
    });
    await new Promise((resolve) => setImmediate(resolve));
    const rendered = textOf(container);
    assert.equal(reportedStatus, 'On');
    assert.match(rendered, /Default settings enable independent review and one retry/);
    assert.doesNotMatch(rendered, /Preview default|channel changes/i);
  } finally {
    globalThis.document = prevDocument;
    globalThis.Node = prevNode;
  }
});

test('messageCheckCard omits Outlook originator on base and owner-detail Teams cards', () => {
  const botAppId = 'bbbbbbbb-bbbb-4bbb-8bbb-bbbbbbbbbbbb';
  const baseCard = messageCheckCard({
    noticeId: 'notice-base',
    summary: 'Draft held for review.',
    botAppId,
    ownerMri: '29:owner',
  });
  assert.equal('originator' in baseCard, false);
  assert.equal(baseCard.refresh?.action?.verb, 'twinMessageCheckView');

  const ownerCard = messageCheckCard({
    noticeId: 'notice-owner',
    summary: 'Draft held for review.',
    botAppId,
    details: { draft: 'Draft text', reason: 'Policy check', status: 'needs_review' },
  });
  assert.equal('originator' in ownerCard, false);
  assert.equal(ownerCard.refresh, undefined);
});
