// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { test } from 'node:test';
import { openDb, migrate } from '../dist/db.js';
import { EventsRepo } from '../dist/repo/events.js';
import {
  allowedReviewerModels,
  isAllowedReviewerModel,
  MessageChecks,
  VERIFIED_REVIEWER_MODELS,
} from '../dist/agent/message-checks.js';
import { messageCheckCard } from '../dist/agent/message-check-card.js';
import { patchLocalOverridesMessageChecks, readLocalOverrides } from '../dist/config.js';
import { mountMessageChecks, selectAvailableReviewerModels } from '../src/web/static/message-checks.js';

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

  // 4. Explicit mode=on with retry disabled and verified reviewerModel persists across restart
  await checks.configure({ mode: 'on', retryRejectedOutput: false, reviewerModel: 'gpt-6.1-sol' }, true);
  checks = await reload();
  assert.equal(checks.status().mode, 'on');
  assert.equal(checks.status().retryRejectedOutput, false);
  assert.equal(checks.status().reviewerModel, 'gpt-6.1-sol');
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

test('MessageChecks allowlists verified and current-main Reviewer models, fails closed on unsupported cross-model checks, and allows same-as-business or Mode=Off recovery', async (t) => {
  const db = openDb(':memory:');
  t.after(() => db.close());
  migrate(db);
  const events = new EventsRepo(db);
  let mainModel = 'custom-main-model';
  const saved = [];
  const reviewerCalls = [];
  const stubReviewer = {
    async shutdown() {},
    async check(_req, opts) {
      reviewerCalls.push(opts.model);
      return { verdict: 'pass', code: 'approved', credits: { status: 'unknown' } };
    },
  };

  assert.equal(VERIFIED_REVIEWER_MODELS.length, 14);
  assert.equal(isAllowedReviewerModel('gpt-6.1-sol', mainModel), true);
  assert.equal(isAllowedReviewerModel('custom-main-model', mainModel), true);
  assert.equal(isAllowedReviewerModel('unsupported-model', mainModel), false);
  assert.equal(allowedReviewerModels(mainModel)[0], 'custom-main-model');

  const checks = new MessageChecks(
    events,
    {},
    stubReviewer,
    async (cfg) => { saved.push(cfg); },
    undefined,
    () => true,
    () => mainModel,
  );

  // Reject saving an unverified, non-main Reviewer model.
  await assert.rejects(
    () => checks.configure({ mode: 'on', reviewerModel: 'unsupported-model' }, true),
    /Choose a verified Reviewer model/,
  );

  // Saving the current main model succeeds.
  await checks.configure({ mode: 'on', reviewerModel: 'custom-main-model' }, true);
  assert.equal(checks.status().reviewerModel, 'custom-main-model');
  assert.equal(checks.status().reviewerModelUnsupported, undefined);

  // Changing the bot's main model marks the previously saved model unsupported and holds cross-model replies without invoking the Reviewer.
  mainModel = 'gpt-6.1-sol';
  assert.equal(checks.status().reviewerModelUnsupported, true);
  events.append({ id: 'ev-cross', conversationId: '19:group@thread.v2', source: 'teams', actorKind: 'bot', kind: 'botReply', text: 'Hello group', raw: {} });
  const crossModel = await checks.check({
    conversationId: '19:group@thread.v2',
    eventId: 'ev-cross',
    text: 'Hello group',
    context: 'ctx',
    businessSessionId: 'sess-1',
    model: 'gpt-6.1-sol',
    legacySession: true,
    source: { sessionId: 'sess-1' },
  });
  assert.equal(crossModel.verdict, 'check_unknown');
  assert.equal(crossModel.code, 'reviewer_model_not_allowed');
  assert.equal(crossModel.publicFailure?.code, 'REVIEW_MODEL_NOT_SUPPORTED');
  assert.equal(reviewerCalls.length, 0, 'Reviewer must not run on unsupported cross-model admission');

  // Same-as-business review still works when the conversation itself runs that concrete model.
  events.append({ id: 'ev-same', conversationId: '19:group@thread.v2', source: 'teams', actorKind: 'bot', kind: 'botReply', text: 'Hello group', raw: {} });
  const sameModel = await checks.check({
    conversationId: '19:group@thread.v2',
    eventId: 'ev-same',
    text: 'Hello group',
    context: 'ctx',
    businessSessionId: 'sess-2',
    model: 'custom-main-model',
    legacySession: true,
    source: { sessionId: 'sess-2' },
  });
  assert.equal(sameModel.verdict, 'pass');
  assert.deepEqual(reviewerCalls, ['custom-main-model']);

  // Switching Mode=Off clears the unsupported saved reviewerModel.
  await checks.configure({ mode: 'off', reviewerModel: 'custom-main-model' }, false);
  assert.equal(checks.status().mode, 'off');
  assert.equal(checks.status().reviewerModel, undefined);
  assert.equal(checks.status().reviewerModelUnsupported, undefined);
  assert.equal(saved.at(-1).reviewerModel, undefined);
});

test('selectAvailableReviewerModels intersects Copilot catalog with allowlist and prioritizes current main model', () => {
  const catalog = [
    { id: 'auto', name: 'Auto' },
    { id: 'fusion', name: 'Fusion' },
    { id: 'unverified-model', name: 'Unverified' },
    { id: 'gpt-6.1-sol', name: 'GPT-6.1 Sol' },
    { id: 'custom-main', name: 'Custom Main' },
  ];
  const allowed = ['custom-main', 'gpt-6.1-sol', 'not-on-account'];
  const selected = selectAvailableReviewerModels(catalog, allowed, 'custom-main');
  assert.deepEqual(selected.map(m => m.id), ['custom-main', 'gpt-6.1-sol']);
});
