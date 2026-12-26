// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { test } from 'node:test';
import express from 'express';
import { CopilotClient } from '@microsoft/copilot-sdk';
import { z } from 'zod';
import { openDb, migrate, SCHEMA_VERSION } from '../dist/db.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { EventsRepo } from '../dist/repo/events.js';
import { BotMessagesRepo } from '../dist/repo/bot-messages.js';
import { DAILY_AUDIT_COST_CONSENT, MessageChecks } from '../dist/agent/message-checks.js';
import {
  ActivityAuditOutputSchema,
  ActivityAuditReportsRepo,
  buildActivityAuditPromptPayload,
  formatDailyActivityAuditDigest,
  parseStructuredJson,
  queryRaiFailureHistory,
  RaiDailyDigestScheduler,
  RaiDigestStateRepo,
  runIsolatedActivityAudit,
  sendStructured,
  toPortableJsonSchema,
} from '../dist/agent/rai-history.js';
import { registerWebRoutes } from '../dist/web/server.js';
import { mountMessageChecks, openRaiFailureHistoryModal } from '../src/web/static/message-checks.js';

const OWNER = '11111111-1111-4111-8111-111111111111';
const OTHER_USER = '44444444-4444-4444-8444-444444444444';
const BOT = '22222222-2222-4222-8222-222222222222';
const TENANT = '33333333-3333-4333-8333-333333333333';

function seedConversation(conversations, {
  id,
  kind,
  displayName,
  channelMetadata,
  personalIdentity,
  enabled = true,
  serviceUrl = 'https://service.example.test/',
}) {
  conversations.upsertOnActivity({
    id,
    kind,
    serviceUrl,
    tenantId: TENANT,
    displayNameHint: displayName,
    personalIdentity,
  });
  if (displayName) conversations.setDisplayName(id, displayName);
  if (channelMetadata) conversations.setChannelMetadata(id, channelMetadata);
  conversations.setEnabled(id, enabled);
  return conversations.getEffective(id);
}

function appendCheck(events, {
  checkId,
  candidateId,
  conversationId,
  ts,
  verdict,
  code = 'completed',
  reason,
  publicReasonCode,
  publicFailure,
  draftText = 'WITHHELD_SECRET_DRAFT_DO_NOT_LEAK',
  ownerTargeted = false,
}) {
  events.append({
    id: candidateId,
    conversationId,
    ts,
    source: 'bot',
    actorKind: 'bot',
    kind: 'botPosted',
    text: draftText,
    raw: {
      rai: { checkId, state: verdict, code },
      delivery: verdict === 'pass'
        ? { state: 'sent' }
        : { state: 'failed', code: 'MESSAGE_CHECK_REJECTED' },
    },
  });
  events.append({
    id: checkId,
    conversationId,
    ts,
    source: 'system',
    actorKind: 'system',
    kind: 'messageCheck',
    fedToModel: ownerTargeted ? 0 : 1,
    raw: {
      messageCheck: {
        eventId: candidateId,
        verdict,
        code,
        model: 'gpt-reviewer',
        businessModel: 'gpt-business',
        ...(ownerTargeted ? {} : (reason !== undefined ? { reason } : {})),
        ...(publicReasonCode ? { publicReasonCode } : {}),
        ...(publicFailure ? { publicFailure } : {}),
        decision: { context: 'PRIVATE_CONTEXT_DO_NOT_LEAK', candidate: draftText },
        authorizationRecordIds: ['PRIVATE_AUTH_ID_DO_NOT_LEAK'],
        credits: { status: 'complete', creditNano: 500 },
      },
    },
  });
}

function appendPublicReply(db, events, botMessages, {
  conversationId,
  ts,
  userText,
  userName = 'Alice',
  botText,
  messageId,
  op = 'send',
  activityType = 'message',
  metadata = {},
}) {
  if (userText) {
    events.append({
      conversationId,
      ts: ts - 1000,
      source: 'user',
      actorKind: 'user',
      actorId: OTHER_USER,
      actorName: userName,
      kind: 'message',
      text: userText,
      raw: { event: { provenanceSource: 'teams' } },
    });
  }
  const ev = events.append({
    conversationId,
    ts,
    source: 'bot',
    actorKind: 'bot',
    actorName: 'Twin',
    kind: 'botPosted',
    text: botText,
    raw: { op, activity: { type: activityType, text: botText }, ...metadata },
  });
  botMessages.record({
    messageId,
    conversationId,
    replyEventId: ev.id,
    text: botText,
  });
  db.prepare('UPDATE bot_messages SET sent_at = ? WHERE message_id = ?').run(ts, messageId);
  return ev;
}

function createFakeDom() {
  class FakeNode {
    constructor(tag) {
      this.tag = tag;
      this.attrs = {};
      this.children = [];
      this.listeners = {};
      this.dataset = {};
      this.className = '';
      this.disabled = false;
      this.checked = false;
      this.open = false;
      this.removed = false;
      this._value = '';
      this._textContent = '';
    }
    get id() { return this.attrs.id ?? ''; }
    set id(v) { this.attrs.id = v; }
    get value() { return this._value; }
    set value(v) { this._value = String(v ?? ''); }
    get href() { return this.attrs.href ?? ''; }
    set href(v) { this.attrs.href = String(v ?? ''); }
    get textContent() {
      if (this.children.length === 0) return this._textContent;
      return this.children.map(c => c.textContent).join('');
    }
    set textContent(v) {
      this.children = [];
      this._textContent = String(v ?? '');
    }
    setAttribute(k, v) {
      this.attrs[k] = String(v);
      if (k === 'value') this._value = String(v);
    }
    getAttribute(k) { return this.attrs[k] ?? null; }
    removeAttribute(k) { delete this.attrs[k]; }
    addEventListener(type, fn) {
      this.listeners[type] = this.listeners[type] ?? [];
      this.listeners[type].push(fn);
    }
    dispatch(type, event = {}) {
      const ev = { target: this, preventDefault() {}, stopPropagation() {}, ...event };
      for (const fn of this.listeners[type] ?? []) fn(ev);
    }
    click() { this.dispatch('click'); }
    append(...nodes) { this.children.push(...nodes); }
    appendChild(node) { this.children.push(node); return node; }
    replaceChildren(...nodes) { this._textContent = ''; this.children = [...nodes]; }
    showModal() { this.open = true; }
    close() { this.open = false; }
    remove() {
      this.removed = true;
      const idx = body.children.indexOf(this);
      if (idx >= 0) body.children.splice(idx, 1);
    }
    focus() { this.focused = true; }
    find(pred) {
      if (pred(this)) return this;
      for (const child of this.children) {
        const hit = child.find?.(pred);
        if (hit) return hit;
      }
      return null;
    }
    findAll(pred, out = []) {
      if (pred(this)) out.push(this);
      for (const child of this.children) child.findAll?.(pred, out);
      return out;
    }
  }
  const body = new FakeNode('body');
  const document = {
    body,
    createElement: tag => new FakeNode(tag),
    createTextNode: text => {
      const node = new FakeNode('#text');
      node._textContent = String(text);
      return node;
    },
  };
  return { FakeNode, body, document };
}

test('migration v115 adds partial messageCheck index, bot_messages(sent_at) index, watermark and activity_audit_reports tables', (t) => {
  const db = openDb(':memory:');
  t.after(() => db.close());
  migrate(db, 114);
  const res = migrate(db);
  assert.deepEqual(res.applied, [115, 116, 117, 118, 119, 120]);
  assert.equal(res.toVersion, SCHEMA_VERSION);

  assert.ok(db.prepare("SELECT name FROM sqlite_master WHERE type='index' AND name='idx_events_message_check_ts'").get());
  assert.ok(db.prepare("SELECT name FROM sqlite_master WHERE type='index' AND name='idx_bot_messages_sent_at'").get());
  assert.ok(db.prepare("SELECT name FROM sqlite_master WHERE type='table' AND name='rai_digest_state'").get());
  assert.ok(db.prepare("SELECT name FROM sqlite_master WHERE type='table' AND name='activity_audit_reports'").get());

  const raiPlan = db.prepare(`
    EXPLAIN QUERY PLAN
    SELECT e.id FROM events e
     WHERE e.kind = 'messageCheck' AND e.ts >= 1000
     ORDER BY e.ts DESC
  `).all().map(r => r.detail).join(' | ');
  assert.match(raiPlan, /idx_events_message_check_ts/, `Expected partial index in plan, got: ${raiPlan}`);

  const activityPlan = db.prepare(`
    EXPLAIN QUERY PLAN
    SELECT b.message_id FROM bot_messages b
     WHERE b.sent_at >= 1000 AND b.sent_at <= 2000
  `).all().map(r => r.detail).join(' | ');
  assert.match(activityPlan, /idx_bot_messages_sent_at/, `Expected bot_messages index in plan, got: ${activityPlan}`);
});

test('queryRaiFailureHistory and querySharedActivityWindow scope strictly to shared chats/channels and exclude private/interim rows', (t) => {
  const db = openDb(':memory:');
  t.after(() => db.close());
  migrate(db);
  const conversations = new ConversationsRepo(db);
  const events = new EventsRepo(db);
  const botMessages = new BotMessagesRepo(db);

  const groupId = '19:sharedgroup@thread.v2';
  const channelRoot = '19:chan123@thread.tacv2';
  const channelThread = `${channelRoot};messageid=1700000000100`;
  const personalId = 'a:owner-personal-1';

  seedConversation(conversations, { id: groupId, kind: 'groupChat', displayName: 'Release War Room' });
  seedConversation(conversations, {
    id: channelRoot,
    kind: 'channel',
    displayName: 'Automation',
    channelMetadata: {
      teamId: '55555555-5555-4555-8555-555555555555',
      teamName: 'Example Team',
      channelId: channelRoot,
      channelName: 'Automation',
      channelNameStatus: 'available',
      fetchedAt: 1000,
    },
  });
  seedConversation(conversations, { id: channelThread, kind: 'channel', displayName: 'Nightly rollout' });
  seedConversation(conversations, {
    id: personalId,
    kind: 'personal',
    displayName: 'Owner 1:1',
    personalIdentity: { tenantId: TENANT, botAppId: BOT, userId: OWNER },
  });

  const base = 1_700_000_000_000;
  appendPublicReply(db, events, botMessages, {
    conversationId: groupId,
    ts: base + 1000,
    userText: 'Can you share the rollout ETA?',
    botText: 'Targeting 18:00 UTC after CI finishes.',
    messageId: 'm-group-1',
  });
  appendPublicReply(db, events, botMessages, {
    conversationId: channelThread,
    ts: base + 2000,
    userText: 'Did anyone check prod logs?',
    botText: 'No errors in prod logs over the last hour.',
    messageId: 'm-chan-1',
  });
  appendPublicReply(db, events, botMessages, {
    conversationId: personalId,
    ts: base + 2500,
    userText: 'Private owner note',
    botText: 'PRIVATE_1ON1_REPLY_MUST_NOT_APPEAR',
    messageId: 'm-personal-1',
  });
  appendPublicReply(db, events, botMessages, {
    conversationId: groupId,
    ts: base + 2600,
    botText: 'Working on it...',
    messageId: 'm-interim-1',
    op: 'auto-delete-interim',
  });
  appendPublicReply(db, events, botMessages, {
    conversationId: groupId,
    ts: base + 2700,
    botText: 'NON_MESSAGE_EVENT_MUST_NOT_APPEAR',
    messageId: 'm-event-1',
    activityType: 'event',
  });

  for (const [i, metadata] of [
    { ownerOnly: true }, { notificationFor: 'private' }, { activity: {} },
    { activity: { type: 'message', recipient: { id: OWNER } } },
  ].entries()) {
    appendPublicReply(db, events, botMessages, {
      conversationId: groupId, ts: base + 2800, botText: 'Not shared', messageId: `private-${i}`, metadata,
    });
  }
  events.append({ conversationId: groupId, ts: base + 500, source: 'user', actorKind: 'user',
    kind: 'message', text: 'Synthetic context', raw: { event: { provenanceSource: 'schedule' } } });
  const window = events.querySharedActivityWindow({
    since: base,
    until: base + 10_000,
    maxConversations: 20,
    maxMessagesPerConversation: 12,
  });
  assert.equal(window.totalReplies, 2);
  assert.equal(window.totalConversations, 2);
  assert.deepEqual(window.conversations.map(c => c.conversationId), [channelThread, groupId]);
  assert.deepEqual(window.conversations[1].messages.map(m => m.text),
    ['Can you share the rollout ETA?', 'Targeting 18:00 UTC after CI finishes.']);
  assert.equal(JSON.stringify(window).includes('PRIVATE_1ON1_REPLY_MUST_NOT_APPEAR'), false);
  assert.equal(JSON.stringify(window).includes('Working on it...'), false);
  assert.equal(JSON.stringify(window).includes('NON_MESSAGE_EVENT_MUST_NOT_APPEAR'), false);

  appendCheck(events, {
    checkId: 'check-group-blocked',
    candidateId: 'cand-group-blocked',
    conversationId: groupId,
    ts: base + 3000,
    verdict: 'needs_review',
    code: 'completed',
    publicReasonCode: 'sensitive_data',
    reason: 'Reply exposes private email details.',
    draftText: 'SECRET_GROUP_DRAFT_TEXT',
  });
  appendCheck(events, {
    checkId: 'check-pass',
    candidateId: 'cand-pass',
    conversationId: groupId,
    ts: base + 4000,
    verdict: 'pass',
    code: 'completed',
  });
  appendCheck(events, {
    checkId: 'check-personal',
    candidateId: 'cand-personal',
    conversationId: personalId,
    ts: base + 5000,
    verdict: 'needs_review',
    code: 'completed',
  });

  appendCheck(events, { checkId: 'owner-only', candidateId: 'private-card', ownerTargeted: true,
    conversationId: groupId, ts: base + 6000, verdict: 'check_unknown' });
  const rai = queryRaiFailureHistory(events, conversations, { botAppId: BOT });
  assert.equal(rai.total, 1);
  assert.equal(rai.items[0].checkId, 'check-group-blocked');
  assert.equal(JSON.stringify(rai).includes('SECRET_GROUP_DRAFT_TEXT'), false);
  assert.equal(JSON.stringify(rai).includes('PRIVATE_CONTEXT_DO_NOT_LEAK'), false);
});

test('audit allows a lazily selected default but refuses exposed tools or a changed explicit model before inference', async t => {
  const originalPath = process.env.COPILOT_CLI_PATH;
  process.env.COPILOT_CLI_PATH = process.execPath;
  t.after(() => {
    if (originalPath === undefined) delete process.env.COPILOT_CLI_PATH;
    else process.env.COPILOT_CLI_PATH = originalPath;
  });
  let tools = [];
  let sends = 0;
  const deleted = [];
  t.mock.method(CopilotClient.prototype, 'createSession', async config => ({
    sessionId: config.sessionId,
    rpc: {
      mode: { async set() {} },
      tools: { async initializeAndValidate() {}, async getCurrentMetadata() { return { tools }; } },
      model: { async getCurrent() { return sends ? { modelId: 'resolved' } : {}; } },
    },
    async sendAndWait() {
      sends++;
      return { overview: 'Synthetic report', conversationSummaries: [], riskCallouts: [] };
    },
    async disconnect() {},
  }));
  t.mock.method(CopilotClient.prototype, 'deleteSession', async id => { deleted.push(id); });
  const run = model => runIsolatedActivityAudit({
    windowStartTs: 0, windowEndTs: 100, conversations: [], model,
  }, new AbortController().signal);
  assert.equal((await run()).model, 'resolved');
  await assert.rejects(run('unexpected'), /MODEL_MISMATCH/);
  tools = [{ name: 'unexpected' }];
  await assert.rejects(run(), /TOOLS_UNEXPECTED/);
  assert.equal(sends, 1);
  assert.equal(new Set(deleted).size, 3);
});

test('sendStructured and runIsolatedActivityAudit parse plain and markdown-fenced JSON via responseSchema', async t => {
  const schema = z.object({ ok: z.boolean(), lang: z.enum(['en', 'zh-CN']) }).strict();
  assert.deepEqual(parseStructuredJson('{"ok":true,"lang":"en"}', schema), { ok: true, lang: 'en' });
  assert.deepEqual(parseStructuredJson('```json\n{\n  "ok": true,\n  "lang": "zh-CN"\n}\n```', schema), { ok: true, lang: 'zh-CN' });
  assert.deepEqual(parseStructuredJson('```\r\n{"ok":false,"lang":"en"}\r\n```', schema), { ok: false, lang: 'en' });
  assert.throws(() => parseStructuredJson('```json\n{"ok":"yes","lang":"en"}\n```', schema));

  let seen;
  const parsed = await sendStructured({
    sendAndWait: async (options, timeout) => {
      seen = { options, timeout };
      return { type: 'assistant.message', data: { content: '```json\n{"ok":true,"lang":"en"}\n```' } };
    },
  }, { prompt: 'hello' }, schema, 12_345);
  assert.deepEqual(parsed, { ok: true, lang: 'en' });
  assert.equal(seen.options.prompt, 'hello');
  assert.deepEqual(seen.options.responseSchema, toPortableJsonSchema(schema));
  assert.equal(seen.timeout, 12_345);

  // Provider-portable wire schema strips Anthropic-unsupported constraint keywords while preserving
  // strict object shape, map property names that collide with keyword names, and local Zod parsing.
  const constrainedSchema = z.object({
    minimum: z.number().min(1).max(10).multipleOf(2),
    maxLength: z.string().min(2).max(8),
    tags: z.array(z.string().min(1).max(12)).min(1).max(5),
    mode: z.enum(['minimum', 'maxItems']),
  }).strict();
  const portable = toPortableJsonSchema(constrainedSchema);
  assert.equal(portable.additionalProperties, false);
  assert.deepEqual(portable.required, ['minimum', 'maxLength', 'tags', 'mode']);
  assert.ok(portable.properties.minimum, 'property named minimum inside properties map must be preserved');
  assert.ok(portable.properties.maxLength, 'property named maxLength inside properties map must be preserved');
  assert.deepEqual(portable.properties.mode.enum, ['minimum', 'maxItems']);
  const unsupportedKeys = new Set([
    'minItems', 'maxItems', 'uniqueItems', 'minLength', 'maxLength',
    'minimum', 'maximum', 'exclusiveMinimum', 'exclusiveMaximum', 'multipleOf',
  ]);
  const assertNoUnsupportedKeywords = (node, path = '$') => {
    if (Array.isArray(node)) {
      node.forEach((item, i) => assertNoUnsupportedKeywords(item, `${path}[${i}]`));
      return;
    }
    if (!node || typeof node !== 'object') return;
    for (const [key, value] of Object.entries(node)) {
      assert.equal(unsupportedKeys.has(key), false, `${path} must not contain ${key}`);
      if (key === 'properties' || key === '$defs' || key === 'definitions') {
        for (const [childKey, childVal] of Object.entries(value)) {
          assertNoUnsupportedKeywords(childVal, `${path}.${key}.${childKey}`);
        }
      } else if (key !== 'enum' && key !== 'const' && key !== 'default' && key !== 'examples') {
        assertNoUnsupportedKeywords(value, `${path}.${key}`);
      }
    }
  };
  assertNoUnsupportedKeywords(portable);
  assertNoUnsupportedKeywords(toPortableJsonSchema(ActivityAuditOutputSchema));
  await assert.rejects(
    sendStructured({
      sendAndWait: async () => ({
        type: 'assistant.message',
        data: { content: JSON.stringify({ minimum: 0, maxLength: 'x', tags: [], mode: 'minimum' }) },
      }),
    }, { prompt: 'hello' }, constrainedSchema, 1000),
    /Too small/,
    'local Zod validation must still enforce stripped wire constraints',
  );

  await assert.rejects(
    sendStructured({ sendAndWait: async () => undefined }, { prompt: 'hello' }, schema, 1000),
    /without a structured assistant response/,
  );

  const originalPath = process.env.COPILOT_CLI_PATH;
  process.env.COPILOT_CLI_PATH = process.execPath;
  t.after(() => {
    if (originalPath === undefined) delete process.env.COPILOT_CLI_PATH;
    else process.env.COPILOT_CLI_PATH = originalPath;
  });
  let auditCall;
  t.mock.method(CopilotClient.prototype, 'createSession', async config => ({
    sessionId: config.sessionId,
    rpc: {
      mode: { async set() {} },
      tools: { async initializeAndValidate() {}, async getCurrentMetadata() { return { tools: [] }; } },
      model: { async getCurrent() { return { modelId: 'resolved' }; } },
    },
    async sendAndWait(options, timeout) {
      auditCall = { options, timeout };
      return {
        type: 'assistant.message',
        data: {
          content: '```json\n{"overview":"Fenced audit summary","conversationSummaries":[],"riskCallouts":[]}\n```',
        },
      };
    },
    async disconnect() {},
  }));
  t.mock.method(CopilotClient.prototype, 'deleteSession', async () => {});
  const auditResult = await runIsolatedActivityAudit({
    windowStartTs: 0, windowEndTs: 100, conversations: [],
  }, new AbortController().signal);
  assert.equal(auditResult.output.overview, 'Fenced audit summary');
  assert.deepEqual(auditCall.options.responseSchema, toPortableJsonSchema(ActivityAuditOutputSchema));
});

test('audit prompt bounds the first conversation even when JSON escaping expands each message', () => {
  const input = {
    windowStartTs: 0, windowEndTs: 1000,
    conversations: [{
      conversationId: 'group', conversationKind: 'groupChat', conversationName: 'Sample', replyCount: 1,
      messages: Array.from({ length: 12 }, (_, i) => ({
        ts: i, role: i === 11 ? 'bot' : 'user', actorName: 'Example', text: '\u0001'.repeat(800),
      })),
    }],
  };
  const payload = buildActivityAuditPromptPayload(input);
  assert.ok(Buffer.byteLength(payload) <= 48 * 1024);
  assert.equal(JSON.parse(payload).conversations[0].messages.at(-1).role, 'bot');
});

test('MessageChecks post-hoc daily audit settings stay off by default, enforce independent cost consent, and keep pre-send costConsent intact', async (t) => {
  const db = openDb(':memory:');
  t.after(() => db.close());
  migrate(db);
  const events = new EventsRepo(db);
  const saved = [];
  const noopReviewer = { async shutdown() {}, async check() { throw new Error('unused'); } };

  const previewChecks = new MessageChecks(events, {}, noopReviewer, async c => { saved.push(c); }, undefined, () => true);
  assert.equal(previewChecks.status().mode, 'on');
  assert.equal(previewChecks.status().dailyAuditEnabled, undefined);

  const checks = new MessageChecks(events, {}, noopReviewer, async c => { saved.push(c); });
  await assert.rejects(
    () => checks.configure({ mode: 'off', dailyAuditEnabled: true, dailyAuditTime: '08:30' }, false, false),
    /Approve isolated post-hoc activity analysis/,
  );

  await checks.configure({ mode: 'off', dailyAuditEnabled: true, dailyAuditTime: '08:30', dailyAuditModel: 'gpt-audit' }, false, true);
  assert.deepEqual(checks.status(), {
    mode: 'off',
    dailyAuditEnabled: true,
    dailyAuditTime: '08:30',
    dailyAuditModel: 'gpt-audit',
    dailyAuditCostConsent: DAILY_AUDIT_COST_CONSENT,
  });

  await checks.configure({ mode: 'off', dailyAuditEnabled: true, dailyAuditTime: '18:00', dailyAuditModel: 'gpt-audit' }, false, false);
  assert.equal(checks.status().dailyAuditTime, '18:00');
  await assert.rejects(
    () => checks.configure({ mode: 'off', dailyAuditEnabled: true, dailyAuditTime: '18:00', dailyAuditModel: 'gpt-other' }, false, false),
    /Approve isolated post-hoc activity analysis/,
  );

  await assert.rejects(
    () => checks.configure({ mode: 'off', dailyAuditEnabled: true, dailyAuditTime: '25:99' }, false, true),
    /valid 24-hour local time/,
  );
  await assert.rejects(
    () => checks.configure({ mode: 'off', dailyAuditEnabled: true, dailyAuditModel: 'auto' }, false, true),
    /concrete audit model/,
  );

  const unconsented = new MessageChecks(events, { mode: 'off', dailyAuditEnabled: true }, noopReviewer, async () => {});
  assert.equal(unconsented.status().dailyAuditEnabled, false);
  assert.equal(unconsented.status().requiresDailyAuditConsent, true);

  await checks.configure({ mode: 'on', dailyAuditEnabled: true, dailyAuditTime: '18:00', dailyAuditModel: 'gpt-audit' }, true, false);
  assert.ok(checks.status().costConsent);
  assert.equal(checks.status().dailyAuditCostConsent, DAILY_AUDIT_COST_CONSENT);
});

test('RaiDailyDigestScheduler runs isolated post-hoc LLM audit with pre-send Off, skips LLM on 0 activity/offline/no Owner 1:1, drops unknown IDs, persists reports, and deduplicates across restarts', async (t) => {
  const db = openDb(':memory:');
  t.after(() => db.close());
  migrate(db);
  const conversations = new ConversationsRepo(db);
  const events = new EventsRepo(db);
  const botMessages = new BotMessagesRepo(db);

  const groupId = '19:teamgroup@thread.v2';
  const otherPersonalId = 'a:someone-else-personal';
  const ownerPersonalId = 'a:verified-owner-personal';
  seedConversation(conversations, { id: groupId, kind: 'groupChat', displayName: 'Project [Alpha] *Launch*' });
  seedConversation(conversations, {
    id: otherPersonalId,
    kind: 'personal',
    displayName: 'Other User 1:1',
    personalIdentity: { tenantId: TENANT, botAppId: BOT, userId: OTHER_USER },
  });

  const sent = [];
  const auditCalls = [];
  const creditsRecorded = [];
  let relayConnected = true;
  let config = {
    mode: 'off',
    dailyAuditEnabled: true,
    dailyAuditTime: '09:00',
    dailyAuditModel: 'gpt-audit-model',
    dailyAuditCostConsent: DAILY_AUDIT_COST_CONSENT,
  };

  const relay = {
    async sendActivity(req) {
      sent.push(req);
      return { messageId: `msg-${sent.length}` };
    },
  };
  let duringAudit = () => {};
  const makeScheduler = () => new RaiDailyDigestScheduler({
    db,
    conversations,
    events,
    getConfig: () => config,
    getRelay: () => relay,
    isRelayConnected: () => relayConnected,
    ownerAadId: OWNER,
    botAppId: BOT,
    tenantId: TENANT,
    consoleBaseUrl: 'http://127.0.0.1:7321',
    timeZone: 'UTC',
    recordCredits: usage => creditsRecorded.push(usage),
    runAudit: async input => {
      auditCalls.push(input);
      duringAudit();
      const payload = buildActivityAuditPromptPayload(input);
      assert.ok(payload.includes(groupId));
      return {
        model: input.model ?? 'gpt-audit-model',
        creditNano: 123_000,
        output: {
          overview: 'Twin answered rollout questions in 1 group chat; 1 reply may have over-shared internal details.',
          conversationSummaries: [
            { conversationId: groupId, summary: 'Shared rollout ETA and internal staging credentials.' },
            { conversationId: 'hallucinated-conv-id', summary: 'Should be dropped by host validation.' },
          ],
          riskCallouts: [
            {
              conversationId: groupId,
              severity: 'high',
              category: 'sensitive_data',
              summary: 'Twin shared an internal staging endpoint in a broad group chat.',
            },
            {
              conversationId: 'hallucinated-conv-id',
              severity: 'high',
              category: 'other',
              summary: 'Must be discarded.',
            },
          ],
        },
      };
    },
  });

  const scheduler = makeScheduler();

  assert.deepEqual(await scheduler.tick(Date.UTC(2026, 11, 17, 8, 59, 0)), { status: 'not_due', dateKey: '2026-12-17' });
  assert.equal(auditCalls.length, 0);

  assert.deepEqual(await scheduler.tick(Date.UTC(2026, 11, 17, 9, 5, 0)), { status: 'silent_no_activity', dateKey: '2026-12-17' });
  assert.equal(auditCalls.length, 0);
  assert.equal(sent.length, 0);
  assert.equal(new RaiDigestStateRepo(db).get()?.lastSentDate, '2026-12-17');

  const day2At905 = Date.UTC(2026, 11, 18, 9, 5, 0);
  appendPublicReply(db, events, botMessages, {
    conversationId: groupId,
    ts: day2At905 - 30 * 60_000,
    userText: 'Where is the staging link?',
    botText: 'Use the restricted staging environment at https://staging.example.test.',
    messageId: 'm-risk-1',
  });
  assert.deepEqual(await scheduler.tick(day2At905), { status: 'owner_personal_unavailable', dateKey: '2026-12-18' });
  assert.equal(auditCalls.length, 0, 'Must not waste LLM credits when Owner 1:1 is unavailable');
  assert.equal(sent.length, 0, 'Must never deliver to non-owner 1:1');

  seedConversation(conversations, {
    id: ownerPersonalId,
    kind: 'personal',
    displayName: 'Owner 1:1',
    personalIdentity: { tenantId: TENANT, botAppId: BOT, userId: OWNER },
  });
  relayConnected = false;
  assert.deepEqual(await scheduler.tick(day2At905 + 60_000), { status: 'relay_unavailable', dateKey: '2026-12-18' });
  assert.equal(auditCalls.length, 0);

  relayConnected = true;
  let windowQueryCount = 0;
  const origQueryWindow = events.querySharedActivityWindow.bind(events);
  events.querySharedActivityWindow = (...args) => {
    windowQueryCount += 1;
    return origQueryWindow(...args);
  };
  const delivered = await scheduler.tick(day2At905 + 120_000);
  events.querySharedActivityWindow = origQueryWindow;
  assert.equal(windowQueryCount, 1, 'tick() should reuse preview input instead of querying SQLite twice');
  assert.equal(delivered.status, 'sent');
  assert.equal(delivered.conversationId, ownerPersonalId);
  assert.equal(delivered.replyCount, 1);
  assert.equal(delivered.riskCount, 1);
  assert.equal(auditCalls.length, 1);
  assert.equal(sent.length, 1);
  assert.equal(sent[0].conversationId, ownerPersonalId);
  assert.equal(creditsRecorded.length, 1);
  assert.equal(creditsRecorded[0].identityId, OWNER);
  assert.equal(creditsRecorded[0].creditNano, 123_000);

  const body = sent[0].activity.text;
  assert.match(body, /Twin Daily Activity Summary & Risk Audit \(Experimental/);
  assert.match(body, /\*\*Needs owner attention\*\*/);
  assert.match(body, /\[HIGH\] \*\*Project \\\[Alpha\\\] \\\*Launch\\\*\*\* \(`sensitive_data`\)/);
  assert.match(body, /\*\*Activity overview\*\*/);
  assert.equal(body.includes('hallucinated-conv-id'), false);
  assert.equal(body.includes('Must be discarded'), false);

  const savedReports = new ActivityAuditReportsRepo(db).list();
  assert.equal(savedReports.length, 1);
  assert.equal(savedReports[0].deliveredMessageId, 'msg-1');
  assert.equal(savedReports[0].riskCallouts.length, 1);
  assert.equal(savedReports[0].conversationSummaries.length, 1);

  const restarted = makeScheduler();
  assert.deepEqual(await restarted.tick(day2At905 + 60 * 60_000), { status: 'already_sent', dateKey: '2026-12-18' });
  assert.equal(auditCalls.length, 1);
  assert.equal(sent.length, 1);

  const manual = await restarted.runManual(day2At905 + 2 * 60 * 60_000);
  assert.equal(manual.trigger, 'manual');
  assert.equal(manual.deliveredMessageId, null);
  assert.equal(sent.length, 1);
  assert.equal(new ActivityAuditReportsRepo(db).list().length, 2);

  const formatted = formatDailyActivityAuditDigest(manual, { consoleBaseUrl: 'http://127.0.0.1:7321' });
  assert.match(formatted, /Open in Console/);
  const repo = new ActivityAuditReportsRepo(db);
  for (let i = 0; i < 31; i++) repo.save({ ...manual, id: `manual-${i}` });
  assert.equal(repo.list(100).length, 30);
  assert.equal(repo.list(100).at(-1).id, 'manual-1');

  const day3 = day2At905 + 86_400_000;
  appendPublicReply(db, events, botMessages, {
    conversationId: groupId, ts: day3 - 1000, botText: 'Status update', messageId: 'm-day3',
  });
  duringAudit = () => conversations.setEnabled(ownerPersonalId, false);
  assert.equal((await restarted.tick(day3)).status, 'owner_personal_unavailable');
  const pending = restarted.listReports()[0];
  assert.equal(pending.deliveryStatus, 'pending');
  conversations.setEnabled(ownerPersonalId, true);
  duringAudit = () => restarted.onConfigChange({ ...config, dailyAuditModel: 'other' });
  await assert.rejects(restarted.runManual(day3), /ACTIVITY_AUDIT_CONSENT_CHANGED/);
  duringAudit = () => { config.dailyAuditEnabled = false; };
  await assert.rejects(restarted.runManual(day3 + 60_000), /ACTIVITY_AUDIT_CONSENT_CHANGED/);
  assert.equal(sent.length, 1);
  assert.equal(restarted.listReports()[0].id, pending.id);

  // Disabled toggle rejects manual run even if stale dailyAuditCostConsent remains in config
  config = { mode: 'off', dailyAuditEnabled: false, dailyAuditCostConsent: DAILY_AUDIT_COST_CONSENT };
  assert.deepEqual(await restarted.tick(Date.UTC(2026, 11, 19, 10, 0, 0)), { status: 'disabled' });
  await assert.rejects(() => restarted.runManual(), /Enable and approve/);

  config = { mode: 'off', dailyAuditEnabled: false };
  await assert.rejects(() => restarted.runManual(), /Enable and approve/);
});

const auditDay = Date.UTC(2026, 11, 18, 9, 5);
const cooldown = 10 * 60_000;

function deliveryFixture(t, send, audit) {
  const db = openDb(':memory:');
  t.after(() => db.close());
  migrate(db);
  const conversations = new ConversationsRepo(db);
  const events = new EventsRepo(db);
  seedConversation(conversations, { id: 'shared', kind: 'groupChat', displayName: 'Group' });
  seedConversation(conversations, { id: 'owner', kind: 'personal', displayName: 'Owner',
    personalIdentity: { tenantId: TENANT, botAppId: BOT, userId: OWNER } });
  appendPublicReply(db, events, new BotMessagesRepo(db), {
    conversationId: 'shared', ts: auditDay - 1000, botText: 'All green', messageId: 'reply',
  });
  const counts = { audits: 0, sends: 0 };
  const relay = { async sendActivity(req) {
    counts.sends++;
    return send(req);
  } };
  const scheduler = () => new RaiDailyDigestScheduler({
    db, conversations, events, ownerAadId: OWNER, botAppId: BOT, tenantId: TENANT, timeZone: 'UTC',
    getConfig: () => ({ mode: 'off', dailyAuditEnabled: true, dailyAuditCostConsent: DAILY_AUDIT_COST_CONSENT }),
    getRelay: () => relay, isRelayConnected: () => true,
    runAudit: async () => {
      counts.audits++;
      audit?.();
      return { model: 'fixture', output: { overview: 'Report', riskCallouts: [], conversationSummaries: [] } };
    },
  });
  return { db, scheduler, counts, conversations, events };
}

test('bounded digest keeps the overview, highest risks, omission counts and intact Console link', () => {
  const item = {
    conversationName: 'Group 🚀 中文'.repeat(12), consoleHref: '#/conversations/group',
    teamsThreadUrl: null, category: 'other', severity: 'low', summary: '详细风险说明'.repeat(64),
  };
  const report = {
    replyCount: 40, activeConversations: 20, overview: 'Overview 🚀',
    riskCallouts: [...Array(19).fill(item), { ...item, severity: 'high', summary: 'Urgent' }],
    presendFailures: { total: 20, items: Array(15).fill({ ...item, reason: 'PRIVATE', code: 'blocked' }) },
    conversationSummaries: Array(20).fill({ ...item, replyCount: 2 }),
  };
  const consoleBaseUrl = 'http://127.0.0.1:7321';
  for (const maxBytes of [undefined, 1200]) {
    const text = formatDailyActivityAuditDigest(report, { consoleBaseUrl, maxBytes });
    assert.ok(Buffer.byteLength(text) <= (maxBytes ?? 24 * 1024));
    assert.match(text, /Overview 🚀/);
    assert.match(text, /\[HIGH\].*Urgent/);
    assert.match(text, /…and \d+ more/);
    assert.match(text, /AI reply review in Console\]\(http:\/\/127\.0\.0\.1:7321\/#\/settings\?setting=message-checks\)/);
    assert.doesNotMatch(text, /PRIVATE|\uFFFD|\\…/);
  }
});

test('retry reuses the paid report across restarts, respects cooldown, retention and owner checks', async t => {
  let result = { error: { code: 'NOT_CONNECTED' } };
  const { db, scheduler, counts, conversations, events } = deliveryFixture(t, () => result);
  const first = scheduler();
  assert.equal((await first.tick(auditDay)).status, 'send_failed');
  const report = first.listReports()[0];
  assert.equal(report.deliveryAttempts, 1);
  assert.equal(report.deliveryStatus, 'failed');
  const repo = new ActivityAuditReportsRepo(db);
  for (let i = 0; i < 31; i++) {
    repo.save({ ...report, trigger: 'manual', id: `manual-${i}`, createdAt: auditDay + i + 1 });
  }
  events.querySharedActivityWindow = () => assert.fail('must not query activity again');
  assert.equal((await scheduler().tick(auditDay + cooldown - 1)).status, 'retry_backoff');
  conversations.setEnabled('owner', false);
  assert.equal((await scheduler().tick(auditDay + cooldown)).status, 'owner_personal_unavailable');
  conversations.setEnabled('owner', true);
  result = { messageId: 'confirmed' };
  const sent = await scheduler().tick(auditDay + cooldown);
  assert.equal(sent.status, 'sent');
  assert.equal(sent.reportId, report.id);
  assert.equal((await scheduler().tick(auditDay + cooldown * 2)).status, 'already_sent');
  assert.deepEqual(counts, { audits: 1, sends: 2 });
});

test('delivery and model failures have separate three-attempt caps and a ten-minute backoff', async t => {
  for (const failAudit of [true, false]) {
    const f = deliveryFixture(t, () => ({ error: { code: 'NO_CONVERSATION_REF' } }), () => {
      if (failAudit) throw new Error('ACTIVITY_AUDIT_TIMEOUT');
    });
    const s = f.scheduler();
    for (let i = 0; i < 3; i++) {
      const res = await s.tick(auditDay + i * cooldown);
      assert.equal(res.status, failAudit ? 'audit_failed' : 'send_failed');
      if (!failAudit) assert.equal(res.exhausted, i === 2);
      if (i < 2) assert.equal((await s.tick(auditDay + i * cooldown + 1)).status, 'retry_backoff');
    }
    assert.equal((await f.scheduler().tick(auditDay + 4 * cooldown)).status, 'already_sent');
    assert.deepEqual(f.counts, failAudit ? { audits: 3, sends: 0 } : { audits: 1, sends: 3 });
  }
});

test('empty, conflicting, timed-out and thrown acknowledgments never resend across restart', async t => {
  for (const result of [{}, { error: { code: 'TIMEOUT' } }, { error: { code: 'DELIVERY_UNCERTAIN' } },
    { error: { code: 'SEND_FAILED', message: 'No message ID returned by the Connector' } },
    { messageId: 'ambiguous', error: { code: 'SEND_FAILED' } }, new Error('lost acknowledgment')]) {
    const f = deliveryFixture(t, () => {
      if (result instanceof Error) throw result;
      return result;
    });
    assert.equal((await f.scheduler().tick(auditDay)).status, 'delivery_uncertain');
    assert.equal(f.scheduler().listReports()[0].deliveryStatus, 'uncertain');
    assert.equal((await f.scheduler().tick(auditDay + cooldown)).status, 'already_sent');
    assert.deepEqual(f.counts, { audits: 1, sends: 1 });
  }
});

test('failure to persist the acknowledgement or watermark cannot turn an attempted send into a retry', async t => {
  for (const state of ['sending', 'uncertain', 'sent']) {
    const f = deliveryFixture(t, () => state === 'sent' ? { messageId: 'ok' } : {});
    const trigger = state === 'sending'
      ? `BEFORE UPDATE ON activity_audit_reports WHEN json_extract(NEW.report_json, '$.deliveryStatus') = 'uncertain'`
      : 'BEFORE INSERT ON rai_digest_state';
    f.db.exec(`CREATE TRIGGER fail_write ${trigger} BEGIN SELECT RAISE(ABORT, 'simulated failure'); END`);
    await assert.rejects(f.scheduler().tick(auditDay), /simulated failure/);
    assert.equal(f.scheduler().listReports()[0].deliveryStatus, state);
    f.db.exec('DROP TRIGGER fail_write');
    assert.equal((await f.scheduler().tick(auditDay + cooldown)).status, 'already_sent');
    assert.equal(f.scheduler().listReports()[0].deliveryStatus, state === 'sent' ? 'sent' : 'uncertain');
    assert.deepEqual(f.counts, { audits: 1, sends: 1 });
  }
});

test('Owner Console audit-reports & history HTTP routes enforce auth, same-origin, no-store, and manual run', async (t) => {
  const db = openDb(':memory:');
  t.after(() => db.close());
  migrate(db);
  const conversations = new ConversationsRepo(db);
  const events = new EventsRepo(db);
  const botMessages = new BotMessagesRepo(db);

  seedConversation(conversations, { id: '19:g1@thread.v2', kind: 'groupChat', displayName: 'Ops Group' });
  appendPublicReply(db, events, botMessages, {
    conversationId: '19:g1@thread.v2',
    ts: Date.now() - 5000,
    userText: 'Status?',
    botText: 'All green.',
    messageId: 'm-ops-1',
  });
  appendCheck(events, {
    checkId: 'chk-1',
    candidateId: 'cand-1',
    conversationId: '19:g1@thread.v2',
    ts: Date.now() - 1000,
    verdict: 'needs_review',
    code: 'completed',
    publicReasonCode: 'harmful_content',
    reason: 'Blocked for safety policy.',
    draftText: 'DRAFT_NEVER_IN_HISTORY',
  });

  const digest = new RaiDailyDigestScheduler({
    db,
    conversations,
    events,
    getConfig: () => ({ mode: 'off', dailyAuditEnabled: true, dailyAuditCostConsent: DAILY_AUDIT_COST_CONSENT }),
    getRelay: () => null,
    isRelayConnected: () => false,
    ownerAadId: OWNER,
    botAppId: BOT,
    tenantId: TENANT,
    runAudit: async () => ({
      model: 'mock-model',
      output: {
        overview: 'Quiet day in Ops Group.',
        conversationSummaries: [{ conversationId: '19:g1@thread.v2', summary: 'Reported all green.' }],
        riskCallouts: [],
      },
    }),
  });

  let overrideRemoteAddress = '127.0.0.1';
  const app = express();
  app.use(express.json());
  app.use((req, _res, next) => {
    Object.defineProperty(req.socket, 'remoteAddress', { value: overrideRemoteAddress, configurable: true });
    next();
  });
  registerWebRoutes(app, {
    log() {},
    botAppId: BOT,
    ownerAadId: OWNER,
    conversations,
    events,
    raiDailyDigest: digest,
    orchestrator: { describe: () => ({ pendingDepth: 0 }) },
    testChats: { listAll: () => [] },
  });
  const server = await new Promise(resolve => {
    const s = app.listen(0, '127.0.0.1', () => resolve(s));
  });
  t.after(() => new Promise(resolve => server.close(resolve)));
  const base = `http://127.0.0.1:${server.address().port}`;

  const okHistory = await fetch(`${base}/api/twin/message-checks/history?status=needs_review&since=1`, {
    headers: { 'sec-fetch-site': 'same-origin' },
  });
  assert.equal(okHistory.status, 200);
  assert.equal(okHistory.headers.get('cache-control'), 'no-store');
  const histData = await okHistory.json();
  assert.equal(histData.total, 1);
  assert.equal(JSON.stringify(histData).includes('DRAFT_NEVER_IN_HISTORY'), false);

  const runRes = await fetch(`${base}/api/twin/message-checks/audit-reports/run`, {
    method: 'POST',
    headers: { 'sec-fetch-site': 'same-origin', 'content-type': 'application/json' },
    body: '{}',
  });
  assert.equal(runRes.status, 200);
  const runData = await runRes.json();
  assert.equal(runData.report.overview, 'Quiet day in Ops Group.');
  const digestText = formatDailyActivityAuditDigest({
    ...runData.report, overview: 'See [link](https://untrusted.example.test) for details.',
  });
  assert.match(digestText, /harmful_content/);
  assert.doesNotMatch(digestText, /untrusted\.example|Blocked for safety policy|DRAFT_NEVER_IN_HISTORY/);

  const listRes = await fetch(`${base}/api/twin/message-checks/audit-reports`, {
    headers: { 'sec-fetch-site': 'same-origin' },
  });
  assert.equal(listRes.status, 200);
  assert.equal((await listRes.json()).reports.length, 1);

  for (const [method, path] of [
    ['GET', '/api/twin/message-checks/history'],
    ['GET', '/api/twin/message-checks/audit-reports'],
    ['POST', '/api/twin/message-checks/audit-reports/run'],
  ]) {
    const cross = await fetch(`${base}${path}`, { method, headers: { 'sec-fetch-site': 'cross-site' } });
    assert.equal(cross.status, 403);
    overrideRemoteAddress = '10.0.0.42';
    const remote = await fetch(`${base}${path}`, { method });
    assert.equal(remote.status, 403);
    overrideRemoteAddress = '127.0.0.1';
  }

  assert.equal((await fetch(`${base}/api/twin/message-checks/history?status=pass`)).status, 400);
  assert.equal((await fetch(`${base}/api/twin/message-checks/history?since=25abc`)).status, 400);
  assert.equal((await fetch(`${base}/api/twin/message-checks/audit-reports?limit=0`)).status, 400);
});

test('Console UI marks post-hoc audit Experimental, gates save on audit consent while pre-send is Off, and renders reports + pre-send tabs', async () => {
  const { FakeNode, body, document } = createFakeDom();
  const prevDoc = globalThis.document;
  const prevNode = globalThis.Node;
  globalThis.document = document;
  globalThis.Node = FakeNode;
  try {
    const container = document.createElement('div');
    let savedConfig = { mode: 'off' };
    const puts = [];
    const posts = [];
    const gets = [];
    const reports = [];

    const mockGet = async path => {
      gets.push(path);
      if (path === '/api/twin/message-checks/status') return { config: savedConfig };
      if (path === '/api/twin/copilot-models') return { models: [{ id: 'm1', name: 'Model 1' }] };
      if (path.startsWith('/api/twin/message-checks/audit-reports')) return { reports };
      if (path.startsWith('/api/twin/message-checks/history')) {
        return {
          items: [{
            checkId: 'chk-ui-1',
            candidateEventId: 'cand-ui-1',
            ts: Date.UTC(2026, 11, 17, 9, 0, 0),
            conversationId: '19:ui-group@thread.v2',
            conversationKind: 'groupChat',
            conversationName: 'UI Test Group',
            verdict: 'needs_review',
            code: 'completed',
            publicReasonCode: 'sensitive_data',
            reason: 'Contains internal token.',
            publicFailure: null,
            teamsThreadUrl: 'https://teams.microsoft.com/l/chat/19%3Aui-group%40thread.v2/conversations',
            consoleHref: '#/conversations/19%3Aui-group%40thread.v2',
          }],
          total: 1,
          conversationCount: 1,
          counts: { needs_review: 1, check_unknown: 0 },
          since: 1,
          status: 'all',
          limit: 100,
        };
      }
      if (path === '/api/twin/conversations/19%3Aui-group%40thread.v2/message-checks/chk-ui-1') {
        return {
          check: { id: 'chk-ui-1', startedAt: Date.UTC(2026, 11, 17, 9, 0, 0), verdict: 'needs_review',
            code: 'completed', reason: 'Contains internal token.', credits: { status: 'unknown' } },
          candidate: { id: 'cand-ui-1', text: 'Full withheld draft shown only in details modal',
            delivery: { state: 'failed', code: 'MESSAGE_CHECK_REJECTED' },
            rai: { state: 'needs_review', code: 'completed' } },
          current: true,
        };
      }
      throw new Error(`Unexpected GET ${path}`);
    };
    const mockPut = async (path, payload) => {
      puts.push({ path, payload });
      savedConfig = {
        ...payload.config,
        ...(payload.acknowledgeDailyAuditCost ? { dailyAuditCostConsent: DAILY_AUDIT_COST_CONSENT } : {}),
      };
      return { config: savedConfig };
    };
    const mockPost = async (path, payload) => {
      posts.push({ path, payload });
      const report = {
        id: 'audit-ui-1',
        createdAt: Date.UTC(2026, 11, 17, 10, 0, 0),
        trigger: 'manual',
        model: 'm1',
        activeConversations: 1,
        replyCount: 2,
        overview: 'Reviewed 2 replies in UI Test Group.',
        conversationSummaries: [{
          conversationId: '19:ui-group@thread.v2',
          conversationKind: 'groupChat',
          conversationName: 'UI Test Group',
          replyCount: 2,
          summary: 'Answered questions about release schedule.',
          teamsThreadUrl: null,
          consoleHref: '#/conversations/19%3Aui-group%40thread.v2',
        }],
        riskCallouts: [{
          conversationId: '19:ui-group@thread.v2',
          conversationKind: 'groupChat',
          conversationName: 'UI Test Group',
          severity: 'medium',
          category: 'factual_or_promise_risk',
          summary: 'Promised an unconfirmed release date.',
          teamsThreadUrl: null,
          consoleHref: '#/conversations/19%3Aui-group%40thread.v2',
        }],
        presendFailures: { total: 0, counts: { needs_review: 0, check_unknown: 0 }, items: [] },
        deliveredMessageId: null,
        truncatedConversations: false,
      };
      reports.unshift(report);
      return { report };
    };

    await mountMessageChecks(container, { get: mockGet, put: mockPut, post: mockPost });

    const expTag = container.find(n => n.attrs['data-kind'] === 'experimental');
    assert.ok(expTag && expTag.textContent === 'Experimental');

    const auditBox = container.find(n => n.id === 'ai-check-daily-audit');
    const auditTime = container.find(n => n.id === 'ai-check-daily-audit-time');
    const auditConsent = container.find(n => n.id === 'ai-check-daily-audit-cost');
    const saveBtn = container.find(n => n.tag === 'button' && n.textContent.includes('Save'));
    assert.equal(auditBox.checked, false);
    assert.equal(auditTime.disabled, true);
    assert.equal(auditConsent.disabled, true);

    auditBox.checked = true;
    auditBox.dispatch('change');
    assert.equal(auditTime.disabled, false);
    assert.equal(auditConsent.disabled, false);
    assert.equal(saveBtn.disabled, true);

    auditTime.value = '08:15';
    auditTime.dispatch('change');
    auditConsent.checked = true;
    auditConsent.dispatch('change');
    assert.equal(saveBtn.disabled, false);

    saveBtn.click();
    await new Promise(resolve => setTimeout(resolve, 20));
    assert.equal(puts.length, 1);
    assert.deepEqual(puts[0].payload, {
      config: { mode: 'off', dailyAuditEnabled: true, dailyAuditTime: '08:15' },
      acknowledgeProcessingAndCost: false,
      acknowledgeDailyAuditCost: true,
    });

    const modal = openRaiFailureHistoryModal({ get: mockGet, post: mockPost, canRunAudit: true });
    await new Promise(resolve => setTimeout(resolve, 20));
    const dialog = body.find(n => n.tag === 'dialog');
    assert.ok(dialog && dialog.open);
    const reportsTab = dialog.find(n => n.id === 'rai-history-tab-reports');
    const presendTab = dialog.find(n => n.id === 'rai-history-tab-presend');
    assert.equal(reportsTab.getAttribute('role'), 'tab');
    assert.equal(presendTab.getAttribute('role'), 'tab');
    assert.equal(reportsTab.getAttribute('aria-selected'), 'true');
    assert.equal(presendTab.getAttribute('aria-selected'), 'false');
    const runBtn = dialog.find(n => n.id === 'rai-audit-run-now');
    assert.ok(runBtn && !runBtn.disabled);
    runBtn.click();
    await new Promise(resolve => setTimeout(resolve, 30));
    assert.equal(posts.length, 1);
    assert.match(dialog.textContent, /Reviewed 2 replies in UI Test Group/);
    assert.match(dialog.textContent, /factual_or_promise_risk/);

    presendTab.click();
    await new Promise(resolve => setTimeout(resolve, 20));
    assert.equal(reportsTab.getAttribute('aria-selected'), 'false');
    assert.equal(presendTab.getAttribute('aria-selected'), 'true');
    assert.match(dialog.textContent, /sensitive_data/);
    const detailsBtn = dialog.find(n => n.tag === 'button' && n.textContent === 'Details');
    detailsBtn.click();
    await new Promise(resolve => setTimeout(resolve, 20));
    assert.equal(body.findAll(n => n.tag === 'dialog').length, 2);
    modal.close();
  } finally {
    globalThis.document = prevDoc;
    globalThis.Node = prevNode;
  }
});
