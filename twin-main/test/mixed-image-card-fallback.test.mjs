// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { openDb, migrate } from '../dist/db.js';
import { Orchestrator } from '../dist/agent/orchestrator.js';
import { buildImageAttachmentActivity, MAX_IMAGE_INLINE_BYTES } from '../dist/agent/image-attachment.js';
import {
  buildMixedCard,
  MAX_MIXED_CARD_BYTES,
  planMarkdownDelivery,
  splitMarkdownParts,
} from '../dist/agent/markdown-images.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { SessionsRepo } from '../dist/repo/sessions.js';
import { EventsRepo } from '../dist/repo/events.js';
import { PendingEventsRepo } from '../dist/repo/pending-events.js';
import { BotMessagesRepo } from '../dist/repo/bot-messages.js';
import { ConversationMembersRepo } from '../dist/repo/conversation-members.js';
import { MainAgentOverridesRepo } from '../dist/repo/main-agent-overrides.js';
import { SchedulesRepo } from '../dist/schedule/repo.js';
import { GlobalUsersRepo } from '../dist/repo/global-users.js';

const ROOT = '19:mixed-image-fallback@thread.tacv2';
const AAD_OID = '00000000-0000-4000-8000-000000000201';
const SECOND_AAD_OID = '00000000-0000-4000-8000-000000000202';
const TEST_BOT_ID = '00000000-0000-4000-8000-000000000101';

function orchestratorFixture(options = {}) {
  const dir = mkdtempSync(join(tmpdir(), 'twin-mixed-card-orch-'));
  const db = openDb(join(dir, 'twin.db'));
  migrate(db);
  const conversations = new ConversationsRepo(db);
  conversations.upsertOnActivity({
    id: ROOT,
    kind: 'channel',
    serviceUrl: 'https://example.invalid/connector/',
    tenantId: 'tenant',
    displayNameHint: 'Mixed image fallback',
  });
  const members = new ConversationMembersRepo(db);
  const users = new GlobalUsersRepo(db);
  members.upsert({
    conversationId: ROOT,
    mri: '29:1aliceMRI',
    aadOid: AAD_OID,
    displayName: 'Alice Smith',
  });
  members.upsert({
    conversationId: ROOT,
    mri: '29:1bobMRI',
    aadOid: SECOND_AAD_OID,
    displayName: 'Bob Jones',
  });
  const relay = {
    sent: [],
    async sendActivity(req) {
      this.sent.push(req);
      return { messageId: 'card-root-message' };
    },
    async updateActivity() { return {}; },
    async deleteActivity() { return {}; },
    async sendTyping() { return {}; },
  };
  const orchestrator = new Orchestrator({
    ...options,
    ownerUpn: 'owner@example.com',
    ownerAadId: 'owner-oid',
    conversations,
    sessions: new SessionsRepo(db),
    events: new EventsRepo(db),
    pendingEvents: new PendingEventsRepo(db),
    botMessages: new BotMessagesRepo(db),
    members,
    users,
    schedules: new SchedulesRepo(db),
    relay,
    monologueFilterMode: 'off',
    mainOverrides: new MainAgentOverridesRepo(db),
    createWorker() {
      throw new Error('worker creation is not expected');
    },
    log() {},
  });
  return {
    dir,
    db,
    conversations,
    relay,
    orchestrator,
    cleanup() {
      db.close();
      rmSync(dir, { recursive: true, force: true });
    },
  };
}

test('planMarkdownDelivery: small local image stays card; larger local image (<= 1 MB) falls back to parts', (t) => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-mixed-card-size-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));

  const smallPath = join(dir, 'small.png');
  writeFileSync(smallPath, Buffer.alloc(4 * 1024, 0x41));
  const smallPlan = planMarkdownDelivery(`Before\n\n![small](${smallPath.replaceAll('\\', '/')})\n\nAfter`);
  assert.equal(smallPlan.mode, 'card');
  assert.equal(smallPlan.activity.text, undefined);
  assert.ok(Buffer.byteLength(JSON.stringify(smallPlan.activity.attachments[0].content), 'utf8') <= MAX_MIXED_CARD_BYTES);
  assert.match(smallPlan.activity.attachments[0].content.body[1].url, /^data:image\/png;base64,/);

  const screenshotPath = join(dir, 'screenshot.png');
  writeFileSync(screenshotPath, Buffer.alloc(103_589, 0x42));
  const screenshotPlan = planMarkdownDelivery(`Before\n\n![Dashboard Screenshot](${screenshotPath.replaceAll('\\', '/')})\n\nAfter`);
  assert.equal(screenshotPlan.mode, 'parts');
  assert.equal(screenshotPlan.activity, undefined);
  assert.deepEqual(screenshotPlan.parts.map((p) => p.kind), ['text', 'image', 'text']);
  assert.equal(screenshotPlan.parts[0].text, 'Before');
  assert.equal(screenshotPlan.parts[1].image.altText, 'Dashboard Screenshot');
  assert.equal(screenshotPlan.parts[2].text, 'After');

  const att = buildImageAttachmentActivity(screenshotPlan.parts[1].image);
  assert.equal(att.attachments[0].contentType, 'image/png');
  assert.match(att.attachments[0].contentUrl, /^data:image\/png;base64,/);
});

test('planMarkdownDelivery: exact MAX_MIXED_CARD_BYTES UTF-8 boundary stays card at limit and falls back at +1 byte', (t) => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-mixed-card-boundary-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));

  const imgPath = join(dir, 'tiny.png');
  writeFileSync(imgPath, Buffer.from([0x89, 0x50, 0x4e, 0x47]));
  const imgRef = `![tiny](${imgPath.replaceAll('\\', '/')})`;
  const baseCardBytes = Buffer.byteLength(JSON.stringify(buildMixedCard(splitMarkdownParts(`a\n\n${imgRef}`))), 'utf8');
  const padNeeded = MAX_MIXED_CARD_BYTES - baseCardBytes;
  assert.ok(padNeeded > 10);

  const exactMd = `${'a'.repeat(1 + padNeeded)}\n\n${imgRef}`;
  const exactPlan = planMarkdownDelivery(exactMd);
  assert.equal(exactPlan.mode, 'card');
  assert.equal(Buffer.byteLength(JSON.stringify(exactPlan.activity.attachments[0].content), 'utf8'), MAX_MIXED_CARD_BYTES);

  const overOneMd = `${'a'.repeat(2 + padNeeded)}\n\n${imgRef}`;
  const overOnePlan = planMarkdownDelivery(overOneMd);
  assert.equal(overOnePlan.mode, 'parts');
  assert.equal(overOnePlan.activity, undefined);

  const cjkCount = Math.ceil((padNeeded + 2) / 3);
  const cjkMd = `${'测'.repeat(cjkCount)}\n\n${imgRef}`;
  assert.ok(cjkMd.length < MAX_MIXED_CARD_BYTES);
  assert.equal(planMarkdownDelivery(cjkMd).mode, 'parts');
});

test('planMarkdownDelivery: multiple local images or hosted+local exceeding card limit fall back in order', (t) => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-mixed-multi-img-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));

  const img1 = join(dir, 'one.png');
  const img2 = join(dir, 'two.png');
  writeFileSync(img1, Buffer.alloc(15 * 1024, 0x31));
  writeFileSync(img2, Buffer.alloc(15 * 1024, 0x32));
  const p1 = img1.replaceAll('\\', '/');
  const p2 = img2.replaceAll('\\', '/');

  assert.equal(planMarkdownDelivery(`Solo\n\n![one](${p1})`).mode, 'card');

  const multiPlan = planMarkdownDelivery(`Intro\n\n![one](${p1})\n\nMiddle\n\n![two](${p2})\n\nOutro`);
  assert.equal(multiPlan.mode, 'parts');
  assert.deepEqual(multiPlan.parts.map((p) => p.kind), ['text', 'image', 'text', 'image', 'text']);
  assert.deepEqual(multiPlan.parts.filter((p) => p.kind === 'image').map((p) => p.image.altText), ['one', 'two']);

  const mixedHostedLocal = planMarkdownDelivery(
    `Start\n\n![hosted](https://cdn.example/h.png)\n\nMid\n\n![one](${p1})\n\n![two](${p2})\n\nEnd`,
  );
  assert.equal(mixedHostedLocal.mode, 'parts');
  assert.deepEqual(mixedHostedLocal.parts.map((p) => p.kind), ['text', 'image', 'text', 'image', 'image', 'text']);
  assert.equal(mixedHostedLocal.parts[1].image.url, 'https://cdn.example/h.png');

  const hugePath = join(dir, 'huge.png');
  writeFileSync(hugePath, Buffer.alloc(MAX_IMAGE_INLINE_BYTES + 1, 0x33));
  const hugePlan = planMarkdownDelivery(`Before\n\n![huge](${hugePath.replaceAll('\\', '/')})`);
  assert.equal(hugePlan.mode, 'card');
  assert.match(hugePlan.activity.attachments[0].content.body[1].text, /file too large/);
});

test('oversized mixed local-image reply falls back to ordered parts with mentions, thread promotion, and trailing suggestions only', async () => {
  const f = orchestratorFixture({
    mentionCompose: { botAppId: TEST_BOT_ID, displayName: 'Test Bot' },
  });
  try {
    const bigPath = join(f.dir, 'screenshot.png');
    writeFileSync(bigPath, Buffer.alloc(60 * 1024, 0x55));
    const mdPath = bigPath.replaceAll('\\', '/');
    const content =
      `Build failed for @[Alice Smith](${AAD_OID}).\n\n` +
      `![failure](${mdPath})\n\n` +
      `Review with @[Bob Jones](${SECOND_AAD_OID}).`;

    await f.orchestrator.opSend(f.conversations.get(ROOT), content, 'report-ref', undefined, ['Explain it']);

    assert.equal(f.relay.sent.length, 3);
    assert.equal(f.relay.sent[0].conversationId, ROOT);
    assert.match(f.relay.sent[0].activity.text, /<at>Alice Smith<\/at>/);
    assert.equal(f.relay.sent[0].activity.entities[0].mentioned.name, 'Alice Smith');
    assert.equal(f.relay.sent[0].activity.suggestedActions, undefined);

    assert.equal(f.relay.sent[1].conversationId, `${ROOT};messageid=card-root-message`);
    assert.equal(f.relay.sent[1].activity.text, undefined);
    assert.equal(f.relay.sent[1].activity.attachments[0].contentType, 'image/png');
    assert.match(f.relay.sent[1].activity.attachments[0].contentUrl, /^data:image\/png;base64,/);
    assert.equal(f.relay.sent[1].activity.suggestedActions, undefined);

    assert.equal(f.relay.sent[2].conversationId, `${ROOT};messageid=card-root-message`);
    assert.match(f.relay.sent[2].activity.text, /<at>Bob Jones<\/at>/);
    assert.equal(f.relay.sent[2].activity.entities[0].mentioned.name, 'Bob Jones');
    assert.deepEqual(
      f.relay.sent[2].activity.suggestedActions.actions.map((a) => a.title),
      ['Explain it', '@ Test Bot'],
    );

    const refs = f.db.prepare("SELECT raw_json FROM events WHERE kind='botPosted' ORDER BY rowid").all()
      .map((r) => JSON.parse(r.raw_json).ref);
    assert.deepEqual(refs, ['report-ref', null, null]);
  } finally {
    f.cleanup();
  }
});

test('oversized mixed reply ending with multiple local images sends ordered parts and one trailing action companion', async () => {
  const f = orchestratorFixture({
    mentionCompose: { botAppId: TEST_BOT_ID, displayName: 'Test Bot' },
  });
  try {
    const img1 = join(f.dir, 'one.png');
    const img2 = join(f.dir, 'two.png');
    writeFileSync(img1, Buffer.alloc(15 * 1024, 0x61));
    writeFileSync(img2, Buffer.alloc(15 * 1024, 0x62));
    const content =
      `Screenshots for @[Alice Smith](${AAD_OID}):\n\n` +
      `![first](${img1.replaceAll('\\', '/')})\n\n` +
      `![second](${img2.replaceAll('\\', '/')})`;

    await f.orchestrator.opSend(f.conversations.get(ROOT), content, 'multi-ref', undefined, ['Zoom in']);

    assert.equal(f.relay.sent.length, 4);
    assert.equal(f.relay.sent[0].conversationId, ROOT);
    assert.equal(f.relay.sent[0].activity.suggestedActions, undefined);
    assert.equal(f.relay.sent[1].conversationId, `${ROOT};messageid=card-root-message`);
    assert.equal(f.relay.sent[1].activity.attachments[0].name, 'first');
    assert.equal(f.relay.sent[2].conversationId, `${ROOT};messageid=card-root-message`);
    assert.equal(f.relay.sent[2].activity.attachments[0].name, 'second');
    assert.equal(f.relay.sent[3].conversationId, `${ROOT};messageid=card-root-message`);
    assert.equal(f.relay.sent[3].activity.text, '---');
    assert.deepEqual(
      f.relay.sent[3].activity.suggestedActions.actions.map((a) => a.title),
      ['Zoom in', '@ Test Bot'],
    );
  } finally {
    f.cleanup();
  }
});

test('mixed card pushed over MAX_MIXED_CARD_BYTES by rendered mention entities falls back to parts', async () => {
  const f = orchestratorFixture();
  try {
    const imgPath = join(f.dir, 'tiny.png');
    writeFileSync(imgPath, Buffer.from([0x89, 0x50, 0x4e, 0x47]));
    const mdPath = imgPath.replaceAll('\\', '/');
    const prefix = `Ping @[Alice Smith](${AAD_OID}) `;
    const baseBytes = Buffer.byteLength(
      JSON.stringify(buildMixedCard(splitMarkdownParts(`${prefix}x\n\n![tiny](${mdPath})`))),
      'utf8',
    );
    const pad = MAX_MIXED_CARD_BYTES - baseBytes - 10;
    assert.ok(pad > 0);
    const content = `${prefix}${'x'.repeat(1 + pad)}\n\n![tiny](${mdPath})`;

    await f.orchestrator.opSend(f.conversations.get(ROOT), content);

    assert.equal(f.relay.sent.length, 2);
    assert.equal(f.relay.sent[0].activity.attachments, undefined);
    assert.match(f.relay.sent[0].activity.text, /<at>Alice Smith<\/at>/);
    assert.equal(f.relay.sent[0].activity.entities[0].mentioned.name, 'Alice Smith');
    assert.equal(f.relay.sent[1].activity.attachments[0].contentType, 'image/png');
  } finally {
    f.cleanup();
  }
});
