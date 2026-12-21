// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import test from 'node:test';
import { migrate, openDb } from '../dist/db.js';
import { Orchestrator } from '../dist/agent/orchestrator.js';
import { MAX_IMAGE_INLINE_BYTES } from '../dist/agent/image-attachment.js';
import { MAX_MIXED_CARD_BYTES } from '../dist/agent/markdown-images.js';
import { BotMessagesRepo } from '../dist/repo/bot-messages.js';
import { ConversationMembersRepo } from '../dist/repo/conversation-members.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { EventsRepo } from '../dist/repo/events.js';
import { PendingEventsRepo } from '../dist/repo/pending-events.js';
import { SessionsRepo } from '../dist/repo/sessions.js';
import { WorkingHoursQueueRepo } from '../dist/repo/working-hours-queue.js';
import { SchedulesRepo } from '../dist/schedule/repo.js';
import { isWithinWorkingHours, resolveWorkingHoursConfig } from '../dist/working-hours.js';

const owner = '11111111-1111-4111-8111-111111111111';
const channel = '19:diagnose@thread.tacv2';
const source = `${channel};messageid=100`;
const chat = 'a:diagnose-chat';
const chatId = '19:diagnose-dm@unq.gbl.spaces';
const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVQIHWP4z8DwHwAFgAI/ScLbtAAAAABJRU5ErkJggg==', 'base64');

function fixture(t, sizes, { rejectThread = false, review = false, workingHours, workingHoursNow } = {}) {
  const dir = mkdtempSync(join(tmpdir(), 'diagnose-previews-'));
  t.after(() => rmSync(dir, { recursive: true, force: true }));
  const files = sizes.map((size, i) => Buffer.concat([png, Buffer.alloc(size - png.length, i)]));
  const images = files.map((bytes, i) => {
    const name = `${i}.png`, path = join(dir, name);
    writeFileSync(path, bytes);
    return { name, path, mimeType: 'image/png' };
  });
  const db = openDb(':memory:');
  migrate(db);
  const conversations = new ConversationsRepo(db), sessions = new SessionsRepo(db);
  const members = new ConversationMembersRepo(db);
  const workingHoursQueue = new WorkingHoursQueueRepo(db);
  for (const [id, kind] of [[source, 'channel'], [chat, 'personal']]) {
    conversations.upsertOnActivity({ id, kind, serviceUrl: 'https://example.test/',
      tenantId: 'aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa', displayNameHint: 'Source' });
    conversations.setEnabled(conversations.configScopeId(id), true);
    sessions.upsert(id, `original-${kind}`);
  }
  conversations.recordChatAddress(chat, chatId);
  members.upsert({ conversationId: source, mri: '29:creator', aadOid: owner, displayName: 'Creator' });
  const sent = [], turns = [];
  const host = new Orchestrator({
    botAppId: 'aaaaaaaa-1111-4111-8111-111111111111', ownerUpn: 'owner@example.test', ownerAadId: owner,
    conversations, sessions, members, events: new EventsRepo(db), pendingEvents: new PendingEventsRepo(db),
    botMessages: new BotMessagesRepo(db), schedules: new SchedulesRepo(db),
    workingHoursQueue, workingHours, workingHoursNow,
    messageChecks: review ? {
      status: () => ({ mode: 'on' }), enabled: () => true, check: async () => ({ verdict: 'pass' }), async shutdown() {},
    } : undefined,
    createWorker: options => ({
      isBusy: () => false, isTurnInFlight: () => false, hasLiveSession: () => false,
      currentSessionId: () => options.resumeSessionId, currentActor: () => undefined,
      pushUserTurn(_text, _meta, attachments) { turns.push({ id: options.conversationId, attachments }); },
      shutdown() {}, async shutdownAndWait() {},
    }),
    relay: {
      async sendActivity(request) {
        if (request.activity.type === 'typing') {
          return rejectThread ? { error: { code: 'THREAD_REJECTED', message: 'thread rejected' } } : {};
        }
        sent.push(request);
        return { messageId: String(300 + sent.length) };
      },
      async sendTyping() { return {}; },
    },
    log() {},
  });
  host.setDiagnosticTestChatStarter((_source, _prompt, _title, originals) => {
    turns.push({ id: 'local', attachments: originals });
    return 'local';
  });
  t.after(async () => { await host.shutdown(); db.close(); });
  const run = id => host.runTeamsCommand(id, 'diagnose', 'Investigate the timeout', {
    actorOid: owner, source: 'teams', commandId: 'command', images,
  });
  return { host, run, sent, turns, files, images, dir, conversations, workingHoursQueue };
}

test('the UTF-8 card budget includes the creator mention and accepts the exact limit', t => {
  const { host, images } = fixture(t, [20 * 1024]);
  const open = request => host.commandThreadPost(source, {
    kind: 'diagnose', title: 'Source', sourceUrl: null, request, images,
  });
  const size = post => Buffer.byteLength(JSON.stringify(post.activity.attachments[0].content));
  const request = '測試' + 'x'.repeat(MAX_MIXED_CARD_BYTES - size(open('測試')));
  assert.equal(size(open(request)), MAX_MIXED_CARD_BYTES);
  const over = open(request + 'x');
  assert.ok(!over.activity.attachments);
  assert.equal(over.replyImages[0].path, images[0].path);
});

for (const [id, visibility] of [[source, 'Channel'], [chat, 'Chat']]) {
  for (const sizes of [[png.length], [60 * 1024], [15 * 1024, 15 * 1024],
    [MAX_IMAGE_INLINE_BYTES + 1], [MAX_IMAGE_INLINE_BYTES, MAX_IMAGE_INLINE_BYTES + 1, png.length]]) {
    test(`${visibility} sends ordered diagnostic previews and passes the originals to the worker (${sizes})`, async t => {
      const f = fixture(t, sizes, { review: sizes[0] > MAX_IMAGE_INLINE_BYTES });
      const reply = await f.run(id);
      assert.ok(reply.ok, reply.text);
      assert.equal(f.turns.length, 1);
      assert.deepEqual(f.turns[0].attachments.map(image => readFileSync(image.path)), f.files);
      const [root, ...replies] = f.sent;
      assert.equal(root.conversationId, id === chat ? chat : channel);
      if (sizes[0] === png.length) {
        assert.equal(replies.length, 0);
        const card = root.activity.attachments[0].content;
        assert.ok(Buffer.byteLength(JSON.stringify(card)) <= MAX_MIXED_CARD_BYTES);
        assert.equal(card.body[1].url, `data:image/png;base64,${png.toString('base64')}`);
        assert.equal(card.msteams.entities[0].mentioned.id, owner);
        return;
      }
      assert.ok(!root.activity.attachments);
      assert.match(root.activity.text, /Investigate the timeout/);
      assert.match(root.activity.text, /Title:.*https:\/\/teams\.microsoft\.com/);
      assert.ok(root.activity.text.includes(`Visibility:</strong> ${visibility}`));
      assert.ok(root.activity.text.includes(root.activity.entities[0].text));
      assert.equal(root.activity.entities[0].mentioned.id, id === chat ? owner : '29:creator');
      assert.equal(replies.length, f.files.length);
      for (const [i, { activity, conversationId, chatThread }] of replies.entries()) {
        assert.equal(conversationId, id === chat ? chat : `${channel};messageid=301`);
        if (id === chat) assert.deepEqual(chatThread, { chatId, rootMessageId: '301' });
        if (sizes[i] > MAX_IMAGE_INLINE_BYTES) {
          assert.equal(activity.attachments, undefined);
          assert.match(activity.text, /file too large/);
          assert.ok(!activity.text.includes(f.dir));
        } else {
          assert.equal(activity.attachments.length, 1);
          assert.equal(activity.attachments[0].contentType, 'image/png');
          assert.ok(activity.attachments[0].contentUrl === `data:image/png;base64,${f.files[i].toString('base64')}`);
        }
      }
    });
  }
}

test('closed Working Hours do not delay owner diagnostic previews or notices in a group thread', async t => {
  const now = Date.parse('2026-10-12T23:10:00Z');
  const workingHours = resolveWorkingHoursConfig({
    enabled: true, timeZone: 'UTC', days: [1, 2, 3, 4, 5], start: '09:00', end: '18:00',
    allowedPeople: [], allowedBots: [],
  });
  assert.equal(workingHours.invalidError, undefined);
  assert.equal(isWithinWorkingHours(workingHours, now), false);
  const f = fixture(t, [60 * 1024, MAX_IMAGE_INLINE_BYTES + 1], { workingHours, workingHoursNow: () => now });
  const group = '19:diagnose-group@thread.v2';
  f.conversations.upsertOnActivity({ id: group, kind: 'groupChat', serviceUrl: 'https://example.test/',
    tenantId: 'aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa' });
  f.conversations.setEnabled(group, true);
  f.conversations.recordChatAddress(group, group);

  const reply = await f.run(group);
  assert.ok(reply.ok, reply.text);
  assert.equal(f.turns.length, 1);
  assert.deepEqual(f.turns[0].attachments.map(image => readFileSync(image.path)), f.files);
  assert.equal(f.workingHoursQueue.summary(now).queuedOutbound, 0);
  assert.equal(f.sent.length, 3);
  const [header, preview, notice] = f.sent;
  assert.ok(!header.activity.attachments);
  for (const item of [preview, notice]) {
    assert.equal(item.conversationId, group);
    assert.deepEqual(item.chatThread, { chatId: group, rootMessageId: '301' });
  }
  assert.equal(preview.activity.attachments[0].contentType, 'image/png');
  assert.match(notice.activity.text, /file too large/);
  assert.ok(!notice.activity.text.includes(f.dir));
});

test('a rejected chat thread does not send separate screenshots to the parent chat', async t => {
  const f = fixture(t, [60 * 1024], { rejectThread: true });
  const reply = await f.run(chat);
  assert.ok(reply.ok, reply.text);
  assert.match(reply.text, /already posted/);
  assert.equal(f.sent.length, 1);
  assert.ok(!f.sent[0].activity.attachments);
  assert.deepEqual(f.turns, [{ id: 'local', attachments: f.images }]);
  assert.equal(f.conversations.list().filter(row => row.chatParentId === chat).length, 0);
});
