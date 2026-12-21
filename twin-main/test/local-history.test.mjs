// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { basename, dirname, join } from 'node:path';
import { openDb, migrate } from '../dist/db.js';
import { EventsRepo } from '../dist/repo/events.js';
import { BotMessagesRepo } from '../dist/repo/bot-messages.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { TestChatEventsRepo } from '../dist/repo/test-chat-events.js';
import { TestChatsRepo } from '../dist/repo/test-chats.js';
import { LocalHistoryRepo } from '../dist/repo/local-history.js';
import { createHash } from 'node:crypto';

const CHANNEL = '19:history@thread.tacv2';
const CURRENT = `${CHANNEL};messageid=100`;
const SIBLING = `${CHANNEL};messageid=200`;
const OTHER = '19:other@thread.tacv2;messageid=300';
const PERSONAL = 'a:private-owner-chat';

function fixture(t) {
  const db = openDb(':memory:');
  migrate(db);
  const dir = mkdtempSync(join(tmpdir(), 'twin-history-files-'));
  const events = new EventsRepo(db);
  const bots = new BotMessagesRepo(db);
  const conversations = new ConversationsRepo(db);
  for (const id of [CURRENT, SIBLING, OTHER, PERSONAL, `${PERSONAL};messageid=400`]) {
    conversations.upsertOnActivity({ id, kind: id.startsWith('a:') ? 'personal' : 'channel',
      tenantId: 'this-tenant', serviceUrl: 'https://example.invalid/' });
  }
  const history = new LocalHistoryRepo(db, dir);
  t.after(async () => { await history.close(); db.close(); rmSync(dir, { recursive: true, force: true }); });
  const append = (id, conversationId, text, extra = {}) => events.append({
    id, conversationId, text, ts: Number(id) || 1000, source: 'user', actorKind: 'user',
    actorId: 'owner', actorName: 'Owner', kind: 'message',
    raw: { event: { provenanceSource: 'teams' } }, ...extra,
  });
  const read = id => readFileSync(history.context(id).threadFile, 'utf8');
  return { db, dir, events, bots, conversations, history, append, read };
}

test('one channel or chat shares one folder; thread files, other scopes and sandboxes stay distinct', t => {
  const f = fixture(t);
  const current = f.history.context(CURRENT);
  assert.equal(current.channelsFolder, join(f.dir, 'chat-history', 'channels'));
  assert.equal(dirname(current.folder), current.channelsFolder);
  assert.equal(current.folder, f.history.context(SIBLING).folder);
  assert.equal(current.channelsFolder, f.history.context(OTHER).channelsFolder);
  assert.notEqual(current.threadFile, f.history.context(SIBLING).threadFile);
  assert.notEqual(current.folder, f.history.context(OTHER).folder);
  assert.notEqual(current.folder, f.history.context(PERSONAL).folder);
  assert.equal(f.history.context(PERSONAL).folder, f.history.context(`${PERSONAL};messageid=400`).folder);
  assert.equal(f.history.context(PERSONAL).channelsFolder, current.channelsFolder);
  const chats = new TestChatsRepo(f.db);
  const first = chats.insert({ baseConversationId: CURRENT, displayName: 'First' });
  const second = chats.insert({ baseConversationId: CURRENT, displayName: 'Second' });
  assert.notEqual(f.history.context(`test.${first.id}`).folder, current.folder);
  assert.equal(f.history.context(`test.${first.id}`).channelsFolder, undefined);
  assert.notEqual(f.history.context(`test.${first.id}`).folder, f.history.context(`test.${second.id}`).folder);
  assert.equal(f.history.context('missing-conversation'), undefined);
  assert.equal(dirname(dirname(current.threadFile)), current.folder);
});

test('native-readable files preserve full multiline originals and metadata without a result wrapper or truncation', async t => {
  const f = fixture(t);
  const text = 'Original workflow\n' + '完整正文'.repeat(2000) + '\nFINAL-MARKER';
  f.append('1000', CURRENT, text);
  f.append('1001', SIBLING, 'Sibling workflow');
  assert.equal(existsSync(f.history.context(CURRENT).threadFile), false, 'writes do not block the producer');
  await f.history.files.flush();
  const transcript = f.read(CURRENT);
  assert.ok(transcript.includes(text));
  assert.ok(transcript.startsWith('# '));
  assert.ok(transcript.includes(`Conversation ID: \`${CURRENT}\``));
  assert.ok(transcript.includes('## 1970-01-01T00:00:01.000Z | Owner'));
  assert.ok(transcript.includes('Message ID: `1000`'));
  assert.match(transcript, /Source: \[Open Teams thread\]\(https:\/\/teams\.microsoft\.com\//);
  assert.equal(readdirSync(dirname(f.history.context(CURRENT).threadFile)).length, 2);
  assert.doesNotMatch(f.read(CURRENT), /Sibling workflow/);
});

test('UTC root dates choose month folders while later replies and edits only update the header', async t => {
  const f = fixture(t);
  const started = Date.parse('2026-10-31T23:59:59.900Z');
  f.append('100', CURRENT, 'Root message', { ts: started });
  f.append('200', SIBLING, 'Next month root', { ts: Date.parse('2026-11-01T00:00:00.001Z') });
  await f.history.files.flush();
  const original = f.history.context(CURRENT);
  assert.equal(basename(original.threadFile),
    `20261031T235959Z_${createHash('sha256').update(CURRENT).digest('hex').slice(0, 12)}.md`);
  assert.equal(basename(dirname(original.threadFile)), '2026-10');
  assert.equal(basename(dirname(f.history.context(SIBLING).threadFile)), '2026-11');
  assert.equal(original.startTimeSource, 'recorded root message');
  f.append('posted', CURRENT, 'Later reply', { ts: Date.parse('2026-11-28T08:00:00Z'),
    source: 'bot', actorKind: 'bot', kind: 'botPosted', raw: { activity: { type: 'message' } } });
  f.bots.record({ messageId: '500', conversationId: CURRENT, replyEventId: 'posted', text: 'Later reply' });
  await f.history.files.flush();
  assert.equal(f.history.context(CURRENT).threadFile, original.threadFile);
  assert.match(f.read(CURRENT), /^Recorded start: 2026-10-31T23:59:59.900Z \(recorded root message\)$/m);
  assert.match(f.read(CURRENT), /^Last updated: 2026-11-28T08:00:00.000Z$/m);
  f.bots.recordEdit('500', 'Edited later reply');
  await f.history.files.flush();
  assert.equal(f.history.context(CURRENT).threadFile, original.threadFile);
  assert.match(f.read(CURRENT), /Edited later reply/);
  await f.history.close();
  const reopened = new LocalHistoryRepo(f.db, f.dir);
  try {
    await reopened.files.flush();
    assert.equal(reopened.context(CURRENT).threadFile, original.threadFile);
    assert.match(readFileSync(original.threadFile, 'utf8'), /Edited later reply/);
  } finally { await reopened.close(); }
});

test('unavailable roots use the first recorded visible message and fallback filenames move without stale copies', async t => {
  const f = fixture(t);
  const unrecorded = f.history.context(CURRENT);
  assert.equal(unrecorded.startTimeSource, 'first observed');
  f.append('first-reply', CURRENT, 'First available message', { ts: Date.parse('2026-11-02T03:04:05Z') });
  await f.history.files.flush();
  const first = f.history.context(CURRENT);
  assert.equal(first.startTimeSource, 'first recorded message');
  assert.match(basename(first.threadFile), /^20261102T030405Z_/);
  f.append('100', CURRENT, 'Recovered root', { ts: Date.parse('2026-10-30T01:02:03Z') });
  await f.history.files.flush();
  const root = f.history.context(CURRENT);
  assert.equal(root.startTimeSource, 'recorded root message');
  assert.match(basename(root.threadFile), /^20261030T010203Z_/);
  assert.equal(existsSync(first.threadFile), false);
  assert.ok(existsSync(root.threadFile));
  assert.equal(root.folder, first.folder, 'metadata keeps the default scope above all months');
});

test('editing a bot-authored root retains its original start date and month', async t => {
  const f = fixture(t);
  f.append('bot-root', CURRENT, 'Bot-authored root', { ts: Date.parse('2026-10-31T23:59:59Z'),
    source: 'bot', actorKind: 'bot', kind: 'botPosted', raw: { activity: { type: 'message' } } });
  f.bots.record({ messageId: '100', conversationId: CURRENT, replyEventId: 'bot-root', text: 'Bot-authored root' });
  await f.history.files.flush();
  const file = f.history.context(CURRENT).threadFile;
  f.bots.recordEdit('100', 'Updated bot-authored root');
  await f.history.files.flush();
  assert.equal(f.history.context(CURRENT).threadFile, file);
  assert.match(basename(file), /^20261031T235959Z_/);
  assert.match(f.read(CURRENT), /Updated bot-authored root/);
});

test('short-ID collisions fail explicitly and preserve the other thread file', async t => {
  const f = fixture(t);
  f.append('100', CURRENT, 'Keep current thread');
  await f.history.files.flush();
  const target = f.history.context(CURRENT).threadFile;
  const content = readFileSync(target, 'utf8');
  const context = f.history.context.bind(f.history);
  f.history.context = id => id === OTHER ? { ...context(id), threadFile: target } : context(id);
  try {
    f.append('300', OTHER, 'Do not replace another thread');
    await assert.rejects(f.history.files.flush(), /filename collision/);
    assert.equal(readFileSync(target, 'utf8'), content);
    f.db.prepare('DELETE FROM events WHERE id=?').run('300');
    await assert.rejects(f.history.files.flush(), /filename collision/);
    assert.equal(readFileSync(target, 'utf8'), content, 'an empty colliding thread cannot remove the other file');
    f.append('300', OTHER, 'Do not replace another thread');
  } finally {
    f.history.context = context;
    await f.history.files.flush();
  }
  assert.match(f.read(OTHER), /Do not replace another thread/);
});

test('asynchronous export tracks delivered edits, removals and thread moves', async t => {
  const f = fixture(t);
  f.append('incoming', CURRENT, 'move this original');
  await f.history.files.flush();
  f.events.reparent('incoming', OTHER);
  await f.history.files.flush();
  assert.equal(existsSync(f.history.context(CURRENT).threadFile), false);
  assert.match(f.read(OTHER), /move this original/);
  f.append('posted', SIBLING, 'old reply', { source: 'bot', actorKind: 'bot', kind: 'botPosted',
    raw: { activity: { type: 'message' } } });
  f.bots.record({ messageId: '500', conversationId: SIBLING, replyEventId: 'posted', text: 'old reply' });
  f.bots.recordEdit('500', 'current delivered reply');
  await f.history.files.flush();
  assert.match(f.read(SIBLING), /current delivered reply/);
  assert.doesNotMatch(f.read(SIBLING), /old reply/);
  f.bots.remove('500');
  await f.history.files.flush();
  assert.equal(existsSync(f.history.context(SIBLING).threadFile), false);
});

test('rolled-back input, SDK execution and private deliveries never enter the exported conversation', async t => {
  const f = fixture(t);
  f.append('visible', CURRENT, 'Visible conversation');
  f.append('sdk', CURRENT, 'SDK-PRIVATE', { raw: { event: { provenanceSource: 'system' } } });
  f.append('private', CURRENT, 'TARGETED-PRIVATE', { source: 'bot', actorKind: 'bot', kind: 'botPosted',
    raw: { activity: { type: 'message', recipient: { id: 'owner' } } } });
  f.bots.record({ messageId: '501', conversationId: CURRENT, replyEventId: 'private', text: 'TARGETED-PRIVATE' });
  assert.throws(f.db.transaction(() => { f.append('rollback', CURRENT, 'ROLLED-BACK'); throw new Error('rollback'); }));
  await f.history.files.flush();
  assert.match(f.read(CURRENT), /Visible conversation/);
  assert.doesNotMatch(f.read(CURRENT), /SDK-PRIVATE|TARGETED-PRIVATE|ROLLED-BACK/);
});

test('startup rebuilds source-backed files and removes managed orphan and legacy flat transcripts', async t => {
  const f = fixture(t);
  f.append('1000', CURRENT, 'retained original');
  await f.history.close();
  const file = f.history.context(CURRENT).threadFile;
  const legacy = join(f.dir, 'chat-history', 'a'.repeat(64) + '.txt');
  const orphan = join(f.history.context(OTHER).folder, 'b'.repeat(64) + '.txt');
  const flat = join(f.history.context(CURRENT).folder, createHash('sha256').update(CURRENT).digest('hex') + '.md');
  const datedOrphan = join(f.history.context(CURRENT).folder, '2026-09', '20260901T000000Z_abcdef012345.md');
  mkdirSync(dirname(orphan), { recursive: true });
  mkdirSync(dirname(datedOrphan), { recursive: true });
  writeFileSync(legacy, 'legacy cached content');
  writeFileSync(orphan, 'orphan cached content');
  writeFileSync(flat, 'legacy flat thread');
  writeFileSync(datedOrphan, 'orphan month thread');
  const unrelated = join(dirname(datedOrphan), 'notes.md');
  writeFileSync(unrelated, 'Keep unrelated user files');
  rmSync(file);
  const reopened = new LocalHistoryRepo(f.db, f.dir);
  try {
    await reopened.files.flush();
    assert.match(readFileSync(file, 'utf8'), /retained original/);
    assert.equal(existsSync(legacy), false);
    assert.equal(existsSync(orphan), false);
    assert.equal(existsSync(flat), false);
    assert.equal(existsSync(datedOrphan), false);
    assert.equal(readFileSync(unrelated, 'utf8'), 'Keep unrelated user files');
  } finally { await reopened.close(); }
});

test('test-chat export contains only its own original messages', async t => {
  const f = fixture(t);
  const chats = new TestChatsRepo(f.db);
  const first = chats.insert({ baseConversationId: CURRENT, displayName: 'First' });
  const second = chats.insert({ baseConversationId: CURRENT, displayName: 'Second' });
  const events = new TestChatEventsRepo(f.db);
  events.append({ testChatId: first.id, source: 'user', actorKind: 'user', actorName: 'Owner',
    kind: 'message', text: 'First sandbox original' });
  events.append({ testChatId: second.id, source: 'user', actorKind: 'user', actorName: 'Owner',
    kind: 'message', text: 'Other sandbox original' });
  f.append('1000', CURRENT, 'Production original');
  await Promise.all([f.history.files.flush(), f.history.files.flush()]);
  assert.match(f.read(`test.${first.id}`), /First sandbox original/);
  assert.doesNotMatch(f.read(`test.${first.id}`), /Other sandbox original|Production original/);
});

test('a 6000-pair thread is exported within the existing two-second responsiveness budget', async t => {
  const f = fixture(t);
  f.db.transaction(() => {
    for (let index = 0; index < 6000; index++) {
      f.append(String(10000 + index * 2), CURRENT, `Owner workflow ${index}`);
      f.append(String(10001 + index * 2), CURRENT, `Delivered workflow ${index}`, {
        source: 'bot', actorKind: 'bot', kind: 'botPosted', raw: { activity: { type: 'message' } },
      });
      f.bots.record({ messageId: String(30000 + index), conversationId: CURRENT,
        replyEventId: String(10001 + index * 2), text: `Delivered workflow ${index}` });
    }
  })();
  const started = performance.now();
  await f.history.files.flush();
  const elapsed = performance.now() - started;
  assert.ok(f.read(CURRENT).includes('Delivered workflow 5999'));
  assert.ok(elapsed < 2000, `Export took ${Math.round(elapsed)}ms`);
});
