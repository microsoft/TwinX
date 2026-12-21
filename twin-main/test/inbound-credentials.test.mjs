// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { Orchestrator } from '../dist/agent/orchestrator.js';
import { defaultReactionLimiter } from '../dist/agent/reaction-ack.js';
import { migrate, openDb } from '../dist/db.js';
import { BotMessagesRepo } from '../dist/repo/bot-messages.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { EventsRepo } from '../dist/repo/events.js';
import { PendingEventsRepo } from '../dist/repo/pending-events.js';
import { SessionsRepo } from '../dist/repo/sessions.js';
import { SchedulesRepo } from '../dist/schedule/repo.js';
import { handleActivity } from '../dist/server.js';

function fixture(t, kind = 'personal') {
  const db = openDb(':memory:');
  migrate(db);
  const conversations = new ConversationsRepo(db), events = new EventsRepo(db);
  const botMessages = new BotMessagesRepo(db), pendingEvents = new PendingEventsRepo(db);
  const owner = '11111111-1111-4111-8111-111111111111';
  const id = kind === 'personal' ? 'a:chat' : '19:group@thread.v2';
  const serviceUrl = 'https://example.test/';
  conversations.upsertOnActivity({ id, kind, serviceUrl });
  conversations.setEnabled(id, true);
  const replies = [], turns = [], reactions = [];
  t.mock.method(defaultReactionLimiter, 'tryTake', () => true);
  const relay = { async reactActivity(request) { reactions.push(request); return {}; } };
  const orchestrator = new Orchestrator({
    conversations, events, botMessages, pendingEvents, ownerAadId: owner, ownerUpn: 'owner@example.test',
    sessions: new SessionsRepo(db), schedules: new SchedulesRepo(db),
    relay: { async sendActivity({ activity }) { replies.push(activity); return { messageId: 'reply' }; } },
    createWorker: () => ({
      isBusy: () => false, isTurnInFlight: () => false, hasLiveSession: () => false,
      currentSessionId: () => undefined, currentActor: () => undefined,
      pushUserTurn(text) { turns.push(text); }, shutdown() {}, async shutdownAndWait() {},
    }),
    log() {},
  });
  t.after(async () => { await orchestrator.shutdown(); db.close(); });
  const warnings = t.mock.method(console, 'warn', () => {});
  let sequence = 0;
  async function send(text, extra = {}) {
    const activityId = String(++sequence);
    await handleActivity({ id: activityId, receivedAt: new Date().toISOString(), activity: {
      id: activityId, type: 'message', serviceUrl, conversation: { id, conversationType: kind },
      from: { aadObjectId: owner }, text, ...extra,
    } }, { orchestrator, conversations, events, botMessages, users: { recordSeen() {} } }, owner, { relay });
    return events.get(activityId);
  }
  return { send, replies, turns, reactions, warnings, pending: () => pendingEvents.depth(id) };
}

const value = 'synthetic' + '7Z'.repeat(12);
test('Teams blocks credentials before history or worker admission and reports only the category', async t => {
  const f = fixture(t);
  const cases = [
    ['PEM private key', `-----BEGIN RSA PRIVATE KEY-----\n${value}\n-----END RSA PRIVATE KEY-----`],
    ['JWT', `eyJ${value}.payload.signature`],
    ...['ghp_', 'gho_', 'ghu_', 'ghs_', 'ghr_', 'github_pat_'].map(prefix => ['GitHub token', prefix + value]),
    ['API key', 'sk-' + value],
    ['AWS access key', 'AKIA' + 'Z9'.repeat(8)],
    ['authorization token', `Authorization: Bearer ${value}`],
    ['authorization token', `Authorization: Basic ${value}==`],
    ['authorization token', `Bearer ${value}`],
    ['authorization token', 'Bearer ' + 'abcdef'.repeat(6)],
    ['authorization token', `Basic ${value}==`],
    ['authorization token', `Basic ${Buffer.from('alice:synthetic-pass').toString('base64')}`],
    ['authorization token', `Basic ${Buffer.from('user:pass').toString('base64')}.`],
    ['Azure connection string', `DefaultEndpointsProtocol=https;AccountName=test;AccountKey=${value}==;`],
    ['Azure connection string', `Endpoint=sb://example.test/;SharedAccessKey=${value}`],
    ['URL password', `https://user:${value}@example.test/`],
    ...['sig', 'SharedAccessSignature', 'X-Amz-Signature', 'access_token', 'api_key'].map(key =>
      ['signed URL or URL token', `https://example.test/path?x=1&${key}=${value}`]),
  ];
  for (const [category, text] of cases) {
    assert.equal(await f.send(`private context: ${text}`), undefined);
    assert.equal(f.replies.length, 1);
    const reply = f.replies.pop();
    assert.ok(reply.text.includes(category), category);
    assert.match(reply.text, /delete.*rotate.*resend/i);
    const warning = f.warnings.mock.calls.at(-1).arguments;
    assert.ok(warning.join(' ').includes(category));
    const output = JSON.stringify([reply, warning]);
    for (const raw of [text, value, 'private context']) assert.ok(!output.includes(raw));
  }
  assert.equal(f.pending(), 0);
  assert.deepEqual(f.turns, []);
  assert.deepEqual(f.reactions, []);
  await f.send('resending without credentials');
  assert.equal(f.turns.length, 1);
  assert.equal(f.reactions.length, 1);
});

test('credential discussions and examples still receive normal acknowledgements and worker turns', async t => {
  const f = fixture(t);
  for (const text of ['password reset and API token rotation', 'Explain Basic authentication.',
    'Explain Basic authentication/authorization.', 'Explain basic XMLHttpRequest usage.',
    'Explain Bearer authentication.', 'Explain Bearer authentication/authorization.',
    'Explain Bearer XMLHttpRequest usage.', 'How does Bearer authorization work?', 'Authorization: Bearer ...',
    'Explain the Authorization: Bearer token format', 'https://user:[redacted]@example.test',
    'Authorization: Bearer <your-token>', 'https://example.test/?api_key=YOUR_API_KEY',
    'https://example.test/?sig=[redacted]', 'https://example.test/docs?topic=token']) {
    await f.send(text);
    assert.ok(f.turns.at(-1).includes(text));
    assert.equal(f.reactions.length, f.turns.length);
  }
  assert.deepEqual(f.replies, []);
});

test('quoted previews, hidden links and thread subjects are screened independently of the body', async t => {
  const f = fixture(t);
  for (const extra of [
    { entities: [{ type: 'quotedReply', text: `Bearer ${value}` }] },
    { attachments: [{ contentType: 'text/html', content: `<a href="https://example.test/?sig=${value}">file</a>` }] },
    { topicName: `ghp_${value}` },
  ]) assert.equal(await f.send('please review', extra), undefined);
  assert.equal(f.replies.length, 3);
  assert.deepEqual(f.turns, []);
  assert.ok(!JSON.stringify(f.replies).includes(value));
});

test('unaddressed group credentials never become catch-up context or trigger a public warning', async t => {
  const f = fixture(t, 'groupChat');
  assert.equal(await f.send(`ghp_${value}`), undefined);
  assert.deepEqual(f.reactions, []);
  assert.deepEqual(f.replies, []);
  assert.deepEqual(f.turns, []);
});

test('addressed group credentials get a warning without a reaction', async t => {
  const f = fixture(t, 'groupChat');
  const recipient = { id: '28:bot' };
  assert.equal(await f.send(`<at>Bot</at> ghp_${value}`, {
    recipient, entities: [{ type: 'mention', text: '<at>Bot</at>', mentioned: recipient }],
  }), undefined);
  assert.deepEqual(f.reactions, []);
  assert.equal(f.replies.length, 1);
  assert.match(f.replies[0].text, /GitHub token/);
  assert.deepEqual(f.turns, []);
});
