// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Unit tests for the global "message editing" setting (default OFF) and its
// effect on the composed main prompt.
//
// Dependency-free: Node's built-in test runner against the COMPILED output in
// dist/. Covers:
//   - resolveMessageEditingEnabled: only `true` → true; undefined/false → false
//   - patchLocalOverridesMessageEditing + readMessageEditingEnabled round-trip
//     (temp dir), and that it coexists with an existing whitelisted key
//   - composeMainPrompt: the response-format-edit section is included ONLY when
//     responseFormatEditPart is passed (i.e. editing is enabled)
//
// Run with `npm test` (which builds first) or, after a build, `node --test test/`.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import {
  resolveMessageEditingEnabled,
  patchLocalOverridesMessageEditing,
  readMessageEditingEnabled,
  patchLocalOverridesCopilotSubagentTracker,
} from '../dist/config.js';
import { composeMainPrompt } from '../dist/agent-files/index.js';
import { openDb, migrate } from '../dist/db.js';
import { BotMessagesRepo } from '../dist/repo/bot-messages.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { ConversationMembersRepo } from '../dist/repo/conversation-members.js';
import { SessionsRepo } from '../dist/repo/sessions.js';
import { EventsRepo } from '../dist/repo/events.js';
import { MessageChecks } from '../dist/agent/message-checks.js';
import { Orchestrator } from '../dist/agent/orchestrator.js';

test('resolveMessageEditingEnabled defaults to false; only true → true', () => {
  assert.equal(resolveMessageEditingEnabled(undefined), false);
  assert.equal(resolveMessageEditingEnabled(false), false);
  assert.equal(resolveMessageEditingEnabled(true), true);
});

function pathsIn(dir) {
  return {
    dataDir: dir,
    configPath: join(dir, 'config.json'),
    overridesPath: join(dir, 'local-overrides.json'),
    tokenCachePath: join(dir, 'token-cache.json'),
  };
}

test('patch + read message-editing round-trips and defaults to false', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-me-'));
  try {
    const paths = pathsIn(dir);
    // No overrides file yet → default false.
    assert.equal(await readMessageEditingEnabled(paths), false);

    await patchLocalOverridesMessageEditing(paths, { enabled: true });
    assert.equal(await readMessageEditingEnabled(paths), true);

    await patchLocalOverridesMessageEditing(paths, { enabled: false });
    assert.equal(await readMessageEditingEnabled(paths), false);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('message-editing patch coexists with another whitelisted override', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-me-'));
  try {
    const paths = pathsIn(dir);
    await patchLocalOverridesCopilotSubagentTracker(paths, { mode: 'off' });
    await patchLocalOverridesMessageEditing(paths, { enabled: true });
    // Both survive the shallow merge.
    assert.equal(await readMessageEditingEnabled(paths), true);
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

// ---- composition ----------------------------------------------------------

function part(name, raw) {
  return { name, title: name, description: name, filePath: `agents/parts/${name}.md`, raw };
}

function baseInput(extra) {
  return {
    mainDef: { slug: 'default', filePath: 'agents/main/default.md', raw: '', frontmatter: {}, body: 'PERSONA' },
    subRegistry: [],
    ownerUpn: 'owner@example.com',
    ownerAadId: 'oid-123',
    twinCtxPart: part('twin-ctx', 'TWINCTX'),
    accessControlPart: part('access-control', 'ACCESS'),
    responseFormatPart: part('response-format', 'RESPONSE FORMAT BASE'),
    ...extra,
  };
}

test('composeMainPrompt omits the edit section when editing is OFF', () => {
  const { composed, sections } = composeMainPrompt(baseInput());
  assert.ok(composed.includes('RESPONSE FORMAT BASE'));
  assert.ok(!sections.some((s) => s.id === 'response-format-edit'), 'no edit section when part omitted');
});

test('composeMainPrompt includes the edit section right after response-format when ON', () => {
  const { composed, sections } = composeMainPrompt(
    baseInput({ responseFormatEditPart: part('response-format-edit', 'EDIT INSTRUCTIONS') }),
  );
  assert.ok(composed.includes('EDIT INSTRUCTIONS'));
  const ids = sections.map((s) => s.id);
  const rf = ids.indexOf('response-format');
  const rfe = ids.indexOf('response-format-edit');
  assert.ok(rf >= 0 && rfe === rf + 1, 'edit section immediately follows response-format');
});

test('XML edits use the original local reply, respect review and never update a different conversation', async t => {
  const db = openDb(':memory:');
  migrate(db);
  const conversations = new ConversationsRepo(db), sessions = new SessionsRepo(db);
  const events = new EventsRepo(db), botMessages = new BotMessagesRepo(db);
  const reviewed = [], sent = [], updated = [];
  let verdict = 'pass';
  const checks = new MessageChecks(events, {}, {
    async shutdown() {},
    async check(candidate) {
      reviewed.push({ context: JSON.parse(candidate.context), text: JSON.parse(candidate.text).text });
      return { verdict, code: 'completed', credits: { status: 'unknown' } };
    },
  }, async () => {});
  await checks.configure({ mode: 'on' }, true);
  const id = '19:group@thread.v2', sessionId = 'business-session';
  conversations.upsertOnActivity({ id, kind: 'groupChat', serviceUrl: 'https://example.test/' });
  sessions.upsert(id, sessionId);
  events.markAuthorizationSession(id, sessionId);
  const host = new Orchestrator({
    ownerUpn: 'owner@example.test', ownerAadId: '11111111-1111-4111-8111-111111111111',
    botAppId: '22222222-2222-4222-8222-222222222222', messageEditingEnabled: true,
    conversations, sessions, events, botMessages, members: new ConversationMembersRepo(db), messageChecks: checks,
    relay: {
      async sendActivity(req) { sent.push(req); return { messageId: `sent-${sent.length}` }; },
      async updateActivity(req) { updated.push(req); return { messageId: req.messageId }; },
    },
  });
  host.workers.set(id, { worker: {
    currentSessionId: () => sessionId, currentModelId: async () => 'test-model',
    capturedCreditIdentity: () => null, reviewSource: () => ({ sessionId }),
    publicationGuard: () => ({ current: () => true, dispose() {} }),
  } });
  t.after(async () => { host.workers.clear(); await host.shutdown(); db.close(); });
  const deliver = raw => host.handleAssistantMessage(conversations.getEffective(id), raw);
  await deliver('<reply ref="status">Started</reply>');
  assert.equal(botMessages.findByRef(id, 'status')?.messageId, 'sent-1');
  await deliver('<edit ref="status">Investigating: open, open</edit>');
  await deliver('<edit ref="status" mode="patch"><find>open</find><replace>$& resolved</replace></edit>');
  const final = 'Investigating: $& resolved, open';
  assert.deepEqual(updated.map(req => [req.messageId, req.activity.text]),
    [['sent-1', 'Investigating: open, open'], ['sent-1', final]]);
  assert.deepEqual(reviewed.slice(1).map(r => [r.context.action, r.context.messageId, r.text]),
    [['update', 'sent-1', 'Investigating: open, open'], ['update', 'sent-1', final]]);
  botMessages.record({ messageId: 'other', replyEventId: 'other-event', conversationId: 'foreign', ref: 'other', text: 'Original' });
  await deliver('<edit ref="other" mode="patch"><find>Original</find><replace>Changed</replace></edit>');
  await deliver('<edit ref="other">Local fallback</edit>');
  assert.equal(botMessages.getByMessageId('other').text, 'Original');
  assert.equal(sent.length, 2);
  assert.equal(sent[1].conversationId, id);
  host.setMessageEditingEnabled(false);
  await deliver('<edit ref="status">Unrequested overwrite</edit><reply ref="disabled">Separate reply</reply>');
  assert.equal(updated.length, 2);
  assert.equal(sent.at(-1).activity.text, 'Separate reply');
  assert.equal(botMessages.findByRef(id, 'disabled'), null);
  host.setMessageEditingEnabled(true);
  verdict = 'needs_review';
  await deliver('<edit ref="status">Blocked</edit>');
  await deliver('<edit ref="status" mode="patch"><find>open</find><replace>Blocked</replace></edit>');
  assert.deepEqual(reviewed.slice(-2).map(r => r.text), ['Blocked', 'Investigating: $& resolved, Blocked']);
  assert.equal(updated.length, 2);
  assert.equal(botMessages.findByRef(id, 'status').text, final);
});
