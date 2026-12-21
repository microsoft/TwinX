// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Unit tests for multi-envelope parsing (`parseAssistantMessages`) and the
// monologue-filter decision (`isFilteredByMonologueFilter`).
//
// Dependency-free: Node's built-in test runner against the COMPILED output in
// dist/. Covers (see task requirements):
//   - single JSON envelope (fast path)
//   - multiple JSON envelopes in one raw text, in order
//   - mixed plain-text + JSON (surrounding prose is ignored, JSON wins)
//   - malformed JSON among otherwise-valid objects (skip the bad one, keep
//     the good ones — never lose a valid message)
//   - ordering is always preserved
//   - pure plain text (no JSON anywhere) → single prose-fallback envelope
//   - parseAssistantMessage (singular) stays backward compatible: returns the
//     FIRST envelope of parseAssistantMessages
//   - isFilteredByMonologueFilter: toggle off/on × prose-fallback/envelope/repaired
//   - real-shape-derived fixtures from read-only production/test-instance DB
//     + session-transcript inspection (sanitized/synthetic content, same
//     STRUCTURE as what was actually observed): a fenced envelope with
//     multi-level nested objects (card/image content), a single fence
//     wrapping two concatenated envelopes, a fenced envelope mixed with a
//     bare one in the same message, and two valid envelopes separated by a
//     large monologue/process prose block (confirmed real pattern:
//     an early no-op envelope, a long planning narration, then the real
//     reply envelope)
//   - escaped quotes / braces inside string content don't confuse the
//     balanced-brace scanner
//
// Run with `npm test` (which builds first) or, after a build, `node --test test/`.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import {
  parseAssistantMessage,
  parseAssistantMessages,
  isFilteredByMonologueFilter,
} from '../dist/agent/response-envelope.js';

// ---- single JSON ------------------------------------------------------

test('single JSON envelope: fast path, parseMode envelope', () => {
  const raw = JSON.stringify({ type: 'send', content: 'hello' });
  const messages = parseAssistantMessages(raw);
  assert.equal(messages.length, 1);
  assert.equal(messages[0].parseMode, 'envelope');
  assert.equal(messages[0].envelope.type, 'send');
  assert.equal(messages[0].envelope.content, 'hello');
});

test('parseAssistantMessage (singular) stays backward compatible with a single envelope', () => {
  const raw = JSON.stringify({ type: 'send', content: 'hello' });
  const { envelope, parseMode } = parseAssistantMessage(raw);
  assert.equal(parseMode, 'envelope');
  assert.equal(envelope.type, 'send');
  assert.equal(envelope.content, 'hello');
});

// ---- multiple JSON in one output --------------------------------------

test('multiple JSON envelopes in one output are ALL parsed, in order (no silent loss)', () => {
  const first = { type: 'send', content: 'first message' };
  const second = { type: 'send', content: 'second message' };
  const raw = JSON.stringify(first) + '\n' + JSON.stringify(second);
  const messages = parseAssistantMessages(raw);
  assert.equal(messages.length, 2);
  assert.equal(messages[0].envelope.content, 'first message');
  assert.equal(messages[1].envelope.content, 'second message');
  // Neither is the fast-path 'envelope' mode (the whole text isn't one valid
  // JSON document) — both come from the extraction path.
  assert.equal(messages[0].parseMode, 'repaired');
  assert.equal(messages[1].parseMode, 'repaired');
});

test('three JSON envelopes stay in original order (text, image-in-markdown, edit)', () => {
  const a = { type: 'send', content: 'part A' };
  const b = { type: 'send', content: 'part B\n\n![pic](https://example.com/x.png)' };
  const c = { type: 'edit', ref: 'r1', mode: 'full', content: 'revised' };
  const raw = `${JSON.stringify(a)}${JSON.stringify(b)}${JSON.stringify(c)}`;
  const messages = parseAssistantMessages(raw);
  assert.equal(messages.length, 3);
  assert.equal(messages[0].envelope.content, 'part A');
  assert.equal(messages[1].envelope.content, 'part B\n\n![pic](https://example.com/x.png)');
  assert.equal(messages[2].envelope.type, 'edit');
  assert.equal(messages[2].envelope.ref, 'r1');
});

// ---- mixed plain-text + JSON -------------------------------------------

test('mixed plain-text + JSON: surrounding prose is ignored, the embedded envelope is used', () => {
  const raw = `Sure thing, here you go:\n${JSON.stringify({ type: 'send', content: 'the actual reply' })}\nHope that helps!`;
  const messages = parseAssistantMessages(raw);
  assert.equal(messages.length, 1);
  assert.equal(messages[0].parseMode, 'repaired');
  assert.equal(messages[0].envelope.content, 'the actual reply');
});

test('mixed plain-text + multiple JSON objects: both envelopes extracted, prose dropped', () => {
  const raw = `intro prose ${JSON.stringify({ type: 'send', content: 'one' })} middle prose ${JSON.stringify({ type: 'send', content: 'two' })} trailing prose`;
  const messages = parseAssistantMessages(raw);
  assert.equal(messages.length, 2);
  assert.equal(messages[0].envelope.content, 'one');
  assert.equal(messages[1].envelope.content, 'two');
});

// ---- malformed JSON among valid ones -----------------------------------

test('malformed JSON candidate is skipped; valid envelopes around it are still delivered', () => {
  const good1 = { type: 'send', content: 'good one' };
  const good2 = { type: 'send', content: 'good two' };
  // {not valid json} is balanced-brace but not parseable JSON.
  const raw = `${JSON.stringify(good1)} {not valid json} ${JSON.stringify(good2)}`;
  const messages = parseAssistantMessages(raw);
  assert.equal(messages.length, 2);
  assert.equal(messages[0].envelope.content, 'good one');
  assert.equal(messages[1].envelope.content, 'good two');
});

test('schema-invalid object (unknown op) among valid ones is skipped, valid ones kept', () => {
  const good = { type: 'send', content: 'kept' };
  const invalidOp = { type: 'not-a-real-op', content: 'dropped' };
  const raw = `${JSON.stringify(invalidOp)} ${JSON.stringify(good)}`;
  const messages = parseAssistantMessages(raw);
  assert.equal(messages.length, 1);
  assert.equal(messages[0].envelope.content, 'kept');
});

// ---- pure plain text (existing prose-fallback behavior) -----------------

test('pure plain text with no JSON anywhere falls back to a single prose send', () => {
  const raw = 'Just a plain sentence, no JSON here at all.';
  const messages = parseAssistantMessages(raw);
  assert.equal(messages.length, 1);
  assert.equal(messages[0].parseMode, 'prose-fallback');
  assert.equal(messages[0].envelope.type, 'send');
  assert.equal(messages[0].envelope.content, raw);
});

test('all-malformed text (braces present but nothing valid) falls back to prose of the whole text', () => {
  const raw = 'Here is some pseudo-json {not real} and more text.';
  const messages = parseAssistantMessages(raw);
  assert.equal(messages.length, 1);
  assert.equal(messages[0].parseMode, 'prose-fallback');
  assert.equal(messages[0].envelope.content, raw);
});

test('empty text yields a single silent envelope', () => {
  const messages = parseAssistantMessages('   ');
  assert.equal(messages.length, 1);
  assert.equal(messages[0].envelope.type, 'silent');
});

// ---- code-fenced multi-JSON ---------------------------------------------

test('multiple code-fenced JSON blocks are all extracted, in order', () => {
  const raw = [
    '```json',
    JSON.stringify({ type: 'send', content: 'fenced one' }),
    '```',
    'some text between',
    '```json',
    JSON.stringify({ type: 'send', content: 'fenced two' }),
    '```',
  ].join('\n');
  const messages = parseAssistantMessages(raw);
  assert.equal(messages.length, 2);
  assert.equal(messages[0].envelope.content, 'fenced one');
  assert.equal(messages[1].envelope.content, 'fenced two');
});

// ---- isFilteredByMonologueFilter -----------------------------------

test('isFilteredByMonologueFilter: off never filters, regardless of parseMode', () => {
  assert.equal(isFilteredByMonologueFilter('prose-fallback', false), false);
  assert.equal(isFilteredByMonologueFilter('envelope', false), false);
  assert.equal(isFilteredByMonologueFilter('repaired', false), false);
});

test('isFilteredByMonologueFilter: on (the default) filters ONLY prose-fallback, never a valid JSON envelope', () => {
  assert.equal(isFilteredByMonologueFilter('prose-fallback', true), true);
  assert.equal(isFilteredByMonologueFilter('envelope', true), false);
  assert.equal(isFilteredByMonologueFilter('repaired', true), false);
});

// ---- real-shape-derived fixtures (from sanitized DB/log structural review) --
//
// The following fixtures reproduce STRUCTURAL shapes confirmed by read-only
// inspection of both the primary (:7321) and isolated test (:7331) instances'
// sqlite DBs and `~/.copilot/session-state/<id>/events.jsonl` transcripts —
// content is synthetic, but the shape (nesting depth, separators, envelope
// sequencing) matches what was actually observed.

test('a single fenced envelope with deeply nested content (card-like) is extracted whole, not truncated at the first inner brace', () => {
  const envelope = {
    type: 'send',
    content: {
      card: {
        type: 'AdaptiveCard',
        body: [
          { type: 'TextBlock', text: 'hello' },
          { type: 'Container', items: [{ type: 'TextBlock', text: 'nested' }] },
        ],
        actions: [{ type: 'Action.Submit', title: 'OK', data: { id: 1 } }],
      },
      fallbackText: 'hello',
    },
  };
  const raw = '```json\n' + JSON.stringify(envelope) + '\n```';
  const messages = parseAssistantMessages(raw);
  assert.equal(messages.length, 1);
  assert.deepEqual(messages[0].envelope.content.card, envelope.content.card);
});

test('a single code fence wrapping TWO concatenated top-level objects still yields both envelopes (not one unparseable blob)', () => {
  const a = { type: 'send', content: 'fenced part A' };
  const b = { type: 'send', content: 'fenced part B' };
  const raw = '```json\n' + JSON.stringify(a) + JSON.stringify(b) + '\n```';
  const messages = parseAssistantMessages(raw);
  assert.equal(messages.length, 2);
  assert.equal(messages[0].envelope.content, 'fenced part A');
  assert.equal(messages[1].envelope.content, 'fenced part B');
});

test('a fenced envelope mixed with a bare envelope in the same message: both are extracted, in order', () => {
  const fenced = { type: 'send', content: 'fenced reply' };
  const bare = { type: 'silent' };
  const raw = 'intro\n```json\n' + JSON.stringify(fenced) + '\n```\nmiddle prose\n' + JSON.stringify(bare);
  const messages = parseAssistantMessages(raw);
  assert.equal(messages.length, 2);
  assert.equal(messages[0].envelope.content, 'fenced reply');
  assert.equal(messages[1].envelope.type, 'silent');
});

test('two valid envelopes separated by a LARGE monologue/process prose block are both kept, in order (confirmed real pattern)', () => {
  const first = { type: 'silent' };
  const second = { type: 'edit', ref: 'r9', mode: 'full', content: 'final revised reply' };
  const cotBlock = [
    '<current_datetime>2026-07-10T16:41:00.000+08:00</current_datetime>',
    '## Plan',
    '1. Dispatch the sub-agent and wait.',
    '2. Once it reports back, revise the earlier message with the real result.',
    'x'.repeat(1200), // pad well past any reasonable single-object scan window
  ].join('\n');
  const raw = `${JSON.stringify(first)}\n${cotBlock}\n${JSON.stringify(second)}`;
  const messages = parseAssistantMessages(raw);
  assert.equal(messages.length, 2);
  assert.equal(messages[0].envelope.type, 'silent');
  assert.equal(messages[1].envelope.type, 'edit');
  assert.equal(messages[1].envelope.content, 'final revised reply');
});

test('escaped quotes and braces inside string content do not confuse the balanced-brace scanner', () => {
  const raw = JSON.stringify({ type: 'send', content: 'she said "use {curly} braces" in the reply' });
  const messages = parseAssistantMessages(raw);
  assert.equal(messages.length, 1);
  assert.equal(messages[0].envelope.content, 'she said "use {curly} braces" in the reply');
});

test('two envelopes each with quoted/braced content, back to back, are both extracted correctly', () => {
  const a = { type: 'send', content: 'first: "quoted" text' };
  const b = { type: 'send', content: 'second: {braces} and "quotes"' };
  const raw = JSON.stringify(a) + JSON.stringify(b);
  const messages = parseAssistantMessages(raw);
  assert.equal(messages.length, 2);
  assert.equal(messages[0].envelope.content, 'first: "quoted" text');
  assert.equal(messages[1].envelope.content, 'second: {braces} and "quotes"');
});
