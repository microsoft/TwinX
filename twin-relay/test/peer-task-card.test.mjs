// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { Activity } from '@microsoft/agents-activity';
import { composePeerTaskActivity } from '../dist/peer/task-card.js';

const TARGET = 'bbbbbbbb-bbbb-4bbb-8bbb-bbbbbbbbbbbb';
const recipient = { botId: TARGET, mri: `28:${TARGET}`, displayName: 'Target <&> **Twin**' };
const request = { kind: 'request', senderName: 'Source `Twin`', requestId: 'request-123' };
const result = { kind: 'result', senderName: 'Executor Twin', taskId: 'central-task-123' };
const content = (activity) => activity.attachments[0].content;
const textOf = (block) => block.inlines.map((run) => run.text).join('');
const bodyOf = (activity) => textOf(content(activity).body.at(-1));

test('Task request and result cards have qualified actors, distinct stages and real identifiers', () => {
  for (const display of [request, result]) {
    const activity = composePeerTaskActivity(recipient, 'Task text', display);
    const card = content(activity);
    assert.equal(activity.attachments[0].contentType, 'application/vnd.microsoft.card.adaptive');
    assert.equal(card.type, 'AdaptiveCard');
    assert.equal(card.version, '1.2');
    assert.equal(activity.text, undefined);
    assert.match(activity.summary, /^A2A Task - /);
    assert.equal(activity.entities, undefined);
    assert.deepEqual(card.msteams, { width: 'Full' });
    assert.equal(card.actions, undefined);
    assert.equal(textOf(card.body[1]), `From: ${display.senderName}`);
    assert.equal(textOf(card.body[2]), `To: ${recipient.displayName}`);
    assert.equal(bodyOf(activity), 'Task text');
  }
  const pending = content(composePeerTaskActivity(recipient, 'Task text', request)).body.map(textOf);
  assert.equal(pending[0], 'A2A Task - Request');
  assert.equal(pending[3], 'Status: Submission unconfirmed');
  assert.equal(pending[4], 'Request ID: request-123');
  assert.equal(pending.some((line) => line.startsWith('Task ID:')), false);
  const completed = content(composePeerTaskActivity(recipient, 'Task text', result)).body.map(textOf);
  assert.equal(completed[0], 'A2A Task - Result');
  assert.equal(completed[3], 'Status: Completed');
  assert.equal(completed[4], 'Task ID: central-task-123');
});

test('Task cards preserve literal markup, all line endings, blank lines and host expressions', () => {
  const text = '<&> **literal** _plain_ `code` [link](https://example.test)\r\n\r\n'
    + '  indented\nnext\rlast\n{{DATE(2026-10-26T00:00:00Z, SHORT)}} {{TIME(2026-10-26T00:00:00Z)}}';
  for (const display of [request, result]) {
    const activity = composePeerTaskActivity(recipient, text, display);
    assert.equal(bodyOf(activity).replace(/\u00a0/g, ' '), text);
    assert.equal(content(activity).body.every((block) => block.type === 'RichTextBlock'), true);
    assert.equal(content(activity).body.at(-1).inlines.every((run) => !run.text.includes('{{')), true);
    assert.equal(JSON.stringify(activity).includes('selectAction'), false);
  }
});

test('Task body handles stay literal, including code indentation and canonical recipient tokens', () => {
  for (const separator of [' ', '\n', '\r\n', '\r']) {
    const input = `@[Alias](28:${TARGET.toUpperCase()})${separator}literal <&>\nsecond line`;
    assert.equal(bodyOf(composePeerTaskActivity(recipient, input, result)).replace(/\u00a0/g, ' '), input);
  }
  for (const input of [
    `@[Other](28:aaaaaaaa-aaaa-4aaa-8aaa-aaaaaaaaaaaa) untouched`,
    `@[Long](28:${TARGET}_extra) untouched`,
    `@[Long](28:${TARGET}@tenant.example) untouched`,
    `\`@[Code](28:${TARGET})\``,
    `\`\`\`\n@[Code](28:${TARGET})\n\`\`\``,
    `[profile](https://example.test/@[Alias](28:${TARGET}))`,
    `A body example: @[Alias](28:${TARGET})`,
    `    @[Alias](28:${TARGET})`,
    `\t@[Alias](28:${TARGET})`,
    `\n\n    @[Alias](28:${TARGET})\n`,
  ]) {
    assert.equal(
      bodyOf(composePeerTaskActivity(recipient, input, result)).replace(/\u00a0/g, ' '),
      input.replace(/\t/g, '    '),
    );
  }
});

for (const display of [request, result]) {
  test(`Task ${display.kind} prose inherits the Teams host default font`, () => {
    const activity = composePeerTaskActivity(
      recipient,
      'Natural-language task prose.\n{{DATE(2026-10-26T00:00:00Z, SHORT)}}',
      display,
    );
    const card = content(activity);
    const body = card.body.at(-1);
    assert.ok(body.inlines.length > 1, 'Check every run after host-expression protection');
    assert.ok(card.body.every((block) => block.inlines.every((run) => run.fontType === undefined)));
    assert.equal(card.body[0].inlines[0].weight, 'Bolder');
  });
}

test('the display copy uses nonbreaking spaces for indentation, repeated spaces and tabs', () => {
  const text = 'first\n\n    indented\n\ttabbed\nx    y\ntrailing  \n';
  for (const display of [request, result]) {
    const activity = composePeerTaskActivity(recipient, text, display);
    const block = content(activity).body.at(-1);
    assert.equal(
      bodyOf(activity),
      `first\n\n${'\u00a0'.repeat(4)}indented\n${'\u00a0'.repeat(4)}tabbed\n`
        + `x${'\u00a0'.repeat(4)}y\ntrailing${'\u00a0'.repeat(2)}\n`,
    );
    assert.ok(block.inlines.every((run) => run.fontType === undefined));
    const oversized = composePeerTaskActivity(recipient, '\t'.repeat(8_000), display);
    assert.ok(Buffer.byteLength(JSON.stringify(Activity.fromObject(oversized)), 'utf8') <= 24_000);
    assert.match(bodyOf(oversized), /Display truncated;/);
  }
});

test('a missing central ID stays explicit without a fabricated query ID or completed-state change', () => {
  const display = { kind: 'result', senderName: 'Executor Twin' };
  const activity = composePeerTaskActivity(recipient, 'result', display);
  const lines = content(activity).body.map(textOf);
  assert.equal(lines[3], 'Status: Completed');
  assert.equal(lines[4], 'Task ID: Unavailable (central Task ID was not provided)');
  const oversized = composePeerTaskActivity(recipient, '界'.repeat(8_000), display);
  assert.match(bodyOf(oversized), /Display truncated; central Task ID is unavailable/);
  assert.doesNotMatch(bodyOf(oversized), /query the Task Artifact/);
});

test('serialized activity stays within 24000 bytes, with explicit truncation and intact Unicode', () => {
  for (const text of ['界'.repeat(8_000), '😀'.repeat(8_000), '\u0000'.repeat(8_000), '{{'.repeat(4_000)]) {
    for (const display of [request, result]) {
      const activity = composePeerTaskActivity(recipient, text, display);
      assert.ok(Buffer.byteLength(JSON.stringify(activity), 'utf8') <= 24_000);
      assert.ok(Buffer.byteLength(JSON.stringify(Activity.fromObject(activity)), 'utf8') <= 24_000);
      const output = bodyOf(activity);
      assert.match(output, /\[Display truncated;/);
      const prefix = output.slice(0, output.indexOf('\n[Display truncated;'));
      assert.ok(text.startsWith(prefix));
      assert.equal(prefix.isWellFormed(), true);
      assert.equal(text.length, 8_000 * (text.startsWith('😀') ? 2 : 1));
    }
  }
  assert.equal(
    bodyOf(composePeerTaskActivity(recipient, '\n'.repeat(7_999) + 'x', result)),
    '\n'.repeat(7_999) + 'x',
  );
  assert.throws(
    () => composePeerTaskActivity({ ...recipient, displayName: 'x'.repeat(30_000) }, 'body', result),
    /metadata exceeds/,
  );
});
