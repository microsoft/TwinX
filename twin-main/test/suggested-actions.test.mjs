import { test } from 'node:test';
import assert from 'node:assert/strict';
import { parseAssistantMessages } from '../dist/agent/response-envelope.js';
import { resolveSuggestedActionsMode } from '../dist/config.js';
import { TestChatRegistry } from '../dist/test-chats/registry.js';
import { composeMainPrompt, loadMainAgent, loadPart } from '../dist/agent-files/index.js';

const parse = (text) => parseAssistantMessages(text).map(r => r.envelope);
const tag = (text) => `<suggested-action>${text}</suggested-action>`;

test('suggestions attach to their adjacent reply, not to other messages', () => {
  assert.deepEqual(parse(`<reply>One</reply>\n${tag('Do A')}${tag('Do B')}<reply>Two</reply>${tag('Do C')}`), [
    { type: 'send', content: 'One', suggestions: ['Do A', 'Do B'] },
    { type: 'send', content: 'Two', suggestions: ['Do C'] },
  ]);
  assert.deepEqual(parse('<reply>None</reply>'), [{ type: 'send', content: 'None' }]);
  assert.deepEqual(parse(`<reply>One</reply>unrelated prose${tag('Orphan')}`), [{ type: 'send', content: 'One' }]);
});

test('optional metadata is bounded without losing the reply', () => {
  assert.deepEqual(parse(`<reply>Keep me</reply>${tag(' ')}${tag(' A ')}${tag('A')}${tag('x'.repeat(201))}${tag('B')}${tag('C')}`), [
    { type: 'send', content: 'Keep me', suggestions: ['A', 'B'] },
  ]);
  assert.deepEqual(parse(JSON.stringify({ type: 'send', content: 'Keep JSON', suggestions: [null, 'A', 'A', 'B', 'C'] })), [
    { type: 'send', content: 'Keep JSON', suggestions: ['A', 'B'] },
  ]);
  assert.deepEqual(parse('{"type":"send","content":"Keep JSON","suggestions":42}'), [
    { type: 'send', content: 'Keep JSON', suggestions: [] },
  ]);
});

test('orphan and incomplete metadata never becomes a message or a nested JSON command', () => {
  for (const text of [tag('Do A'), '<suggested-action>unfinished', tag('{"type":"send","content":"not a reply"}')]) {
    assert.deepEqual(parse(text), [{ type: 'silent' }]);
  }
  assert.deepEqual(parse(`<silent/>${tag('Do not run')}`), [{ type: 'silent' }]);
  assert.deepEqual(parse('<reply>Visible</reply><suggested-action>cut off'), [{ type: 'send', content: 'Visible' }]);
});

test('literal tags inside reply content and mixed legacy envelopes remain unchanged', () => {
  const content = `Example:\n\`\`\`xml\n${tag('literal')}\n\`\`\`\n<at>Ada</at>`;
  assert.deepEqual(parse(`<reply>${content}</reply>`), [{ type: 'send', content }]);
  assert.deepEqual(parse(`{"type":"send","content":"Legacy"}<reply>New</reply>${tag('Next')}`), [
    { type: 'send', content: 'Legacy' }, { type: 'send', content: 'New', suggestions: ['Next'] },
  ]);
  assert.deepEqual(parse('<reply>Unfinished reply'), [{ type: 'send', content: 'Unfinished reply' }]);
});

test('AI defaults on; explicit modes and legacy settings have predictable precedence', () => {
  assert.equal(resolveSuggestedActionsMode(), 'ai');
  assert.equal(resolveSuggestedActionsMode({}), 'ai');
  assert.equal(resolveSuggestedActionsMode({ enabled: true }), 'at');
  assert.equal(resolveSuggestedActionsMode({ enabled: false }), 'off');
  for (const mode of ['off', 'at', 'ai']) {
    assert.equal(resolveSuggestedActionsMode({ mode, enabled: mode !== 'off' }), mode);
  }
  assert.equal(resolveSuggestedActionsMode({ mode: 'ai', enabled: false }), 'ai');
});

test('runtime guidance is an optional editable prompt part with a non-authorizing draft contract', () => {
  const input = {
    mainDef: loadMainAgent('default'), subRegistry: [],
    ownerUpn: 'owner@example.com', ownerAadId: 'owner',
    twinCtxPart: loadPart('twin-ctx'), accessControlPart: loadPart('access-control'),
    responseFormatPart: loadPart('response-format'),
  };
  assert.equal(composeMainPrompt(input).sections.some(s => s.id === 'suggested-actions'), false);
  const prompt = composeMainPrompt({ ...input, suggestedActionsPart: loadPart('suggested-actions') });
  const section = prompt.sections.find(s => s.id === 'suggested-actions');
  assert.match(section.body, /0-2/);
  assert.match(section.body, /Proactively offer 1-2/);
  assert.match(section.body, /zero is the exception, not the default/);
  assert.match(section.body, /Never invent work/);
  assert.match(section.body, /SAME assistant message/);
  assert.match(section.body, /NOT user answers, confirmations, or permission/);
  assert.equal(section.origin.editRoute, '#/agents/parts/suggested-actions');
});

test('sandbox mirrors mode/scope and never leaks suggestion markup into visible text', () => {
  for (const mode of ['off', 'at', 'ai']) {
    for (const kind of ['personal', 'groupChat', 'channel']) {
      const rows = [];
      const registry = new TestChatRegistry({
        getSuggestedActionsMode: () => mode,
        testChats: { get: () => ({ baseConversationId: 'base' }), touchLastEvent() {} },
        conversations: { getEffective: () => ({ kind }) },
        testChatEvents: { append: row => { rows.push(row); return row; } },
        log() {},
      });

      const [envelope] = parse(`<reply>Body</reply>${tag('Next')}`);
      registry.recordDelivered('test', envelope, 'envelope');
      assert.equal(rows.length, 1);
      assert.equal(rows[0].text, 'Body');
      assert.equal(rows[0].raw.postedToTeams, false);
      assert.deepEqual(rows[0].raw.suggestions, mode === 'ai' ? ['Next'] : undefined);
    }
  }
});

test('sandbox mirrors card companions including personal no-mention behavior', () => {
  const rows = [];
  const registry = new TestChatRegistry({
    botAppId: '76150e26-0c69-42f9-a6dc-375bfd1ee59e', botDisplayName: 'Test Bot',
    getSuggestedActionsMode: () => 'ai',
    testChats: { get: () => ({ baseConversationId: 'base' }), touchLastEvent() {} },
    conversations: { getEffective: () => ({ kind: 'personal' }) },
    testChatEvents: { append: row => { rows.push(row); return row; } },
    log() {},
  });
  registry.recordDelivered('test', {
    type: 'send', ref: 'original', suggestions: ['Next'],
    content: { card: { type: 'AdaptiveCard', body: [] }, fallbackText: 'Card' },
  }, 'envelope');
  assert.deepEqual(rows.map(r => r.text), ['Card', '---']);
  assert.equal(rows[0].raw.ref, 'original');
  assert.equal(rows[1].raw.ref, undefined);
  assert.equal(rows[1].raw.postedToTeams, false);
  assert.equal(rows[1].raw.activity.attachments, undefined);
  assert.equal(rows[1].raw.activity.suggestedActions.actions[0].value.data.mentions, undefined);
});
