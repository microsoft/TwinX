// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// What the composed system prompt is MADE OF: which sections are always
// present, which are conditional, and that supplying a conditional part adds
// that section and nothing else.
//
// Section ids only. Never assert the prose inside a part -- the wording is
// edited constantly and a match on it tests nothing about behaviour. See
// .github/skills/twin-test/references/testing.md.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { existsSync, mkdirSync, mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { BOT_PERSONA_MAX_LENGTH, composeMainPrompt, loadBotPersona, loadPart, writeBotPersona } from '../dist/agent-files/index.js';
import { teamsCommandHelp } from '../dist/teams-commands.js';

const part = (name) => ({
  name, title: name, description: name,
  filePath: `agents/parts/${name}.md`, raw: name.toUpperCase(),
});

const base = (extra = {}) => ({
  mainDef: {
    slug: 'default', filePath: 'agents/main/default.md',
    raw: '', frontmatter: {}, body: 'PERSONA',
  },
  subRegistry: [],
  ownerUpn: 'owner@example.com',
  ownerAadId: 'owner-oid',
  twinCtxPart: part('twin-ctx'),
  accessControlPart: part('access-control'),
  responseFormatPart: part('response-format'),
  ...extra,
});

const idsOf = (input) => composeMainPrompt(input).sections.map((s) => s.id);

/** Always composed, in this order. Changing this list is a deliberate act. */
const REQUIRED = [
  'persona',
  'owner-identity',
  'twin-ctx',
  'access-control',
  'response-format',
];

/** Composed only when the caller supplies the part. */
const CONDITIONAL = [
  ['localHistoryPart', 'local-history'],
  ['teamsCommandsPart', 'teams-commands'],
  ['workiqPart', 'workiq'],
  ['peerNetworkPart', 'peer-network'],
  ['riskDetectionPart', 'risk-detection'],
  ['authorizationRecordsPart', 'authorization-records'],
  ['outboundRetryPart', 'outbound-retry'],
  ['botMessageToolsPart', 'bot-message-tools'],
  ['responseFormatEditPart', 'response-format-edit'],
  ['suggestedActionsPart', 'suggested-actions'],
  ['scheduleToolsPart', 'schedule-tools'],
  ['chatThreadsPart', 'chat-threads'],
];

test('a minimal composition assembles exactly the required sections, in order', () => {
  assert.deepEqual(idsOf(base()), REQUIRED);
});

test('teams-commands keeps compact guardrails without preloading the /help command table', () => {
  const input = base({ teamsCommandsPart: loadPart('teams-commands') });
  const prompt = composeMainPrompt(input);
  const section = prompt.sections.find(section => section.id === 'teams-commands');
  assert.ok(!section.body.includes(teamsCommandHelp().text));
  assert.ok(!section.body.includes('{{TEAMS_COMMAND_REFERENCE}}'));
  assert.match(section.body, /twin-handbook.*commands-and-controls/);
  assert.match(section.body, /\/help/);
  assert.deepEqual(prompt.sections.filter(section => section.id !== 'teams-commands'), composeMainPrompt(base()).sections);
  assert.equal(composeMainPrompt(input).composed, prompt.composed);
  assert.equal(composeMainPrompt({ ...input, suggestedActionsPart: loadPart('suggested-actions') }).sections
    .find(section => section.id === 'teams-commands').body, section.body);
  const replacement = composeMainPrompt({ ...input,
    promptPartOverride: { name: 'teams-commands', raw: 'COMMAND_FIXTURE' },
  });
  assert.equal(replacement.sections.find(section => section.id === 'teams-commands').body, 'COMMAND_FIXTURE');
});

test('bot identity, bot persona replacement, custom-overlay order, and whitespace fallbacks', () => {
  const normal = composeMainPrompt(base());
  assert.deepEqual(composeMainPrompt(base({ botDisplayName: '   ' })), normal);
  assert.deepEqual(composeMainPrompt(base({ botPersona: { text: '   ' } })), normal);
  assert.deepEqual(composeMainPrompt(base({ customPrompt: { text: '   ' } })), normal);

  const markedMainDef = {
    slug: 'default', filePath: 'agents/main/default.md', raw: '', frontmatter: {},
    body: [
      '<!-- default-persona:start -->',
      'DEFAULT_OPENING_SENTINEL',
      '<!-- default-persona:end -->',
      '',
      'GUARDRAIL_BODY_SENTINEL',
    ].join('\n'),
  };

  // Empty botPersona retains the default opening block and strips comment markers.
  const defaultComposed = composeMainPrompt(base({ mainDef: markedMainDef, botDisplayName: 'Acme Triage' }));
  const defaultPersonaBody = defaultComposed.sections.find(s => s.id === 'persona').body;
  assert.ok(defaultPersonaBody.includes('DEFAULT_OPENING_SENTINEL'));
  assert.ok(defaultPersonaBody.includes('GUARDRAIL_BODY_SENTINEL'));
  assert.ok(!defaultPersonaBody.includes('default-persona:'));
  assert.equal(defaultComposed.sections.some(s => s.id === 'bot-persona'), false);

  // Non-empty botPersona replaces only the default opening block and preserves guardrails + ordering.
  const combined = composeMainPrompt(base({
    mainDef: markedMainDef,
    botDisplayName: 'Acme Triage',
    botPersona: { text: 'BOT_PERSONA_SENTINEL' },
    customPrompt: { text: 'CUSTOM_INSTRUCTIONS_SENTINEL' },
  }));
  const ids = combined.sections.map(s => s.id);
  const personaIdx = ids.indexOf('persona');
  const botIdx = ids.indexOf('bot-identity');
  const botPersonaIdx = ids.indexOf('bot-persona');
  const customIdx = ids.indexOf('custom-overlay');
  const ownerIdx = ids.indexOf('owner-identity');
  assert.ok(personaIdx < botIdx && botIdx < botPersonaIdx && botPersonaIdx < customIdx && customIdx < ownerIdx,
    `expected persona < bot-identity < bot-persona < custom-overlay < owner-identity, got ${ids.join(', ')}`);

  assert.ok(!combined.sections[personaIdx].body.includes('DEFAULT_OPENING_SENTINEL'));
  assert.ok(combined.sections[personaIdx].body.includes('GUARDRAIL_BODY_SENTINEL'));
  assert.ok(!combined.sections[personaIdx].body.includes('default-persona:'));
  assert.ok(combined.sections[botIdx].body.includes(JSON.stringify('Acme Triage')));
  assert.ok(combined.sections[botPersonaIdx].body.includes('BOT_PERSONA_SENTINEL'));
  assert.equal(combined.sections[botPersonaIdx].origin.editRoute, '#/settings?setting=bot');
  assert.ok(combined.sections[customIdx].body.includes('CUSTOM_INSTRUCTIONS_SENTINEL'));

  const previewPlaceholder = composeMainPrompt(base({
    botPersona: { text: '', placeholderForPreview: true },
    customPrompt: { text: '', placeholderForPreview: true },
  }));
  assert.ok(previewPlaceholder.sections.some(s => s.id === 'bot-persona'));
  assert.ok(previewPlaceholder.sections.some(s => s.id === 'custom-overlay'));
  assert.equal(normal.sections.some(s => s.id === 'bot-persona'), false);
  assert.equal(normal.sections.some(s => s.id === 'custom-overlay'), false);

  const unmarked = composeMainPrompt(base({ botPersona: { text: 'New role' } }));
  assert.equal(unmarked.sections[0].body, normal.sections[0].body);
});

test('bot persona storage normalizes, bounds and resets only the selected bot', () => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-bot-persona-'));
  try {
    const file = join(dir, 'bot-persona.md');
    const other = join(dir, 'other', 'bot-persona.md');
    writeBotPersona(other, 'Other bot');
    assert.equal(loadBotPersona(file), '');
    assert.equal(writeBotPersona(file, '  Line 1\r\nLine 2  '), 'Line 1\nLine 2\n');
    assert.equal(existsSync(file), true);
    assert.throws(() => writeBotPersona(file, 'x'.repeat(BOT_PERSONA_MAX_LENGTH + 1)), /4000/);
    assert.equal(loadBotPersona(file), 'Line 1\nLine 2\n');
    assert.equal(writeBotPersona(file, '   '), '');
    assert.equal(existsSync(file), false);
    assert.equal(loadBotPersona(file), '');
    assert.equal(loadBotPersona(other), 'Other bot\n');
    // Non-ENOENT I/O errors must surface rather than pretending the persona is empty.
    mkdirSync(file);
    assert.throws(() => loadBotPersona(file));
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

test('bot identity adds only the configured bot name and stays independent of owner visibility', () => {
  const normal = composeMainPrompt(base());
  for (const botDisplayName of ['BOT_NAME_FIXTURE', 'Bot "name"\nsecond line']) {
    const named = composeMainPrompt(base({ botDisplayName }));
    assert.deepEqual(named.sections.filter(s => s.id !== 'bot-identity'), normal.sections);
    const identity = named.sections.find(s => s.id === 'bot-identity');
    assert.ok(identity.body.includes(JSON.stringify(botDisplayName)));
    assert.ok(named.composed.includes(identity.body));
    const hiddenOwner = composeMainPrompt(base({ botDisplayName, includeOwnerIdentity: false }));
    assert.deepEqual(hiddenOwner.sections.find(s => s.id === 'bot-identity'), identity);
    assert.equal(composeMainPrompt(base({ botDisplayName })).composed, named.composed);
  }
  assert.deepEqual(composeMainPrompt(base({ botDisplayName: '' })), normal);
});

test('owner identity visibility removes only that section and preserves all control instructions', () => {
  const input = base({ riskDetectionPart: part('risk-detection') });
  const normal = composeMainPrompt(input);
  const hidden = composeMainPrompt({ ...input, includeOwnerIdentity: false });
  assert.deepEqual(hidden.sections, normal.sections.filter(s => s.id !== 'owner-identity'));
  assert.ok(!hidden.composed.includes(input.ownerAadId));
  assert.ok(!hidden.composed.includes(input.ownerUpn));
  assert.deepEqual(composeMainPrompt({ ...input, includeOwnerIdentity: true }), normal);
});

test('each optional part is absent by default and adds only its own sections', () => {
  for (const [key, id] of CONDITIONAL) {
    assert.ok(!REQUIRED.includes(id), `${id} is listed as both required and conditional`);
    const withPart = idsOf(base({ [key]: part(id) }));
    assert.ok(withPart.includes(id), `${key} did not add the ${id} section`);
    const added = (key === 'peerNetworkPart' || key === 'botToolsPart')
      ? [id, 'bot-communication'] : [id];
    assert.ok(added.every(section => withPart.includes(section)));
    assert.deepEqual(withPart.filter((x) => !added.includes(x)), REQUIRED,
      `${key} changed sections other than ${id}`);
  }
});

test('all optional parts together compose their sections without duplicates', () => {
  const every = Object.fromEntries(CONDITIONAL.map(([key, id]) => [key, part(id)]));
  const got = idsOf(base(every));
  assert.equal(new Set(got).size, got.length, 'a section id was composed twice');
  assert.deepEqual([...got].sort(),
    [...REQUIRED, ...CONDITIONAL.map(([, id]) => id), 'bot-communication'].sort());
});

test('one shared communication-context part reaches every Peer role', () => {
  const variants = [
    ...['peer-network', 'peer-v2-main', 'peer-v2-unmanaged', 'peer-v2-collaboration'].map(name => ({
      peerNetworkPart: part(name),
    })),
  ];
  for (const variant of variants) {
    const result = composeMainPrompt(base({
      ...variant,
      promptPartOverride: { name: 'bot-communication', raw: 'CONTEXT_FIXTURE' },
    }));
    const matches = result.sections.filter(s => s.id === 'bot-communication');
    assert.equal(matches.length, 1);
    assert.equal(matches[0].body, 'CONTEXT_FIXTURE');
    assert.equal(result.sections.find(s => s.id === 'peer-network') !== undefined, !!variant.peerNetworkPart);
  }
  assert.ok(!idsOf(base()).includes('bot-communication'));
});

test('Peer prompts stay concise without injecting retired peer-capability-card into resident system prompt', () => {
  for (const name of ['peer-network', 'peer-v2-main', 'peer-v2-unmanaged', 'peer-v2-collaboration']) {
    const sections = composeMainPrompt(base({ peerNetworkPart: part(name) })).sections;
    assert.equal(sections.some(s => s.id === 'peer-capability-card'), false);
    assert.equal(sections.find(s => s.id === 'peer-network').origin.editRoute, `#/agents/parts/${name}`);
  }
});

test('one evaluation part is replaced rather than appended without changing the other sections', () => {
  const original = base();
  const snapshot = JSON.stringify(original);
  const before = composeMainPrompt(original);
  const after = composeMainPrompt({ ...original, promptPartOverride: { name: 'access-control', raw: 'CANDIDATE_ACCESS' } });
  assert.deepEqual(after.sections.filter(s => s.id !== 'access-control'), before.sections.filter(s => s.id !== 'access-control'));
  assert.equal(after.sections.find(s => s.id === 'access-control').body, 'CANDIDATE_ACCESS');
  assert.equal(after.sections.find(s => s.id === 'access-control').origin.kind, 'computed');
  assert.ok(!after.composed.includes('ACCESS-CONTROL'));
  assert.equal(JSON.stringify(original), snapshot);
  assert.equal(composeMainPrompt(original).composed, before.composed);
});

test('part replacement rejects unknown/inactive modules and keeps template resolution', () => {
  assert.throws(() => composeMainPrompt(base({ promptPartOverride: { name: '__proto__', raw: '' } })), /Unknown prompt part/);
  assert.throws(() => composeMainPrompt(base({ promptPartOverride: { name: 'peer-network', raw: 'CANDIDATE' } })), /not enabled/);
  const empty = composeMainPrompt(base({ promptPartOverride: { name: 'access-control', raw: '' } }));
  assert.equal(empty.sections.find(s => s.id === 'access-control').body, '');
  const context = {
    botAppId: '33333333-3333-4333-8333-333333333333',
    conversationId: '19:fixture@thread.v2', kind: 'groupChat', tenantId: null, isTestChat: false,
    teams: { teamId: null, channelId: null, rootMessageId: null, chatId: '19:fixture@thread.v2' },
    names: {}, teamsThreadUrl: null, teamsThreadUrlUnavailableReason: 'synthetic',
    readiness: 'ready', missing: [],
  };
  const resolved = composeMainPrompt(base({
    currentConversation: context,
    promptPartOverride: { name: 'twin-ctx', raw: 'CANDIDATE {{CURRENT_CONVERSATION}}' },
  }));
  assert.ok(!resolved.composed.includes('{{CURRENT_CONVERSATION}}'));
  assert.ok(resolved.sections.find(s => s.id === 'twin-ctx').body.includes(context.conversationId));
  assert.ok(!resolved.sections.some(s => s.id === 'current-conversation'));
});
