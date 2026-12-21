// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Unit tests for outbound @-mention rendering (mention-render.ts).
//
// The renderer turns the handles the LLM writes into Bot Framework `<at>Name</at>`
// markup + `entities[].mention`, resolving each to a cached Teams identity
// while stripping the raw id from the visible text.
//
// Regression focus: the model routinely drops the `<at>…</at>` wrapper it sees
// inbound and emits the bare `@Name:id` form (e.g. `@Ada Lovelace:0a1b2c3d-…`).
// That form used to match NONE of the accepted patterns, so it shipped as plain
// text — no mention entity, no notification, and the raw guid leaked to the
// reader. These tests pin the fix AND guard every pre-existing accepted form
// against regression.
//
// All identities below are fictional; the ids are well-formed but fake.
//
// Dependency-free: Node's built-in runner against compiled dist/. `npm test`.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { renderMentions, mentionDisplayText } from '../dist/agent/mention-render.js';

test('quoted mention display uses names without handles and preserves literal code and unrelated markup', () => {
  const id = '0a1b2c3d-4e5f-6a7b-8c9d-ef0123456789';
  assert.equal(mentionDisplayText(`<at>Ada</at> / <at>Ada:${id}</at> / @[Ada](28:${id}) / @Ada:${id} / <at>Ada:${id}>`),
    'Ada / Ada / Ada / Ada / Ada');
  const code = '`<at>Ada</at>`\n```xml\n<at>Ada</at>\n```\n<b>literal</b> <reply>quoted</reply>';
  assert.equal(mentionDisplayText(code), code);
  assert.equal(mentionDisplayText('<at>A & B</at>'), 'A & B');
});

const CONV = '19:testthread@thread.tacv2';

// A minimal stand-in for ConversationMembersRepo. renderMentions() calls
// getByAadOid / getByMri / getUniqueByName / listForConversation and reads
// { mri, displayName }. getUniqueByName applies the collision gate (null when a
// display name maps to >1 distinct mri). getByName is kept for parity.
function makeMembers(roster) {
  const norm = (s) => String(s ?? '').toLowerCase();
  const byName = (name) => roster.filter((m) => norm(m.displayName) === norm(name));
  return {
    getByAadOid: (_conv, oid) => (oid ? roster.find((m) => m.aadOid && m.aadOid === oid) ?? null : null),
    getByMri: (_conv, mri) => (mri ? roster.find((m) => m.mri === mri) ?? null : null),
    getByName: (_conv, name) => (name ? byName(name)[0] ?? null : null),
    getUniqueByName: (_conv, name) => {
      if (!name) return null;
      const matches = byName(name);
      if (matches.length === 0) return null;
      const distinct = new Set(matches.map((m) => m.mri));
      return distinct.size > 1 ? null : matches[0];
    },
    listForConversation: (_conv) => roster.slice(),
  };
}

// Fictional person with a well-formed but fake AAD object id.
const ADA = {
  mri: '29:1AdaLovelaceConversationMri',
  aadOid: '0a1b2c3d-4e5f-6a7b-8c9d-ef0123456789',
  displayName: 'Ada Lovelace',
};
const oneMember = () => makeMembers([ADA]);

test('verified Peer bot allowlist is separate from restricted human mentions', () => {
  const peer = { mri: '28:33333333-3333-4333-8333-333333333333', displayName: 'Peer Bot' };
  const foreign = { mri: '28:44444444-4444-4444-8444-444444444444', displayName: 'Foreign Bot' };
  const other = { mri: '29:other', aadOid: '55555555-5555-4555-8555-555555555555', displayName: 'Other Person' };
  const options = { allowBotMentions: true, allowedBotIds: new Set([peer.mri.slice(3)]), allowedAadOids: new Set([ADA.aadOid]) };
  for (const text of [
    '@Peer Bot @Foreign Bot @Other Person @Ada Lovelace',
    `@[Peer Bot](${peer.mri}) @[Foreign Bot](${foreign.mri}) @Other Person @Ada Lovelace`,
  ]) {
    const r = renderMentions(text, CONV, makeMembers([ADA, peer, foreign, other]), options);
    assert.deepEqual(r.entities.map(e => e.mentioned.id).sort(), [ADA.mri, peer.mri].sort());
    const disabled = renderMentions(text, CONV, makeMembers([ADA, peer, foreign, other]),
      { ...options, allowBotMentions: false });
    assert.deepEqual(disabled.entities.map(e => e.mentioned.id), [ADA.mri]);
  }
});

test('mention policy keeps allowed people and downgrades other people and bots to text', () => {
  const requester = {
    mri: '29:requester',
    aadOid: '11111111-1111-4111-8111-111111111111',
    displayName: 'Requester',
  };
  const other = {
    mri: '29:other',
    aadOid: '22222222-2222-4222-8222-222222222222',
    displayName: 'Other Person',
  };
  const peer = {
    mri: '28:33333333-3333-4333-8333-333333333333',
    aadOid: '33333333-3333-4333-8333-333333333333',
    displayName: 'Peer Bot',
  };
  const r = renderMentions(
    `@[Ada Lovelace](${ADA.aadOid}) @Requester @Other Person @[Peer Bot](${peer.mri})`,
    CONV,
    makeMembers([ADA, requester, other, peer]),
    {
      allowBotMentions: false,
      allowedAadOids: new Set([ADA.aadOid.toUpperCase(), requester.aadOid]),
    },
  );
  assert.equal(r.text, '<at>Ada Lovelace</at> <at>Requester</at> @Other Person @Peer Bot');
  assert.deepEqual(r.entities.map(entity => entity.mentioned.id), [ADA.mri, requester.mri]);
  assert.deepEqual(r.unresolved, []);
  assert.deepEqual(r.suppressedBots, [peer.mri]);

  const unrestricted = renderMentions(
    `@[Peer Bot](${peer.mri})`,
    CONV,
    makeMembers([peer]),
  );
  assert.equal(unrestricted.text, '<at>Peer Bot</at>');
  assert.equal(unrestricted.suppressedBots, undefined);
});

// ── the fix: bare `@Display Name:<guid>` now notifies (and strips the id) ──────

test('new form @Name:<guid> emits a mention entity AND strips the raw id', () => {
  const r = renderMentions(
    'cc @Ada Lovelace:0a1b2c3d-4e5f-6a7b-8c9d-ef0123456789 please review',
    CONV,
    oneMember(),
  );
  // Visible text: `<at>Name</at>` markup, NO raw guid anywhere.
  assert.equal(r.text, 'cc <at>Ada Lovelace</at> please review');
  assert.ok(!r.text.includes('0a1b2c3d'), 'raw guid must not leak into the text');
  // A single mention entity pointing at the conversation MRI (what Teams notifies on).
  assert.equal(r.entities.length, 1);
  assert.deepEqual(r.entities[0], {
    type: 'mention',
    text: '<at>Ada Lovelace</at>',
    mentioned: { id: '29:1AdaLovelaceConversationMri', name: 'Ada Lovelace' },
  });
  assert.equal(r.unresolved.length, 0);
});

test('the wrapper-less @Name:id form (the reported bug shape) is converted to a notifying mention', () => {
  const r = renderMentions('@Ada Lovelace:0a1b2c3d-4e5f-6a7b-8c9d-ef0123456789', CONV, oneMember());
  assert.equal(r.text, '<at>Ada Lovelace</at>');
  assert.equal(r.entities.length, 1);
  assert.equal(r.entities[0].mentioned.id, '29:1AdaLovelaceConversationMri');
});

test('new form accepts an MRI (29:…) handle, resolved via getByMri', () => {
  const grace = { mri: '29:1GraceHopperMriApex-42', aadOid: null, displayName: 'Grace Hopper' };
  const r = renderMentions('ping @Grace Hopper:29:1GraceHopperMriApex-42 now', CONV, makeMembers([grace]));
  assert.equal(r.text, 'ping <at>Grace Hopper</at> now');
  assert.equal(r.entities.length, 1);
  assert.equal(r.entities[0].mentioned.id, '29:1GraceHopperMriApex-42');
});

test('two @Name:<guid> mentions in one message both notify', () => {
  const alice = { mri: '29:alice', aadOid: 'aaaaaaaa-1111-2222-3333-444444444444', displayName: 'Alice' };
  const bob = { mri: '29:bob', aadOid: 'bbbbbbbb-1111-2222-3333-444444444444', displayName: 'Bob' };
  const r = renderMentions(
    '@Alice:aaaaaaaa-1111-2222-3333-444444444444 and @Bob:bbbbbbbb-1111-2222-3333-444444444444 ship it',
    CONV,
    makeMembers([alice, bob]),
  );
  assert.equal(r.text, '<at>Alice</at> and <at>Bob</at> ship it');
  assert.equal(r.entities.length, 2);
  assert.deepEqual(r.entities.map((e) => e.mentioned.id), ['29:alice', '29:bob']);
});

test('new form with a unicode display name resolves and strips the id', () => {
  const lilei = { mri: '29:lilei', aadOid: 'cccccccc-1111-2222-3333-444444444444', displayName: '李雷' };
  const r = renderMentions('cc @李雷:cccccccc-1111-2222-3333-444444444444', CONV, makeMembers([lilei]));
  assert.equal(r.text, 'cc <at>李雷</at>');
  assert.equal(r.entities[0].mentioned.id, '29:lilei');
});

// ── pre-existing accepted forms — regression guard ────────────────────────────

test('pre-existing @[Name](handle) still notifies', () => {
  const r = renderMentions('hi @[Ada Lovelace](0a1b2c3d-4e5f-6a7b-8c9d-ef0123456789)!', CONV, oneMember());
  assert.equal(r.text, 'hi <at>Ada Lovelace</at>!');
  assert.equal(r.entities.length, 1);
  assert.equal(r.entities[0].mentioned.id, '29:1AdaLovelaceConversationMri');
});

test('verified conversation-scoped Peer bot token emits its exact 28: identity', () => {
  const bot = {
    mri: '28:bbbbbbbb-2222-4222-8222-222222222222',
    aadOid: null,
    displayName: 'Target Twin',
  };
  const r = renderMentions(
    'hi @[Target Twin](28:bbbbbbbb-2222-4222-8222-222222222222)',
    CONV,
    makeMembers([bot]),
  );
  assert.equal(r.text, 'hi <at>Target Twin</at>');
  assert.deepEqual(r.entities, [{
    type: 'mention',
    text: '<at>Target Twin</at>',
    mentioned: {
      id: '28:bbbbbbbb-2222-4222-8222-222222222222',
      name: 'Target Twin',
    },
  }]);
  assert.deepEqual(r.unresolved, []);
});

test('Adaptive Card mention rendering prefers the AAD object id', () => {
  const r = renderMentions(
    '@[Ada Lovelace](0a1b2c3d-4e5f-6a7b-8c9d-ef0123456789)',
    CONV,
    oneMember(),
    { preferAadOid: true },
  );
  assert.equal(r.text, '<at>Ada Lovelace</at>');
  assert.equal(r.entities.length, 1);
  assert.equal(r.entities[0].mentioned.id, '0a1b2c3d-4e5f-6a7b-8c9d-ef0123456789');
});

// Issue #484: a bot mention used to be wrapped in HTML (`<span><u>@<at>…</at></u></span>`).
// Teams dropped the nested `<at>` display name while a sibling human mention kept
// rendering, so the bot lost its name in the message everyone saw. Bot mentions must
// render exactly like human ones: a bare `<at>Name</at>` token, no decoration.
test('bot mentions render as bare <at> markup, never nested in HTML', () => {
  const bot = { mri: '28:bbbbbbbb-2222-4222-8222-222222222222', displayName: 'Twin & Helper' };
  const members = makeMembers([bot, ADA]);
  for (const handle of [
    `@[Twin & Helper](${bot.mri})`,
    `<at>Twin & Helper:${bot.mri}</at>`,
    '<at>Twin & Helper</at>',
    '@Twin & Helper',
  ]) {
    const text = `**Review** ${handle} and @Ada Lovelace; \`@Twin & Helper\`; @Unknown`;
    const r = renderMentions(text, CONV, members);
    assert.equal(
      r.text,
      '**Review** <at>Twin &amp; Helper</at> and <at>Ada Lovelace</at>; `@Twin & Helper`; @Unknown',
    );
    assert.ok(!/<span|<u>|<strong>/.test(r.text));
    assert.equal(r.entities[0].text, '<at>Twin &amp; Helper</at>');
    assert.equal(r.entities[0].mentioned.id, bot.mri);
    assert.equal(r.entities[1].mentioned.id, ADA.mri);
  }
  const repeats = renderMentions('@Twin & Helper and @Twin & Helper', CONV, members);
  assert.equal(repeats.text.match(/<at>Twin &amp; Helper<\/at>/g).length, 2);
  assert.equal(repeats.entities.length, 2);
});

// Issue #484 follow-up: the sharp trigger is one bot plus one human in the SAME
// message. Both identities, both display names and the original order survive —
// whichever comes first, and with the bot mid-text rather than leading.
test('mixed bot + human mentions keep identity, name and position in both orders', () => {
  const bot = { mri: '28:bbbbbbbb-2222-4222-8222-222222222222', displayName: 'Twin Dev' };
  const members = makeMembers([bot, ADA]);
  const cases = [
    {
      text: `@[Twin Dev](${bot.mri}) 请看一下，并抄送 @[Ada Lovelace](${ADA.aadOid})`,
      expected: '<at>Twin Dev</at> 请看一下，并抄送 <at>Ada Lovelace</at>',
      ids: [bot.mri, ADA.mri],
    },
    {
      text: `@[Ada Lovelace](${ADA.aadOid}) asked **@[Twin Dev](${bot.mri})** to retry`,
      expected: '<at>Ada Lovelace</at> asked **<at>Twin Dev</at>** to retry',
      ids: [ADA.mri, bot.mri],
    },
    {
      text: `cc <at>Ada Lovelace</at>, then <at>Twin Dev</at> picks it up`,
      expected: 'cc <at>Ada Lovelace</at>, then <at>Twin Dev</at> picks it up',
      ids: [ADA.mri, bot.mri],
    },
  ];
  for (const { text, expected, ids } of cases) {
    const r = renderMentions(text, CONV, members);
    assert.equal(r.text, expected);
    assert.deepEqual(r.entities.map((e) => e.mentioned.id), ids);
    for (const entity of r.entities) assert.ok(r.text.includes(entity.text));
    assert.deepEqual(r.unresolved, []);
  }
});

// Issue #484: the decoration wrapped EVERY `28:` mention, so a bot mention loses its
// name with no human in the message at all. Two bots in one message keep both names,
// both ids and their order — the relay derives Peer targets from these entities.
test('two bot mentions in one message keep both names, ids and order', () => {
  const first = { mri: '28:bbbbbbbb-2222-4222-8222-222222222222', displayName: 'Twin Dev' };
  const second = { mri: '28:dddddddd-4444-4444-8444-444444444444', displayName: "Kai's Twin" };
  const members = makeMembers([first, second, ADA]);
  const r = renderMentions(
    `@[Twin Dev](${first.mri}) 和 @[Kai's Twin](${second.mri}) 麻烦各看一半`,
    CONV,
    members,
  );
  assert.equal(r.text, "<at>Twin Dev</at> 和 <at>Kai's Twin</at> 麻烦各看一半");
  assert.deepEqual(r.entities.map((e) => e.mentioned.id), [first.mri, second.mri]);
  assert.deepEqual(r.entities.map((e) => e.mentioned.name), ['Twin Dev', "Kai's Twin"]);
  assert.ok(!/<span|<u>|<strong>/.test(r.text));
  // No human in the message: a bot mention must still survive on its own.
  const alone = renderMentions(`@[Twin Dev](${first.mri}) ping`, CONV, members);
  assert.equal(alone.text, '<at>Twin Dev</at> ping');
  assert.equal(alone.entities.length, 1);
});

// Issue #484, review follow-up: formatting contexts that wrap text (table cells,
// link labels) must not re-introduce a nested mention, and a bot handle that maps
// to nobody must degrade to prose without disturbing a human mention beside it.
test('bot mentions survive table cells and link labels; an unresolved bot stays prose', () => {
  const bot = { mri: '28:bbbbbbbb-2222-4222-8222-222222222222', displayName: 'Twin Dev' };
  const members = makeMembers([bot, ADA]);

  const table = renderMentions(
    `| Owner | Reviewer |\n|---|---|\n| @[Ada Lovelace](${ADA.aadOid}) | @[Twin Dev](${bot.mri}) |`,
    CONV,
    members,
  );
  assert.equal(
    table.text,
    '| Owner | Reviewer |\n|---|---|\n| <at>Ada Lovelace</at> | <at>Twin Dev</at> |',
  );
  assert.deepEqual(table.entities.map((e) => e.mentioned.id), [ADA.mri, bot.mri]);

  const link = renderMentions(`see [the PR](https://example.invalid/pr) — @[Twin Dev](${bot.mri})`, CONV, members);
  assert.equal(link.text, 'see [the PR](https://example.invalid/pr) — <at>Twin Dev</at>');
  assert.equal(link.entities.length, 1);
  assert.equal(link.entities[0].mentioned.id, bot.mri);

  // Unknown bot id: no entity, no raw id leak, and Ada still notifies in place.
  const degraded = renderMentions(
    `@[Ghost Bot](28:cccccccc-3333-4333-8333-333333333333) cc @[Ada Lovelace](${ADA.aadOid})`,
    CONV,
    members,
  );
  assert.equal(degraded.text, '@Ghost Bot cc <at>Ada Lovelace</at>');
  assert.deepEqual(degraded.entities.map((e) => e.mentioned.id), [ADA.mri]);
  assert.deepEqual(degraded.unresolved, ['28:cccccccc-3333-4333-8333-333333333333']);
  assert.ok(!degraded.text.includes('28:'));
});

test('pre-existing <at>Name:handle</at> still notifies', () => {
  const r = renderMentions('<at>Ada Lovelace:0a1b2c3d-4e5f-6a7b-8c9d-ef0123456789</at> hey', CONV, oneMember());
  assert.equal(r.text, '<at>Ada Lovelace</at> hey');
  assert.equal(r.entities.length, 1);
  assert.equal(r.entities[0].mentioned.id, '29:1AdaLovelaceConversationMri');
});

test('malformed <at>Name:handle> resolves GUID/MRI through the normal activity/card path', () => {
  for (const handle of [ADA.aadOid, ADA.mri]) {
    for (const preferAadOid of [false, true]) {
      const r = renderMentions(
        `<at>Ada Lovelace:${handle}> please review`,
        CONV,
        oneMember(),
        { preferAadOid },
      );
      assert.equal(r.text, '<at>Ada Lovelace</at> please review');
      assert.deepEqual(r.entities, [{
        type: 'mention',
        text: '<at>Ada Lovelace</at>',
        mentioned: { id: preferAadOid ? ADA.aadOid : ADA.mri, name: ADA.displayName },
      }]);
      assert.deepEqual(r.unresolved, []);
    }
  }
});

test('malformed close does not consume prose or a following valid mention', () => {
  const r = renderMentions(
    `<at>Ada Lovelace:${ADA.aadOid}> first\n<at>Ada Lovelace:${ADA.aadOid}</at> second`,
    CONV,
    oneMember(),
  );
  assert.equal(r.text, '<at>Ada Lovelace</at> first\n<at>Ada Lovelace</at> second');
  assert.equal(r.entities.length, 2);
});

test('unknown malformed-close identity strips the ID without falling back to a known name', () => {
  const unknown = '99999999-8888-7777-6666-555555555555';
  const r = renderMentions(`<at>Ada Lovelace:${unknown}> hello`, CONV, oneMember());
  assert.deepEqual(r, { text: '@Ada Lovelace hello', entities: [], unresolved: [unknown] });
});

test('malformed-close recovery requires a complete GUID/MRI and a single-line name', () => {
  for (const text of [
    '<at>Ada Lovelace>',
    '<at>Ada Lovelace:notanid>',
    `<at>Ada Lovelace:${ADA.aadOid}suffix>`,
    `<at>Ada Lovelace:${ADA.aadOid}`,
    `<at>Ada\nLovelace:${ADA.aadOid}>`,
  ]) {
    assert.deepEqual(renderMentions(text, CONV, oneMember()), {
      text, entities: [], unresolved: [],
    });
  }
});

test('malformed-close mentions in inline and fenced code stay literal', () => {
  const malformed = `<at>Ada Lovelace:${ADA.aadOid}>`;
  const text = `Example: \`${malformed}\`\n\n\`\`\`text\n${malformed}\n\`\`\``;
  assert.deepEqual(renderMentions(text, CONV, oneMember()), {
    text, entities: [], unresolved: [],
  });
});

test('pre-existing <at>Name</at> (name-only) resolves by display name', () => {
  const r = renderMentions('<at>Ada Lovelace</at> quick q', CONV, oneMember());
  assert.equal(r.text, '<at>Ada Lovelace</at> quick q');
  assert.equal(r.entities.length, 1);
  assert.equal(r.entities[0].mentioned.id, '29:1AdaLovelaceConversationMri');
});

test('pre-existing bare @<guid> still notifies', () => {
  const r = renderMentions('@0a1b2c3d-4e5f-6a7b-8c9d-ef0123456789', CONV, oneMember());
  assert.equal(r.text, '<at>Ada Lovelace</at>');
  assert.equal(r.entities.length, 1);
  assert.equal(r.entities[0].mentioned.id, '29:1AdaLovelaceConversationMri');
});

test('pre-existing bare @<mri> still notifies', () => {
  const grace = { mri: '29:1GraceHopperMriApex', aadOid: null, displayName: 'Grace Hopper' };
  const r = renderMentions('@29:1GraceHopperMriApex', CONV, makeMembers([grace]));
  assert.equal(r.text, '<at>Grace Hopper</at>');
  assert.equal(r.entities.length, 1);
  assert.equal(r.entities[0].mentioned.id, '29:1GraceHopperMriApex');
});

// ── non-mentions must stay literal (no over-matching) ─────────────────────────

test('a plain @word with no handle stays literal (no entity)', () => {
  const r = renderMentions('email me @john about it', CONV, oneMember());
  assert.equal(r.text, 'email me @john about it');
  assert.equal(r.entities.length, 0);
});

test('@name:notanid (handle is not a real guid/mri) stays literal', () => {
  const r = renderMentions('@john:hello there', CONV, oneMember());
  assert.equal(r.text, '@john:hello there');
  assert.equal(r.entities.length, 0);
});

test('an email address is never treated as a mention', () => {
  const r = renderMentions('contact foo@bar.com please', CONV, oneMember());
  assert.equal(r.text, 'contact foo@bar.com please');
  assert.equal(r.entities.length, 0);
});

test('an unresolvable @Name:<guid> strips the id and degrades to plain @Name', () => {
  // Someone Twin has never observed → no member. The id must STILL be stripped
  // (never leak a raw guid), the name kept as readable plain text, no entity.
  const r = renderMentions('@Ghost User:99999999-8888-7777-6666-555555555555 are you there', CONV, oneMember());
  assert.equal(r.text, '@Ghost User are you there');
  assert.ok(!r.text.includes('99999999'), 'raw guid must not leak even when unresolved');
  assert.equal(r.entities.length, 0);
  assert.equal(r.unresolved.length, 1);
});

test('mention-free content is returned unchanged with no entities', () => {
  const md = 'Just a normal reply with **bold** and a list:\n- one\n- two';
  const r = renderMentions(md, CONV, oneMember());
  assert.equal(r.text, md);
  assert.equal(r.entities.length, 0);
  assert.equal(r.unresolved.length, 0);
});

test('bare @Name inside fenced code stays literal while prose mention notifies', () => {
  const md = [
    'notify @Ada Lovelace',
    '',
    '```text',
    '@Ada Lovelace',
    '```',
  ].join('\n');
  const r = renderMentions(md, CONV, oneMember());
  assert.equal(
    r.text,
    [
      'notify <at>Ada Lovelace</at>',
      '',
      '```text',
      '@Ada Lovelace',
      '```',
    ].join('\n'),
  );
  assert.equal(r.entities.length, 1);
});

test('explicit and bare mention forms inside fenced code emit no entities', () => {
  const md = [
    '~~~text',
    '@[Ada Lovelace](0a1b2c3d-4e5f-6a7b-8c9d-ef0123456789)',
    '<at>Ada Lovelace</at>',
    '@Ada Lovelace',
    '~~~',
  ].join('\n');
  const r = renderMentions(md, CONV, oneMember());
  assert.equal(r.text, md);
  assert.equal(r.entities.length, 0);
});

test('fence-like content with trailing text does not close the protected block', () => {
  const md = [
    '```text',
    '```not a closing fence',
    '@Ada Lovelace',
    '```',
  ].join('\n');
  const r = renderMentions(md, CONV, oneMember());
  assert.equal(r.text, md);
  assert.equal(r.entities.length, 0);
});

test('bare @Name inside inline code stays literal while prose mention notifies', () => {
  const md = 'run `echo @Ada Lovelace` then notify @Ada Lovelace';
  const r = renderMentions(md, CONV, oneMember());
  assert.equal(
    r.text,
    'run `echo @Ada Lovelace` then notify <at>Ada Lovelace</at>',
  );
  assert.equal(r.entities.length, 1);
});

test('CRLF fenced code restores literally and does not suppress later prose mention', () => {
  const md = [
    '```text',
    '@Ada Lovelace',
    '```',
    'notify @Ada Lovelace',
  ].join('\r\n');
  const r = renderMentions(md, CONV, oneMember());
  assert.equal(
    r.text,
    [
      '```text',
      '@Ada Lovelace',
      '```',
      'notify <at>Ada Lovelace</at>',
    ].join('\r\n'),
  );
  assert.equal(r.entities.length, 1);
});

test('multiline inline code stays literal', () => {
  const md = 'before ``line one\n@Ada Lovelace`` after';
  const r = renderMentions(md, CONV, oneMember());
  assert.equal(r.text, md);
  assert.equal(r.entities.length, 0);
});

test('escaped backticks are prose and do not hide a mention', () => {
  const md = String.raw`\`literal @Ada Lovelace\``;
  const r = renderMentions(md, CONV, oneMember());
  assert.equal(r.text, String.raw`\`literal <at>Ada Lovelace</at>\``);
  assert.equal(r.entities.length, 1);
});

// ── Phase 2: bare `@Display Name` (no wrapper, no id) → roster longest-match ───

const TWO_ADAS = () =>
  makeMembers([
    { mri: '29:ada-one', aadOid: null, displayName: 'Ada Lovelace' },
    { mri: '29:ada-two', aadOid: null, displayName: 'Ada Lovelace' },
  ]);

test('bare @Name resolves via roster to a real mention (id from mri)', () => {
  const r = renderMentions('please review @Ada Lovelace', CONV, oneMember());
  assert.equal(r.text, 'please review <at>Ada Lovelace</at>');
  assert.equal(r.entities.length, 1);
  assert.deepEqual(r.entities[0], {
    type: 'mention',
    text: '<at>Ada Lovelace</at>',
    mentioned: { id: '29:1AdaLovelaceConversationMri', name: 'Ada Lovelace' },
  });
});

test('bare @Name with a spaced name resolves and leaves trailing (CJK) text literal', () => {
  const r = renderMentions('@Ada Lovelace 你看下这个', CONV, oneMember());
  assert.equal(r.text, '<at>Ada Lovelace</at> 你看下这个');
  assert.equal(r.entities.length, 1);
  assert.equal(r.entities[0].mentioned.id, '29:1AdaLovelaceConversationMri');
});

test('bare @Name followed by punctuation resolves; punctuation stays literal', () => {
  const r = renderMentions('thanks @Ada Lovelace!', CONV, oneMember());
  assert.equal(r.text, 'thanks <at>Ada Lovelace</at>!');
  assert.equal(r.entities.length, 1);
});

test('DUPLICATE display name → bare @Name stays plain text (NO wrong-person ping)', () => {
  const r = renderMentions('cc @Ada Lovelace please', CONV, TWO_ADAS());
  assert.equal(r.text, 'cc @Ada Lovelace please');
  assert.equal(r.entities.length, 0);
});

test('DUPLICATE display name → wrapped <at>Name</at> also stays plain (collision gate)', () => {
  const r = renderMentions('<at>Ada Lovelace</at> ping', CONV, TWO_ADAS());
  // Phase 1 leaves an unresolved name as plain `@Name`; Phase 2 sees the
  // ambiguity and does not guess → no entity, no wrong-person notify.
  assert.equal(r.text, '@Ada Lovelace ping');
  assert.equal(r.entities.length, 0);
});

test('@Adam does NOT match roster "Ada" (right-boundary required)', () => {
  const ada = { mri: '29:ada', aadOid: null, displayName: 'Ada' };
  const r = renderMentions('ping @Adam now', CONV, makeMembers([ada]));
  assert.equal(r.text, 'ping @Adam now');
  assert.equal(r.entities.length, 0);
});

test('@Copilot (never-seen / product noun) stays plain text', () => {
  const r = renderMentions('ask @Copilot about it', CONV, oneMember());
  assert.equal(r.text, 'ask @Copilot about it');
  assert.equal(r.entities.length, 0);
});

test('multiple bare @Name mentions in one message both resolve', () => {
  const alice = { mri: '29:alice', aadOid: null, displayName: 'Alice' };
  const bob = { mri: '29:bob', aadOid: null, displayName: 'Bob' };
  const r = renderMentions('@Alice and @Bob ship it', CONV, makeMembers([alice, bob]));
  assert.equal(r.text, '<at>Alice</at> and <at>Bob</at> ship it');
  assert.equal(r.entities.length, 2);
  assert.deepEqual(r.entities.map((e) => e.mentioned.id), ['29:alice', '29:bob']);
});

test('bare @CJKName resolves via roster exact match', () => {
  const lilei = { mri: '29:lilei', aadOid: null, displayName: '李雷' };
  const r = renderMentions('@李雷 你好', CONV, makeMembers([lilei]));
  assert.equal(r.text, '<at>李雷</at> 你好');
  assert.equal(r.entities.length, 1);
  assert.equal(r.entities[0].mentioned.id, '29:lilei');
});

test('longest roster name wins: @Ada Lovelace beats a roster "Ada"', () => {
  const ada = { mri: '29:ada-short', aadOid: null, displayName: 'Ada' };
  const adaL = { mri: '29:ada-long', aadOid: null, displayName: 'Ada Lovelace' };
  const r = renderMentions('@Ada Lovelace ok', CONV, makeMembers([ada, adaL]));
  assert.equal(r.text, '<at>Ada Lovelace</at> ok');
  assert.equal(r.entities.length, 1);
  assert.equal(r.entities[0].mentioned.id, '29:ada-long');
});

test('shorter roster name matches when the longer does not: @Ada resolves to "Ada"', () => {
  const ada = { mri: '29:ada-short', aadOid: null, displayName: 'Ada' };
  const adaL = { mri: '29:ada-long', aadOid: null, displayName: 'Ada Lovelace' };
  const r = renderMentions('@Ada ok', CONV, makeMembers([ada, adaL]));
  assert.equal(r.text, '<at>Ada</at> ok');
  assert.equal(r.entities.length, 1);
  assert.equal(r.entities[0].mentioned.id, '29:ada-short');
});

test('bare @Name with an empty roster stays plain (no crash)', () => {
  const r = renderMentions('@Ada Lovelace hi', CONV, makeMembers([]));
  assert.equal(r.text, '@Ada Lovelace hi');
  assert.equal(r.entities.length, 0);
});

test('an email address is still never treated as a bare mention (left boundary)', () => {
  const ada = { mri: '29:ada', aadOid: null, displayName: 'bar.com' };
  // Even with a roster name that could prefix-match after the `@`, the `@` is
  // glued to a letter (`foo@`), so it is an email, not a mention.
  const r = renderMentions('mail foo@bar.com now', CONV, makeMembers([ada]));
  assert.equal(r.text, 'mail foo@bar.com now');
  assert.equal(r.entities.length, 0);
});

test('a bare @Name and a wrapped-id mention coexist; the wrapped one is untouched', () => {
  const grace = { mri: '29:grace', aadOid: null, displayName: 'Grace Hopper' };
  const r = renderMentions(
    '@[Ada Lovelace](0a1b2c3d-4e5f-6a7b-8c9d-ef0123456789) tell @Grace Hopper',
    CONV,
    makeMembers([ADA, grace]),
  );
  assert.equal(r.text, '<at>Ada Lovelace</at> tell <at>Grace Hopper</at>');
  assert.equal(r.entities.length, 2);
  assert.deepEqual(r.entities.map((e) => e.mentioned.id), ['29:1AdaLovelaceConversationMri', '29:grace']);
});

test('unknown explicit identity never falls back to a same-name scoped member', () => {
  const unknown = '99999999-8888-7777-6666-555555555555';
  for (const input of [
    `@[Ada Lovelace](${unknown})`,
    `<at>Ada Lovelace:${unknown}</at>`,
    `@Ada Lovelace:${unknown}`,
    '@[Ada Lovelace](29:unknown)',
    '@[Ada Lovelace](invalid-id)',
  ]) {
    const r = renderMentions(input, CONV, oneMember());
    assert.equal(r.text, '@Ada Lovelace', input);
    assert.equal(r.entities.length, 0, input);
    assert.equal(r.unresolved.length, 1, input);
  }
});

test('unresolved explicit fallback stays protected while independent bare name resolves', () => {
  const r = renderMentions(
    '@[Ada Lovelace](29:unknown) then @Ada Lovelace',
    CONV,
    oneMember(),
  );
  assert.equal(r.text, '@Ada Lovelace then <at>Ada Lovelace</at>');
  assert.equal(r.entities.length, 1);
  assert.deepEqual(r.unresolved, ['29:unknown']);
});

test('explicit handles use the trusted cached label, not the model label', () => {
  const r = renderMentions(`@[Wrong Person](${ADA.aadOid})`, CONV, oneMember());
  assert.equal(r.text, '<at>Ada Lovelace</at>');
  assert.equal(r.entities[0].mentioned.name, ADA.displayName);
});

test('scoped AAD identity and full names match case-insensitively', () => {
  for (const input of [`@${ADA.aadOid.toUpperCase()}`, '@aDA lOVELACE', '<at>ADA LOVELACE</at>']) {
    const r = renderMentions(input, CONV, oneMember());
    assert.equal(r.text, '<at>Ada Lovelace</at>');
    assert.equal(r.entities[0].mentioned.id, ADA.mri);
  }
});

test('invalid scoped AAD metadata cannot become an Adaptive Card mention id', () => {
  const r = renderMentions('@Ada Lovelace', CONV, makeMembers([{ ...ADA, aadOid: 'not-a-guid' }]), {
    preferAadOid: true,
  });
  assert.equal(r.entities[0].mentioned.id, ADA.mri);
});

test('malformed bare explicit handles cannot become partial-ID or name-only matches', () => {
  for (const input of [`@Ada Lovelace:${ADA.aadOid}x`, '@Ada Lovelace:not-an-id', `@${ADA.aadOid}x`]) {
    const r = renderMentions(input, CONV, oneMember());
    assert.equal(r.text, input);
    assert.equal(r.entities.length, 0);
  }
});

test('roster read errors propagate instead of silently returning plain text', () => {
  const members = oneMember();
  members.listForConversation = () => { throw new Error('roster unavailable'); };
  assert.throws(() => renderMentions('@Ada Lovelace', CONV, members), /roster unavailable/);
});
