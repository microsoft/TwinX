// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Teams-bound stripping of bot mention entities (#484).
//
// Teams rejects a mention entity whose target is a bot and then binds the body's
// positional `<at id="N">` placeholders to whatever mentions it did accept, so a
// human cc'd at the end of the message can surface as the first bot addressee.
// The Teams copy therefore carries bot mentions as marker text and no entity,
// while the original activity — the one Peer routing reads — is left untouched.
import test from 'node:test';
import assert from 'node:assert/strict';

import { botMentionMarker, stripBotMentionsForTeams } from '../dist/relay/bot-mentions.js';

const BOT_A = '28:00000000-0000-4000-8000-000000000102';
const BOT_B = '28:7fafc1a3-6794-46ad-b51f-5c124b5b340f';
const HUMAN = '29:1HumanConversationMri';

const mention = (id, name) => ({ type: 'mention', text: `<at>${name}</at>`, mentioned: { id, name } });

test('bot mentions leave as marker text while the human mention and its entity stay', () => {
  const activity = {
    type: 'message',
    text: '<at>Twin Dev</at> 与 <at>Kai Twin</at>，抄送 <at>Jun Li</at> —— 请看 PR。',
    entities: [mention(BOT_A, 'Twin Dev'), mention(BOT_B, 'Kai Twin'), mention(HUMAN, 'Jun Li')],
  };
  const original = structuredClone(activity);

  const { activity: teams, strippedBotIds } = stripBotMentionsForTeams(activity);

  assert.deepEqual(strippedBotIds, [BOT_A, BOT_B]);
  assert.equal(
    teams.text,
    `${botMentionMarker('Twin Dev')} 与 ${botMentionMarker('Kai Twin')}，抄送 <at>Jun Li</at> —— 请看 PR。`,
  );
  // Exactly one `<at>` placeholder is left, so Teams' positional numbering and its
  // accepted mentions array cannot drift apart.
  assert.equal(teams.text.match(/<at>/g).length, 1);
  assert.deepEqual(teams.entities, [mention(HUMAN, 'Jun Li')]);
  // The caller still routes Peer delivery off the untouched original.
  assert.deepEqual(activity, original);
});

test('a message addressing only bots keeps its text and drops the entities array', () => {
  const { activity: teams, strippedBotIds } = stripBotMentionsForTeams({
    type: 'message',
    text: '<at>Twin Dev</at> ping',
    entities: [mention(BOT_A, 'Twin Dev')],
  });
  assert.deepEqual(strippedBotIds, [BOT_A]);
  assert.equal(teams.text, `${botMentionMarker('Twin Dev')} ping`);
  assert.equal('entities' in teams, false);
});

// twin-main styled bot mentions itself, first as `@<at>Name</at>` and later without
// the literal `@`. Both wrappers must collapse whole: leaving one behind would nest a
// span inside a span, or leave that `@` in the text.
test('either legacy decorated form collapses, leaving one span and no @', () => {
  const markup = '<at>Twin Dev</at>';
  const decorated = [
    `<span style="color:#1687D9"><u>@${markup}</u></span>`,
    `<span style="color:#1687D9"><u>${markup}</u></span>`,
  ];
  for (const text of decorated) {
    const { activity: teams } = stripBotMentionsForTeams({
      type: 'message',
      text: `${text} ping`,
      entities: [mention(BOT_A, 'Twin Dev')],
    });
    assert.equal(teams.text, `${botMentionMarker('Twin Dev')} ping`);
    assert.doesNotMatch(teams.text, /@|<at>/);
    assert.equal(teams.text.match(/<span/g).length, 1);
  }
});

test('escaped display names, repeats and non-mention entities survive unchanged', () => {
  // A sender emits one entity per occurrence, so a name mentioned twice carries two.
  const amp = { type: 'mention', text: '<at>Twin &amp; Helper</at>', mentioned: { id: BOT_A, name: 'Twin & Helper' } };
  const { activity: teams } = stripBotMentionsForTeams({
    type: 'message',
    text: '<at>Twin &amp; Helper</at> 和 <at>Twin &amp; Helper</at>',
    entities: [amp, { ...amp }, { type: 'clientInfo', locale: 'zh-CN' }],
  });
  assert.equal(teams.text, `${botMentionMarker('Twin &amp; Helper')} 和 ${botMentionMarker('Twin &amp; Helper')}`);
  assert.deepEqual(teams.entities, [{ type: 'clientInfo', locale: 'zh-CN' }]);
});

test('activities without a bot mention are returned as-is', () => {
  const human = { type: 'message', text: '<at>Jun Li</at> hi', entities: [mention(HUMAN, 'Jun Li')] };
  assert.equal(stripBotMentionsForTeams(human).activity, human);
  const typing = { type: 'typing' };
  assert.equal(stripBotMentionsForTeams(typing).activity, typing);
  const card = { type: 'message', attachments: [{ contentType: 'application/vnd.microsoft.card.adaptive' }] };
  assert.equal(stripBotMentionsForTeams(card).activity, card);
});

// A model frequently writes its own literal `@` in front of the tag it read inbound —
// a habit it picked up from reading `@` in other bots' messages. The marker carries no
// `@` of its own, and the sender's is absorbed, so nothing in the text feeds the habit.
test('a literal @ the sender wrote in front of a bot mention is absorbed entirely', () => {
  const markup = '<at>Twin Dev</at>';
  const inputs = [
    `@${markup} ping`,
    `@<span style="color:#1687D9"><u>@${markup}</u></span> ping`,
    `@<span style="color:#1687D9"><u>${markup}</u></span> ping`,
  ];
  for (const text of inputs) {
    const { activity: teams } = stripBotMentionsForTeams({
      type: 'message',
      text,
      entities: [mention(BOT_A, 'Twin Dev')],
    });
    assert.equal(teams.text, `${botMentionMarker('Twin Dev')} ping`);
    assert.doesNotMatch(teams.text, /@/);
  }
});

test('a plain-text activity gets a bare marker, since Teams escapes markup there', () => {
  const { activity: teams } = stripBotMentionsForTeams({
    type: 'message',
    textFormat: 'plain',
    text: '<at>Twin &amp; Helper</at> ping',
    entities: [{ type: 'mention', text: '<at>Twin &amp; Helper</at>', mentioned: { id: BOT_A, name: 'Twin & Helper' } }],
  });
  assert.equal(teams.text, 'Twin & Helper ping');
  assert.doesNotMatch(teams.text, /<span|<u>|&amp;|@/);
});

test('an extendedmarkdown activity gets a bare bot marker while keeping human <at> mentions and textFormat', () => {
  for (const textFormat of ['extendedmarkdown', 'ExtendedMarkdown']) {
    const activity = {
      type: 'message',
      textFormat,
      text: '<at>Twin &amp; Helper</at> cc <at>Alice Example</at>\n\n| A | B |\n|---|---|\n| 1 | 2 |',
      entities: [
        { type: 'mention', text: '<at>Twin &amp; Helper</at>', mentioned: { id: BOT_A, name: 'Twin & Helper' } },
        mention(HUMAN, 'Alice Example'),
      ],
    };
    const original = structuredClone(activity);
    const { activity: teams, strippedBotIds } = stripBotMentionsForTeams(activity);
    assert.deepEqual(strippedBotIds, [BOT_A]);
    assert.equal(teams.textFormat, textFormat);
    assert.equal(teams.text, 'Twin & Helper cc <at>Alice Example</at>\n\n| A | B |\n|---|---|\n| 1 | 2 |');
    assert.doesNotMatch(teams.text, /<span|<u>/);
    assert.deepEqual(teams.entities, [mention(HUMAN, 'Alice Example')]);
    assert.deepEqual(activity, original);
  }
});

// A person and a bot can share a display name, which makes their `<at>` markup
// identical. Rewriting both occurrences would leave the surviving human entity with
// no markup to bind to, and Teams fails the whole send with 400.
test('a bot and a human sharing a display name each keep exactly one occurrence', () => {
  const name = 'Alex Twin';
  const markup = `<at>${name}</at>`;
  const human = { type: 'mention', text: markup, mentioned: { id: HUMAN, name } };
  const { activity: teams, strippedBotIds } = stripBotMentionsForTeams({
    type: 'message',
    text: `${markup} 和 ${markup} 请看一下`,
    entities: [{ type: 'mention', text: markup, mentioned: { id: BOT_A, name } }, human],
  });
  assert.deepEqual(strippedBotIds, [BOT_A]);
  assert.equal(teams.text, `${botMentionMarker(name)} 和 ${markup} 请看一下`);
  assert.deepEqual(teams.entities, [human]);
  // The invariant Teams enforces: every entity that is still attached must be findable.
  for (const entity of teams.entities) assert.ok(teams.text.includes(entity.text));
});

test('a single shared occurrence is left to the human entity that still needs it', () => {
  const name = 'Alex Twin';
  const markup = `<at>${name}</at>`;
  const human = { type: 'mention', text: markup, mentioned: { id: HUMAN, name } };
  const { activity: teams, strippedBotIds } = stripBotMentionsForTeams({
    type: 'message',
    // One occurrence, claimed by both a bot and a same-named human.
    text: `${markup} 请看一下`,
    entities: [{ type: 'mention', text: markup, mentioned: { id: BOT_A, name } }, human],
  });
  // The bot entity still goes — Teams would reject it — but the markup stays put so
  // the human mention keeps binding and notifying instead of the send failing.
  assert.deepEqual(strippedBotIds, [BOT_A]);
  assert.equal(teams.text, `${markup} 请看一下`);
  assert.deepEqual(teams.entities, [human]);
});

test('a bot entity whose markup is absent is still dropped, never sent to Teams', () => {
  // Teams answers 400 "Mention entity does not match text" for exactly this shape,
  // so the entity must go even though there is no text to rewrite.
  const { activity: teams, strippedBotIds } = stripBotMentionsForTeams({
    type: 'message',
    text: 'plain @Twin Dev with no markup',
    entities: [{ type: 'mention', mentioned: { id: BOT_A, name: 'Twin Dev' } }],
  });
  assert.deepEqual(strippedBotIds, [BOT_A]);
  assert.equal(teams.text, 'plain @Twin Dev with no markup');
  assert.equal('entities' in teams, false);
});

test('card mention stripping reserves same-named human markup across separate TextBlocks without mutating the source', () => {
  const name = 'Alex Twin';
  const human = mention(HUMAN, name);
  const activity = {
    type: 'message',
    attachments: [{
      contentType: 'application/vnd.microsoft.card.adaptive',
      content: {
        type: 'AdaptiveCard',
        body: [
          { type: 'TextBlock', text: `<at>${name}</at> first` },
          { type: 'Container', items: [{ type: 'TextBlock', text: `<at>${name}</at> second` }] },
          {
            type: 'Table',
            rows: [{
              type: 'TableRow',
              cells: [{ type: 'TableCell', items: [{ type: 'TextBlock', text: '<at>Bot B</at> cell' }] }],
            }],
          },
        ],
        msteams: { width: 'Full', entities: [mention(BOT_A, name), human, mention(BOT_B, 'Bot B')] },
      },
    }],
  };
  const original = structuredClone(activity);
  const stripped = stripBotMentionsForTeams(activity);
  assert.deepEqual(stripped.strippedBotIds, [BOT_A, BOT_B]);
  const card = stripped.activity.attachments[0].content;
  assert.equal(card.body[0].text, 'Alex Twin first');
  assert.equal(card.body[1].items[0].text, '<at>Alex Twin</at> second');
  assert.equal(card.body[2].rows[0].cells[0].items[0].text, 'Bot B cell');
  assert.deepEqual(card.msteams, { width: 'Full', entities: [human] });
  assert.deepEqual(activity, original);
  assert.equal(stripped.activity.text, undefined);
});
