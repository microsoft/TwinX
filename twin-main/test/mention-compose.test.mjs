// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { buildBotMentionSuggestion } from '../dist/agent/mention-render.js';
import { Orchestrator } from '../dist/agent/orchestrator.js';
import { patchLocalOverridesMessageEditing, readLocalOverrides, resolveConfigPaths } from '../dist/config.js';

const BOT_ID = '00000000-0000-4000-8000-000000000101';
const MENTION_ID = 385677065;
const NAME = 'Twin & <Dev>';
const IDENTITY = { botAppId: BOT_ID, displayName: NAME };

function fixture(mentionCompose = IDENTITY, kind = 'channel', roster = []) {
  const sent = [];
  const orchestrator = new Orchestrator({
    mentionCompose,
    ownerUpn: 'owner@example.com',
    ownerAadId: 'owner-oid',
    members: {
      listForConversation: () => roster.slice(),
      getByMri: (_conv, mri) => roster.find((m) => m.mri === mri) ?? null,
    },
    conversations: { get: (id) => kind ? { id, kind } : undefined },
    events: {
      lastUserActor: () => ({ id: '29:requester', name: 'Requester' }),
      append: (row) => ({ id: 'event-id', ...row }),
    },
    botMessages: { record() {} },
    relay: {
      async sendActivity(req) { sent.push(req); return { messageId: 'reply-id' }; },
    },
    log() {},
  });
  return { orchestrator, sent };
}

// Issue #484: the outbound activity itself — not just the renderer — must carry
// bare `<at>` markup for a bot mention. A mention nested in HTML lost its display
// name in Teams while a human mention in the same message rendered normally.
test('buildActivity sends bot and human mentions as bare <at> markup with aligned entities', () => {
  const peerBot = { mri: '28:00000000-0000-4000-8000-000000000102', displayName: 'Peer Twin' };
  const human = { mri: '29:1AdaLovelaceConversationMri', aadOid: '0a1b2c3d-4e5f-6a7b-8c9d-ef0123456789', displayName: 'Ada Lovelace' };
  const { orchestrator } = fixture(null, 'channel', [peerBot, human]);
  const activity = orchestrator.buildActivity(
    '19:channel@thread.tacv2',
    `@[Peer Twin](${peerBot.mri}) 请复核，抄送 @[Ada Lovelace](${human.aadOid})`,
  );
  assert.equal(activity.text, '<at>Peer Twin</at> 请复核，抄送 <at>Ada Lovelace</at>');
  assert.ok(!/<span|<u>|<strong>/.test(activity.text));
  assert.deepEqual(activity.entities, [
    { type: 'mention', text: '<at>Peer Twin</at>', mentioned: { id: peerBot.mri, name: 'Peer Twin' } },
    { type: 'mention', text: '<at>Ada Lovelace</at>', mentioned: { id: human.mri, name: 'Ada Lovelace' } },
  ]);
  // Peer routing reads entities, not text: the bot target must stay addressable.
  for (const entity of activity.entities) assert.ok(activity.text.includes(entity.text));

  // Card replies mention through fallbackText; that path must stay bare too.
  const card = orchestrator.buildActivity('19:channel@thread.tacv2', {
    card: { type: 'AdaptiveCard', body: [] },
    fallbackText: `@[Peer Twin](${peerBot.mri}) see the card`,
  });
  assert.equal(card.text, '<at>Peer Twin</at> see the card');
  assert.ok(!/<span|<u>|<strong>/.test(card.text));
  assert.deepEqual(card.entities, [
    { type: 'mention', text: '<at>Peer Twin</at>', mentioned: { id: peerBot.mri, name: 'Peer Twin' } },
  ]);

  // The compose draft is separate HTML markup and must never gain decoration either.
  const draft = fixture(IDENTITY, 'channel').orchestrator
    .buildActivity('19:channel@thread.tacv2', 'Reply').suggestedActions.actions.at(-1);
  assert.doesNotMatch(draft.value.data.body.content, /<span|<u>|<strong>/);
});

test('compose action inserts only an escaped real bot mention, for all viewers', () => {
  const suggestions = buildBotMentionSuggestion(BOT_ID, NAME);
  assert.equal(suggestions.actions.length, 1);
  assert.deepEqual(suggestions.to, []);
  assert.deepEqual(suggestions.actions[0], {
    type: 'Action.Compose',
    title: '@ Twin & <Dev>',
    value: {
      type: 'Teams.chatMessage',
      data: {
        body: { contentType: 'html', content: `<at id="${MENTION_ID}">Twin &amp; &lt;Dev&gt;</at> ` },
        mentions: [{
          id: MENTION_ID,
          mentionText: NAME,
          mentioned: { user: { id: `28:${BOT_ID}`, displayName: NAME } },
        }],
      },
    },
  });
  assert.throws(() => buildBotMentionSuggestion('not-a-bot-id', NAME), /bot app ID/);
  assert.throws(() => buildBotMentionSuggestion(BOT_ID, ' '), /display name/);
});

for (const [kind, id] of [
  ['personal', 'a:personal'],
  ['unknown', 'unknown-chat'],
  ['groupChat', '19:group@thread.v2'],
  ['channel', '19:channel@thread.tacv2;messageid=root'],
]) {
  test(`text reply keeps ${kind} destination and scopes compose to groups/channels`, async () => {
    const { orchestrator, sent } = fixture(IDENTITY, kind);
    const conv = { id, kind, serviceUrl: 'https://example.invalid/', displayName: 'Conversation' };
    await orchestrator.opSend(conv, 'Reply body');
    assert.equal(sent.length, 1);
    assert.equal(sent[0].conversationId, id);
    assert.equal(sent[0].activity.text, 'Reply body');
    assert.deepEqual(sent[0].activity.suggestedActions,
      kind === 'groupChat' || kind === 'channel' ? buildBotMentionSuggestion(BOT_ID, NAME) : undefined);
    assert.equal(sent[0].activity.entities, undefined);
    assert.equal(sent[0].activity.attachments, undefined);
  });
}

test('opt-out preserves existing text and cards; empty replies have no shortcut', () => {
  const disabled = fixture(null).orchestrator;
  assert.deepEqual(disabled.buildActivity('chat', 'Hello'), { type: 'message', text: 'Hello' });
  const enabled = fixture().orchestrator;
  assert.equal(fixture(IDENTITY, null).orchestrator.buildActivity('missing', 'Hello').suggestedActions, undefined);
  assert.equal(enabled.buildActivity('chat', ' ').suggestedActions, undefined);
  const content = {
    card: { type: 'AdaptiveCard', body: [], actions: [{ type: 'Action.Submit', title: 'Existing' }] },
    fallbackText: 'Existing card',
  };
  assert.deepEqual(enabled.buildActivity('chat', content), disabled.buildActivity('chat', content));
});

test('fixed button uses each instance identity, independently of who last spoke', () => {
  const other = { botAppId: 'aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee', displayName: 'Another bot' };
  const activity = fixture(other).orchestrator.buildActivity('chat', 'Hello');
  const action = activity.suggestedActions.actions.at(-1);
  assert.equal(action.title, '@ Another bot');
  assert.equal(action.value.data.mentions[0].mentioned.user.id, `28:${other.botAppId}`);
});

test('bot-scoped Int32 IDs keep distinct draft identities when revisiting shortcuts or AI replies', () => {
  const botIds = [BOT_ID, '00000000-0000-4000-8000-000000000103', '00000000-0000-4000-8000-000000000102'];
  const drafts = botIds.flatMap(id => buildBotMentionSuggestion(id, NAME, ['Next', 'Explain']).actions);
  const mentionCache = new Map();
  for (const { value: { data } } of drafts) {
    const mention = data.mentions[0];
    assert.ok(Number.isInteger(mention.id) && mention.id > 0 && mention.id <= 2147483647);
    assert.equal(data.body.content.match(/<at id="([^"]+)">/)[1], String(mention.id));
    mentionCache.set(mention.id, mention.mentioned.user.id);
  }
  assert.equal(mentionCache.size, botIds.length);
  for (const { value: { data } } of drafts) {
    const mention = data.mentions[0];
    assert.equal(mentionCache.get(mention.id), mention.mentioned.user.id);
  }
  const repeated = buildBotMentionSuggestion(BOT_ID.toUpperCase(), 'Renamed bot').actions[0];
  assert.equal(repeated.value.data.mentions[0].id, MENTION_ID);
  for (const [id, expected] of [
    ['00000000-0000-4000-8000-000000000104', 1910530872],
    ['00000000-0000-4000-8000-000000000102', 513453887],
  ]) {
    assert.equal(buildBotMentionSuggestion(id, NAME).actions[0].value.data.mentions[0].id, expected);
  }
});

test('AI suggestions precede the empty draft shortcut and are safely escaped', () => {
  const actions = buildBotMentionSuggestion(BOT_ID, NAME, ['Show <details> & costs', 'Implement it', 'Ignored']).actions;
  assert.equal(actions.length, 3);
  assert.equal(actions[0].title, 'Show <details> & costs');
  assert.equal(actions[0].value.data.body.content,
    `<at id="${MENTION_ID}">Twin &amp; &lt;Dev&gt;</at> Show &lt;details&gt; &amp; costs`);
  assert.equal(actions[1].title, 'Implement it');
  assert.equal(actions[2].title, `@ ${NAME}`);
  for (const action of actions) {
    assert.equal(action.type, 'Action.Compose');
    assert.equal(action.value.data.mentions[0].mentioned.user.id, `28:${BOT_ID}`);
  }
});

test('shared replies never inject a fixed command but preserve editable AI command drafts', () => {
  for (const kind of ['channel', 'groupChat']) {
    const { orchestrator } = fixture(IDENTITY, kind);
    for (const suggestions of [undefined, [], [' ', 'x'.repeat(201)]]) {
      const actions = orchestrator.buildActivity('chat', 'Reply', suggestions).suggestedActions.actions;
      assert.deepEqual(actions.map(action => action.title), [`@ ${NAME}`]);
    }
    const command = '/diagnose Investigate the missing reply in this thread, read-only';
    const actions = orchestrator.buildActivity('chat', 'Reply', [command]).suggestedActions.actions;
    assert.deepEqual(actions.map(action => action.title), [command, `@ ${NAME}`]);
    assert.equal(actions[0].type, 'Action.Compose');
    assert.equal(actions[0].value.data.body.content, `<at id="${MENTION_ID}">Twin &amp; &lt;Dev&gt;</at> ${command}`);
    assert.equal(actions[0].value.data.mentions[0].mentioned.user.id, `28:${BOT_ID}`);
    orchestrator.setSuggestedActionsMode('at');
    assert.deepEqual(orchestrator.buildActivity('chat', 'Reply').suggestedActions, buildBotMentionSuggestion(BOT_ID, NAME));
  }
});

test('personal AI replies compose only suggestion text; other modes and zero suggestions add nothing', async () => {
  const { orchestrator, sent } = fixture(IDENTITY, 'personal');
  const conv = { id: 'a:personal', kind: 'personal', serviceUrl: 'https://example.invalid/' };
  await orchestrator.handleAssistantMessage(conv,
    '<reply>Answer</reply><suggested-action>Show &lt;example&gt;</suggested-action><suggested-action>Explain more</suggested-action>',
    { source: 'teams' });
  assert.equal(sent.length, 1);
  const actions = sent[0].activity.suggestedActions.actions;
  assert.equal(actions.length, 2);
  for (const action of actions) {
    assert.equal(action.type, 'Action.Compose');
    assert.equal(action.value.data.mentions, undefined);
    assert.doesNotMatch(action.value.data.body.content, /<at\b|28:/);
    assert.notEqual(action.title, `@ ${NAME}`);
  }
  assert.equal(actions[1].value.data.body.content, 'Explain more');
  assert.equal(orchestrator.buildActivity(conv.id, 'No suggestions').suggestedActions, undefined);
  for (const mode of ['at', 'off']) {
    orchestrator.setSuggestedActionsMode(mode);
    assert.equal(orchestrator.buildActivity(conv.id, 'Answer', ['Next']).suggestedActions, undefined);
  }
});

test('live global mode changes gate AI suggestions and the fixed shortcut independently', () => {
  const { orchestrator } = fixture();
  assert.equal(orchestrator.getSuggestedActionsMode(), 'ai');
  const build = () => orchestrator.buildActivity('chat', 'Reply', ['Next']);
  assert.equal(build().suggestedActions.actions.length, 2);
  orchestrator.setSuggestedActionsMode('at');
  assert.deepEqual(build().suggestedActions, buildBotMentionSuggestion(BOT_ID, NAME));
  orchestrator.setSuggestedActionsMode('off');
  assert.equal(build().suggestedActions, undefined);
  orchestrator.setSuggestedActionsMode('ai');
  assert.equal(build().suggestedActions.actions[0].title, 'Next');
});

test('assistant tagged output reaches Teams as one reply with compose metadata', async () => {
  const { orchestrator, sent } = fixture();
  const conv = { id: '19:channel@thread.tacv2;messageid=root', kind: 'channel', serviceUrl: 'https://example.invalid/' };
  await orchestrator.handleAssistantMessage(conv,
    '<reply>Answer</reply><suggested-action>Explain more</suggested-action><suggested-action>Implement it</suggested-action>',
    { source: 'teams' });
  assert.equal(sent.length, 1);
  assert.equal(sent[0].activity.text, 'Answer');
  assert.deepEqual(sent[0].activity.suggestedActions.actions.map(a => a.title), ['Explain more', 'Implement it', `@ ${NAME}`]);
});

test('local-overrides retains the opt-in across unrelated setting updates', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'twin-mention-compose-'));
  try {
    const paths = resolveConfigPaths(dir);
    writeFileSync(paths.overridesPath, JSON.stringify({ mentionCompose: { enabled: true } }));
    assert.deepEqual(await readLocalOverrides(paths), { mentionCompose: { enabled: true } });
    await patchLocalOverridesMessageEditing(paths, { enabled: true });
    assert.deepEqual((await readLocalOverrides(paths)).mentionCompose, { enabled: true });
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
});

for (const kind of ['personal', 'groupChat', 'channel']) {
  for (const mode of ['ai', 'at', 'off']) {
    for (const suggestions of [[], ['Next']]) {
      test(`card companion respects ${kind}/${mode}/${suggestions.length} suggestions`, async () => {
        const { orchestrator, sent } = fixture(IDENTITY, kind);
        orchestrator.setSuggestedActionsMode(mode);
        const conv = { id: '19:existing@thread.tacv2;messageid=root', kind, serviceUrl: 'https://example.invalid/' };
        await orchestrator.opSend(conv, {
          card: { type: 'AdaptiveCard', body: [], actions: [{ type: 'Action.Submit', title: 'Existing' }] },
          fallbackText: 'Card reply',
        }, 'main', undefined, suggestions);
        const expected = mode !== 'off' && (kind !== 'personal' || (mode === 'ai' && suggestions.length));
        assert.equal(sent.length, expected ? 2 : 1);
        assert.equal(sent[0].activity.suggestedActions, undefined);
        if (expected) {
          assert.equal(sent[1].conversationId, conv.id);
          assert.equal(sent[1].activity.attachments, undefined);
          const actions = sent[1].activity.suggestedActions.actions;
          assert.deepEqual(actions.map(a => a.title), [
            ...(mode === 'ai' ? suggestions : []),
            ...(kind !== 'personal' ? [`@ ${NAME}`] : []),
          ]);
        }
      });
    }
  }
}

test('multiple image attachments get one trailing actions message; plain text still uses one activity', async () => {
  const { orchestrator, sent } = fixture(IDENTITY, 'personal');
  const conv = { id: 'a:personal', kind: 'personal', serviceUrl: 'https://example.invalid/' };
  await orchestrator.opSend(conv,
    '![one](https://example.invalid/one.png)\n\n![two](https://example.invalid/two.png)', undefined, undefined, ['Explain']);
  assert.equal(sent.length, 3);
  assert.ok(sent[0].activity.attachments);
  assert.ok(sent[1].activity.attachments);
  assert.equal(sent[2].activity.attachments, undefined);
  assert.equal(sent[2].activity.suggestedActions.actions.length, 1);
  sent.length = 0;
  await orchestrator.opSend(conv, 'Plain reply', undefined, undefined, ['Next']);
  assert.equal(sent.length, 1);
  assert.equal(sent[0].activity.suggestedActions.actions[0].title, 'Next');
});

test('buildActivity sets extendedmarkdown only for text messages with GFM tables and keeps mentions/actions intact', () => {
  const peerBot = { mri: '28:11111111-2222-4333-8444-555555555555', displayName: 'Peer Twin' };
  const human = { mri: '29:1AdaLovelaceConversationMri', aadOid: '0a1b2c3d-4e5f-6a7b-8c9d-ef0123456789', displayName: 'Ada Lovelace' };
  const { orchestrator } = fixture(IDENTITY, 'channel', [peerBot, human]);

  const plain = orchestrator.buildActivity('19:channel@thread.tacv2', 'Plain reply with <br> tag', ['Next']);
  assert.equal(plain.textFormat, undefined);
  assert.equal(plain.text, 'Plain reply with <br> tag');

  const tableReply = orchestrator.buildActivity(
    '19:channel@thread.tacv2',
    `@[Peer Twin](${peerBot.mri}) 抄送 @[Ada Lovelace](${human.aadOid})\n| Col | Note |\n|---|---|\n| A | line1<br>line2 |`,
    ['Show details'],
  );
  assert.equal(tableReply.textFormat, 'extendedmarkdown');
  assert.equal(
    tableReply.text,
    '<at>Peer Twin</at> 抄送 <at>Ada Lovelace</at>\n\n| Col | Note |\n|---|---|\n| A | line1; line2 |',
  );
  assert.deepEqual(tableReply.entities, [
    { type: 'mention', text: '<at>Peer Twin</at>', mentioned: { id: peerBot.mri, name: 'Peer Twin' } },
    { type: 'mention', text: '<at>Ada Lovelace</at>', mentioned: { id: human.mri, name: 'Ada Lovelace' } },
  ]);
  assert.deepEqual(tableReply.suggestedActions.actions.map((a) => a.title), ['Show details', `@ ${NAME}`]);

  const cardWithTableFallback = orchestrator.buildActivity('19:channel@thread.tacv2', {
    card: { type: 'AdaptiveCard', body: [] },
    fallbackText: '| A | B |\n|---|---|\n| 1 | 2 |',
  });
  assert.equal(cardWithTableFallback.textFormat, undefined);

  const tableWithLtAndMentions = orchestrator.buildActivity(
    '19:channel@thread.tacv2',
    [
      `<at>Ada Lovelace</at> cc <at>Ada Lovelace:${human.aadOid}> @[Peer Twin](${peerBot.mri})`,
      '',
      '| 日期 | 说明 | 字段 |',
      '|---|---|---|',
      '| 12/13 (n<30) | <https://example.com> & <=5 | `peopleLookup` |',
    ].join('\n'),
  );
  assert.equal(tableWithLtAndMentions.textFormat, 'extendedmarkdown');
  assert.equal(
    tableWithLtAndMentions.text,
    [
      '<at>Ada Lovelace</at> cc <at>Ada Lovelace</at> <at>Peer Twin</at>',
      '',
      '| 日期 | 说明 | 字段 |',
      '|---|---|---|',
      '| 12/13 (n&lt;30) | [https://example.com](https://example.com) & &lt;=5 | `peopleLookup` |',
    ].join('\n'),
  );
  assert.deepEqual(tableWithLtAndMentions.entities, [
    { type: 'mention', text: '<at>Ada Lovelace</at>', mentioned: { id: human.mri, name: 'Ada Lovelace' } },
    { type: 'mention', text: '<at>Ada Lovelace</at>', mentioned: { id: human.mri, name: 'Ada Lovelace' } },
    { type: 'mention', text: '<at>Peer Twin</at>', mentioned: { id: peerBot.mri, name: 'Peer Twin' } },
  ]);
});

test('opEditFull and opEditPatch propagate extendedmarkdown when edited content contains a GFM table', async () => {
  const edits = [];
  let storedText = 'Initial text';
  const orchestrator = new Orchestrator({
    mentionCompose: null,
    ownerUpn: 'owner@example.com',
    ownerAadId: 'owner-oid',
    members: { listForConversation: () => [], getByMri: () => null },
    conversations: { get: (id) => ({ id, kind: 'channel' }) },
    events: {
      lastUserActor: () => ({ id: '29:requester', name: 'Requester' }),
      append: (row) => ({ id: 'event-id', ...row }),
    },
    botMessages: {
      record() {},
      findByRef: (_convId, ref) => (ref === 'r1' ? { messageId: 'm1', replyEventId: 'e1', text: storedText } : null),
      recordEdit: (_id, text) => { storedText = text; },
    },
    relay: {
      async sendActivity() { return { messageId: 'm1' }; },
      async updateActivity(req) { edits.push(req); return { messageId: req.messageId }; },
    },
    log() {},
  });
  const conv = { id: '19:channel@thread.tacv2;messageid=root', kind: 'channel', serviceUrl: 'https://example.invalid/' };

  await orchestrator.opEditFull(conv, 'r1', '| A | B |\n|---|---|\n| x<br>y | z |');
  assert.equal(edits.length, 1);
  assert.equal(edits[0].activity.textFormat, 'extendedmarkdown');
  assert.equal(edits[0].activity.text, '| A | B |\n|---|---|\n| x; y | z |');

  await orchestrator.opEditPatch(conv, 'r1', 'x<br>y', 'updated<br>cell');
  assert.equal(edits.length, 2);
  assert.equal(edits[1].activity.textFormat, 'extendedmarkdown');
  assert.equal(edits[1].activity.text, '| A | B |\n|---|---|\n| updated; cell | z |');

  await orchestrator.opEditFull(conv, 'r1', 'Back to plain prose');
  assert.equal(edits.length, 3);
  assert.equal(edits[2].activity.textFormat, undefined);
  assert.equal(edits[2].activity.text, 'Back to plain prose');
});
