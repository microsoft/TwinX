import test from 'node:test';
import assert from 'node:assert/strict';
import { randomUUID } from 'node:crypto';
import Database from 'better-sqlite3';
import { migrate } from '../dist/db.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { GlobalUsersRepo } from '../dist/repo/global-users.js';
import { TeamsCommands } from '../dist/teams-commands.js';
import { handleCommandCardClick } from '../dist/server.js';
import {
  COMMAND_CARD_ACTION,
  buildCommandCards,
  buildConfirmationQuickActions,
  buildModelQuickActions,
  buildSessionQuickActions,
  buildSettingGetQuickActions,
  buildSkillsQuickActions,
  buildStatusQuickActions,
  formatSharedCommandMessage,
  isCommandShareable,
  parseCommandCardAction,
} from '../dist/agent/command-cards.js';
import { isModelCommandInput, parseModelCommand } from '../dist/agent/model-command.js';

const BOT = '00000000-0000-4000-8000-000000000101';
const TENANT = '22222222-2222-4222-8222-222222222222';
const OWNER = '11111111-2222-4333-8444-555555555555';
const OTHER = 'aaaaaaaa-bbbb-4ccc-8ddd-eeeeeeeeeeee';
const CONV = '19:test@thread.tacv2;messageid=111';

test('isCommandShareable allows safe read/side-question commands and blocks sensitive or unconfirmed outputs', () => {
  for (const name of ['btw', 'ask', 'todos', 'session', 'model', 'context', 'usage', 'status', 'skills', 'mcp', 'help']) {
    assert.equal(isCommandShareable(name, '', { ok: true }), true, name);
    assert.equal(isCommandShareable(name, '', { ok: false }), false, `${name} failed`);
  }
  assert.equal(isCommandShareable('model', '', { ok: true }), true);
  assert.equal(isCommandShareable('model', 'model-1', { ok: true }), false);
  assert.equal(isCommandShareable('model', 'effort=high', { ok: true }), false);
  assert.equal(isCommandShareable('model', 'scope=global', { ok: true }), false);
  for (const sensitive of ['env', 'login', 'setting', 'stop', 'restart', 'new-session', 'diagnose']) {
    assert.equal(isCommandShareable(sensitive, '', { ok: true }), false, sensitive);
  }
  assert.equal(isCommandShareable('model', '', { ok: true, confirmationRequired: true }), false);
});

test('buildModelQuickActions generates unlimited model, effort, tier chips, and global default action', () => {
  const models = Array.from({ length: 12 }, (_, i) => `model-${i + 1}`);
  const actions = buildModelQuickActions({
    currentModelId: 'model-3',
    models,
    supportedEfforts: ['low', 'medium', 'high', 'xhigh'],
    supportedTiers: ['default', 'long_context'],
    effort: 'high',
    tier: 'default',
  }, { canApplyGlobal: true, isGlobalDefault: false });
  assert.equal(actions.filter(a => a.group === 'Models').length, 12);
  assert.equal(actions.filter(a => a.group === 'Effort').length, 4);
  assert.equal(actions.filter(a => a.group === 'Context tier').length, 2);
  assert.equal(actions.find(a => a.group === 'Global')?.command, '/model scope=global');
  const activeModel = actions.find(a => a.label === '✓ model-3');
  assert.equal(activeModel?.disabled, true);
  assert.equal(activeModel?.command, undefined);
  assert.equal(actions.find(a => a.label === 'model-7')?.command, '/model model-7');
  assert.equal(actions.find(a => a.label === '✓ high')?.disabled, true);
  assert.equal(actions.find(a => a.label === 'long_context')?.command, '/model tier=long_context');

  const alreadyGlobal = buildModelQuickActions({
    currentModelId: 'model-3',
    models,
    supportedEfforts: ['high'],
    supportedTiers: ['default'],
    effort: 'high',
    tier: 'default',
  }, { canApplyGlobal: true, isGlobalDefault: true });
  assert.equal(alreadyGlobal.find(a => a.group === 'Global')?.label, '✓ Global default');
  assert.equal(alreadyGlobal.find(a => a.group === 'Global')?.disabled, true);

  const cards = buildCommandCards({
    commandId: 'cmd-1',
    commandName: 'model',
    commandDisplay: '/model',
    reply: {
      ok: true,
      text: 'Model: model-3\n\nModels: model-1, model-2, model-3*\n\nEfforts: low, high\n\nTiers: default, long_context\n\n/model <id> [effort=...] [tier=default|long_context]',
      quickActions: actions,
      shareable: true,
    },
    isSharedConversation: true,
  });
  assert.ok(cards.card);
  assert.equal(cards.actionCard, undefined);
  // Option C renders model/effort/tier chips as ColumnSet rows and trims redundant plain-text lists on /model card
  const bodyText = cards.card.body[1].text;
  assert.equal(bodyText, 'Model: model-3');
  const chipRows = cards.card.body.filter(b => b.type === 'ColumnSet');
  assert.ok(chipRows.length >= 4);
  assert.ok(chipRows.every(row => row.columns.length - 1 <= 5));
  const footerSet = cards.card.body.find(b => b.type === 'ActionSet');
  assert.deepEqual(footerSet.actions.map(a => a.title), ['Send to conversation', 'Apply to global default']);
});

test('buildCommandCards falls back to compact actionCard when body exceeds 23 KB', () => {
  const longText = 'A'.repeat(25_000);
  const built = buildCommandCards({
    commandId: 'cmd-big',
    commandName: 'btw',
    commandDisplay: '/btw explain',
    reply: { ok: true, text: longText, shareable: true },
    isSharedConversation: true,
  });
  assert.equal(built.card, undefined);
  assert.ok(built.actionCard);
  assert.ok(Buffer.byteLength(JSON.stringify(built.actionCard), 'utf8') <= 23_000);
  const shareSet = built.actionCard.body.find(b => b.type === 'ActionSet');
  assert.deepEqual(shareSet.actions.map(a => a.data.mode), ['answer', 'qa']);
});

test('quick-action builders cover session, skills, status, confirmation, and scalar settings', () => {
  const sessionActions = buildSessionQuickActions('checkpoints', '#1 First step\n#2 Second step\n');
  assert.equal(sessionActions.find(a => a.label === '✓ Checkpoints')?.disabled, true);
  assert.equal(sessionActions.find(a => a.label === '#2')?.command, '/session checkpoints 2');

  const skillActions = buildSkillsQuickActions('list', '- `sample-workflow` — dev workflow\n- **minimal-code**: concise edits\n');
  assert.deepEqual(skillActions.map(a => a.command), ['/skills info sample-workflow', '/skills info minimal-code']);
  assert.deepEqual(buildSkillsQuickActions('info minimal-code', '...').map(a => a.command), ['/skills list']);

  assert.equal(buildStatusQuickActions({ idle: false, hasSession: true })[0].command, '/stop');
  assert.ok(buildStatusQuickActions({ idle: true, hasSession: true }).some(a => a.command === '/context'));

  assert.deepEqual(
    buildConfirmationQuickActions('/new-session confirm', 'Confirm reset').map(a => a.command ?? 'cancel'),
    ['/new-session confirm', 'cancel'],
  );

  const settingActions = buildSettingGetQuickActions('suggested-actions', 'off|at|ai', { effective: { mode: 'ai' } });
  assert.equal(settingActions.find(a => a.label === '✓ ai')?.disabled, true);
  assert.equal(settingActions.find(a => a.label === 'off')?.command, '/setting set suggested-actions off');
  assert.deepEqual(buildSettingGetQuickActions('working-hours', '{"enabled":true}', {}), []);
});

test('formatSharedCommandMessage formats btw answer-only, btw qa, and regular commands', () => {
  assert.equal(
    formatSharedCommandMessage({ commandName: 'btw', commandText: '/btw What is X?', reply: { text: 'X is 42.' }, mode: 'answer' }),
    '**Shared from `/btw`**\n\nX is 42.',
  );
  assert.equal(
    formatSharedCommandMessage({ commandName: 'btw', commandText: '/btw What is X?', reply: { text: 'X is 42.' }, mode: 'qa' }),
    '**Shared from `/btw`**\n\n> What is X?\n\nX is 42.',
  );
  assert.match(
    formatSharedCommandMessage({ commandName: 'todos', commandText: '/todos', reply: { text: 'done: ship', preformatted: true } }),
    /\*\*Shared from `\/todos`\*\*\n\n```\ndone: ship\n```/,
  );
});

test('handleCommandCardClick executes allowlisted run, share (idempotent), cancel, and rejects forged commands', async (t) => {
  const db = new Database(':memory:');
  migrate(db);
  t.after(() => db.close());
  const conversations = new ConversationsRepo(db);
  const users = new GlobalUsersRepo(db);
  conversations.upsertOnActivity({
    id: CONV, kind: 'channel', serviceUrl: 'https://smba.trafficmanager.net/amer/', tenantId: TENANT,
  });
  conversations.setEnabled(CONV, true);

  let currentModel = 'gpt-6-sol';
  const sharedPosts = [];
  const cardUpdates = [];
  const commands = new TeamsCommands({
    db,
    config: () => ({ botAppId: BOT, aadTenantId: TENANT, ownerOid: OWNER }),
    conversations,
    users,
    supportsCommandCards: () => true,
    run: async (_convId, name, input) => {
      if (name === 'model') {
        if (input) currentModel = input;
        return {
          ok: true,
          markdown: true,
          text: `Model: ${currentModel}`,
          quickActions: buildModelQuickActions({
            currentModelId: currentModel,
            models: ['gpt-6-sol', 'gemini-4-neon', 'claude-opus'],
            supportedEfforts: ['medium', 'high'],
            supportedTiers: ['default'],
            effort: 'medium',
            tier: 'default',
          }),
        };
      }
      if (name === 'new-session' && !input) {
        return {
          ok: true,
          markdown: true,
          confirmationRequired: true,
          text: 'Confirm reset?',
          quickActions: buildConfirmationQuickActions('/new-session confirm', 'Confirm reset'),
        };
      }
      return { ok: true, text: `ran ${name} ${input}`.trim() };
    },
  });

  const bundle = {
    conversations,
    users,
    commands,
    orchestrator: {
      shareCommandResultToConversation: async (_convId, record, mode) => {
        if (record.result?.shared) return { ok: true, messageId: record.result.shared.messageId, alreadyShared: true };
        const msgId = `shared-${sharedPosts.length + 1}`;
        sharedPosts.push({ id: record.id, mode, text: record.result.text });
        return { ok: true, messageId: msgId };
      },
    },
  };
  const relay = {
    updateOwnerTargetedCard: async (req) => { cardUpdates.push(req); return { messageId: req.messageId }; },
    sendOwnerTargetedCard: async () => ({ messageId: 'fallback-1' }),
  };

  // 1. Run /model initially -> returns Adaptive Card with 3 models + Share
  const initial = await commands.handleWithRecord({
    botAppId: BOT, tenantId: TENANT, actorOid: OWNER, conversationId: CONV,
    activityId: 'act-1', command: '/model', deadline: Date.now() + 60_000,
  });
  assert.ok(initial.reply.card);
  assert.ok(initial.id);

  // 2. Forged command NOT offered on the source card is rejected
  await handleCommandCardClick({
    activity: {
      id: 'act-forged', type: 'message', channelId: 'msteams', serviceUrl: 'https://smba.trafficmanager.net/amer/',
      conversation: { id: CONV, tenantId: TENANT, conversationType: 'channel' },
      from: { id: '29:owner', aadObjectId: OWNER }, recipient: { id: `28:${BOT}` }, replyToId: 'card-msg-1',
      value: { action: COMMAND_CARD_ACTION, op: 'run', command: '/restart-copilot confirm', sourceCommandId: initial.id },
    },
    conversationId: CONV, botId: `28:${BOT}`, ownerOid: OWNER, bundle, relay,
  });
  assert.equal(cardUpdates.length, 0);

  // 3. Non-owner click is rejected
  await handleCommandCardClick({
    activity: {
      id: 'act-other', type: 'message', channelId: 'msteams', serviceUrl: 'https://smba.trafficmanager.net/amer/',
      conversation: { id: CONV, tenantId: TENANT, conversationType: 'channel' },
      from: { id: '29:other', aadObjectId: OTHER }, recipient: { id: `28:${BOT}` }, replyToId: 'card-msg-1',
      value: { action: COMMAND_CARD_ACTION, op: 'run', command: '/model gemini-4-neon', sourceCommandId: initial.id },
    },
    conversationId: CONV, botId: `28:${BOT}`, ownerOid: OWNER, bundle, relay,
  });
  assert.equal(cardUpdates.length, 0);

  // 4. Valid owner quick-action click switches model and updates card in place (even when Teams includes channelData.replyChain on channel threads)
  await handleCommandCardClick({
    activity: {
      id: 'act-switch', type: 'message', channelId: 'msteams', serviceUrl: 'https://smba.trafficmanager.net/amer/',
      conversation: { id: CONV, tenantId: TENANT, conversationType: 'channel' },
      channelData: { tenant: { id: TENANT }, replyChain: { id: '111' } },
      from: { id: '29:owner', aadObjectId: OWNER }, recipient: { id: `28:${BOT}` }, replyToId: 'card-msg-1',
      value: { action: COMMAND_CARD_ACTION, op: 'run', command: '/model gemini-4-neon', sourceCommandId: initial.id },
    },
    conversationId: CONV, botId: `28:${BOT}`, ownerOid: OWNER, bundle, relay,
  });
  assert.equal(currentModel, 'gemini-4-neon');
  assert.equal(cardUpdates.length, 1);
  assert.match(JSON.stringify(cardUpdates[0].card), /✓ gemini-4-neon/);

  // 5. One-click Share on bare /model query posts once and updates private card; second click is idempotent
  const shareAction = initial.reply.card.body.flatMap(b => b.type === 'ActionSet' ? b.actions : [])
    .find(a => a.data?.op === 'share');
  assert.ok(shareAction);
  // Model mutation receipt (/model gemini-4-neon) must NOT expose a share button
  const mutationShareAction = cardUpdates[0].card.body.flatMap(b => b.type === 'ActionSet' ? b.actions : [])
    .find(a => a.data?.op === 'share');
  assert.equal(mutationShareAction, undefined);
  for (const clickId of ['act-share-1', 'act-share-2']) {
    await handleCommandCardClick({
      activity: {
        id: clickId, type: 'message', channelId: 'msteams', serviceUrl: 'https://smba.trafficmanager.net/amer/',
        conversation: { id: CONV, tenantId: TENANT, conversationType: 'channel' },
        from: { id: '29:owner', aadObjectId: OWNER }, recipient: { id: `28:${BOT}` }, replyToId: 'card-msg-1',
        value: shareAction.data,
      },
      conversationId: CONV, botId: `28:${BOT}`, ownerOid: OWNER, bundle, relay,
    });
  }
  assert.equal(sharedPosts.length, 1, 'Share must be idempotent');
  assert.match(JSON.stringify(cardUpdates.at(-1).card), /Shared to this conversation/);

  // 6. Cancel on confirmation card updates card in place
  const confirmCmd = await commands.handleWithRecord({
    botAppId: BOT, tenantId: TENANT, actorOid: OWNER, conversationId: CONV,
    activityId: randomUUID(), command: '/new-session', deadline: Date.now() + 60_000,
  });
  await handleCommandCardClick({
    activity: {
      id: randomUUID(), type: 'message', channelId: 'msteams', serviceUrl: 'https://smba.trafficmanager.net/amer/',
      conversation: { id: CONV, tenantId: TENANT, conversationType: 'channel' },
      from: { id: '29:owner', aadObjectId: OWNER }, recipient: { id: `28:${BOT}` }, replyToId: 'card-msg-2',
      value: { action: COMMAND_CARD_ACTION, op: 'cancel', sourceCommandId: confirmCmd.id },
    },
    conversationId: CONV, botId: `28:${BOT}`, ownerOid: OWNER, bundle, relay,
  });
  assert.match(JSON.stringify(cardUpdates.at(-1).card), /Cancelled\. No changes were made\./);

  assert.equal(parseCommandCardAction({ action: COMMAND_CARD_ACTION, op: 'unknown' }), null);
});

test('parseModelCommand accepts scope=global and rejects unknown scope values', () => {
  assert.equal(isModelCommandInput('scope=global'), true);
  assert.deepEqual(parseModelCommand('scope=global'), { scope: 'global' });
  assert.deepEqual(parseModelCommand('gemini-4-neon effort=high tier=long_context scope=global'), {
    modelId: 'gemini-4-neon', effort: 'high', tier: 'long_context', scope: 'global',
  });
  const bad = parseModelCommand('scope=channel');
  assert.ok('error' in bad && /Unsupported scope/.test(bad.error));
});

test('overlapping Teams and Console share requests dispatch exactly once while delivery is held open', async (t) => {
  const db = new Database(':memory:');
  migrate(db);
  t.after(() => db.close());
  const conversations = new ConversationsRepo(db);
  const users = new GlobalUsersRepo(db);
  conversations.upsertOnActivity({
    id: CONV, kind: 'channel', serviceUrl: 'https://smba.trafficmanager.net/amer/', tenantId: TENANT,
  });
  conversations.setEnabled(CONV, true);

  const commands = new TeamsCommands({
    db,
    config: () => ({ botAppId: BOT, aadTenantId: TENANT, ownerOid: OWNER }),
    conversations,
    users,
    supportsCommandCards: () => true,
    run: async () => ({ ok: true, markdown: true, text: '42' }),
  });

  const created = await commands.handleWithRecord({
    botAppId: BOT, tenantId: TENANT, actorOid: OWNER, conversationId: CONV,
    activityId: 'act-btw-1', command: '/btw what is 6*7?', deadline: Date.now() + 60_000,
  });
  assert.ok(created.id);

  let releaseSend;
  let sendCount = 0;
  const sendBarrier = new Promise(resolve => { releaseSend = resolve; });
  const cardUpdates = [];
  const bundle = {
    conversations,
    users,
    commands,
    orchestrator: {
      shareCommandResultToConversation: async () => {
        sendCount++;
        await sendBarrier;
        return { ok: true, messageId: `shared-msg-${sendCount}` };
      },
    },
  };
  const relay = {
    updateOwnerTargetedCard: async (req) => { cardUpdates.push(req); return { messageId: req.messageId }; },
    sendOwnerTargetedCard: async () => ({ messageId: 'fallback' }),
  };

  // Start overlapping Teams card click + second Teams click + Console shareOnce while send is still in flight
  const teamsClick1 = handleCommandCardClick({
    activity: {
      id: 'click-1', type: 'message', channelId: 'msteams', serviceUrl: 'https://smba.trafficmanager.net/amer/',
      conversation: { id: CONV, tenantId: TENANT, conversationType: 'channel' },
      from: { id: '29:owner', aadObjectId: OWNER }, recipient: { id: `28:${BOT}` }, replyToId: 'card-1',
      value: { action: COMMAND_CARD_ACTION, op: 'share', commandId: created.id, mode: 'qa' },
    },
    conversationId: CONV, botId: `28:${BOT}`, ownerOid: OWNER, bundle, relay,
  });
  const teamsClick2 = handleCommandCardClick({
    activity: {
      id: 'click-2', type: 'message', channelId: 'msteams', serviceUrl: 'https://smba.trafficmanager.net/amer/',
      conversation: { id: CONV, tenantId: TENANT, conversationType: 'channel' },
      from: { id: '29:owner', aadObjectId: OWNER }, recipient: { id: `28:${BOT}` }, replyToId: 'card-1',
      value: { action: COMMAND_CARD_ACTION, op: 'share', commandId: created.id, mode: 'qa' },
    },
    conversationId: CONV, botId: `28:${BOT}`, ownerOid: OWNER, bundle, relay,
  });
  const consoleShare = commands.shareOnce(created.id, fresh =>
    bundle.orchestrator.shareCommandResultToConversation(fresh.conversationId, fresh, 'qa'),
  );

  // Release the held delivery and await all three overlapping callers
  releaseSend();
  const [, , consoleResult] = await Promise.all([teamsClick1, teamsClick2, consoleShare]);
  assert.equal(sendCount, 1, 'Overlapping share requests must dispatch at most one public message');
  assert.equal(consoleResult.ok, true);
  assert.equal(consoleResult.alreadyShared, true);
  assert.equal(commands.getRecord(created.id)?.result?.shared?.messageId, 'shared-msg-1');
  assert.ok(cardUpdates.length >= 1);
  assert.match(JSON.stringify(cardUpdates.at(-1).card), /Shared to this conversation/);
});

test('quick-action click returning >23 KB delivers all private text chunks before follow-up actionCard', async (t) => {
  const db = new Database(':memory:');
  migrate(db);
  t.after(() => db.close());
  const conversations = new ConversationsRepo(db);
  const users = new GlobalUsersRepo(db);
  conversations.upsertOnActivity({
    id: CONV, kind: 'channel', serviceUrl: 'https://smba.trafficmanager.net/amer/', tenantId: TENANT,
  });
  conversations.setEnabled(CONV, true);

  const bigOutput = Array.from({ length: 400 }, (_, i) => `Line ${String(i + 1).padStart(3, '0')}: ${'x'.repeat(60)}`).join('\n');
  assert.ok(Buffer.byteLength(bigOutput, 'utf8') > 25_000);

  const commands = new TeamsCommands({
    db,
    config: () => ({ botAppId: BOT, aadTenantId: TENANT, ownerOid: OWNER }),
    conversations,
    users,
    supportsCommandCards: () => true,
    run: async (_convId, name) => {
      if (name === 'status') {
        return {
          ok: true,
          markdown: true,
          text: 'Idle',
          quickActions: [{ label: '/context', command: '/context', group: 'Inspect' }],
        };
      }
      if (name === 'context') {
        return {
          ok: true,
          preformatted: true,
          text: bigOutput,
          quickActions: [{ label: 'Compact (/compact)', command: '/compact', group: 'Actions' }],
        };
      }
      return { ok: true, text: 'ok' };
    },
  });

  const statusCmd = await commands.handleWithRecord({
    botAppId: BOT, tenantId: TENANT, actorOid: OWNER, conversationId: CONV,
    activityId: 'act-status-1', command: '/status', deadline: Date.now() + 60_000,
  });

  const delivered = [];
  const bundle = { conversations, users, commands, orchestrator: {} };
  const relay = {
    updateOwnerTargetedCard: async (req) => { delivered.push({ kind: 'update', card: req.card }); return { messageId: req.messageId }; },
    sendOwnerTargetedCard: async (req) => { delivered.push({ kind: 'send', card: req.card }); return { messageId: `msg-${delivered.length}` }; },
  };

  await handleCommandCardClick({
    activity: {
      id: 'act-click-big', type: 'message', channelId: 'msteams', serviceUrl: 'https://smba.trafficmanager.net/amer/',
      conversation: { id: CONV, tenantId: TENANT, conversationType: 'channel' },
      from: { id: '29:owner', aadObjectId: OWNER }, recipient: { id: `28:${BOT}` }, replyToId: 'card-status-1',
      value: { action: COMMAND_CARD_ACTION, op: 'run', command: '/context', sourceCommandId: statusCmd.id },
    },
    conversationId: CONV, botId: `28:${BOT}`, ownerOid: OWNER, bundle, relay,
  });

  // First card updates in place with chunk 1, remaining chunks + final actionCard follow via sendOwnerTargetedCard
  assert.ok(delivered.length >= 3, `expected >= 3 cards (chunks + actionCard), got ${delivered.length}`);
  assert.equal(delivered[0].kind, 'update');
  for (const item of delivered) {
    assert.ok(Buffer.byteLength(JSON.stringify(item.card), 'utf8') <= 24_000, 'Every private card must stay under 24 KB');
  }
  const chunkCards = delivered.slice(0, -1);
  const finalCard = delivered.at(-1).card;
  const combinedText = chunkCards.map(c => c.card.body[1].text.replace(/^`{3,}\n|\n`{3,}$/g, '')).join('');
  assert.equal(combinedText, bigOutput, 'All private text chunks must preserve the full >23 KB answer before actionCard');
  assert.ok(finalCard.body.some(b => b.type === 'ActionSet' && b.actions.some(a => a.data?.op === 'share')), 'Final card carries controls & Share');

  // If a text chunk fails to deliver, follow-up actionCard must NOT be sent
  const failedDelivered = [];
  const failingRelay = {
    updateOwnerTargetedCard: async (req) => { failedDelivered.push({ kind: 'update', card: req.card }); return { messageId: req.messageId }; },
    sendOwnerTargetedCard: async () => ({ error: { code: 'DELIVERY_UNCERTAIN' } }),
  };
  await handleCommandCardClick({
    activity: {
      id: 'act-click-big-fail', type: 'message', channelId: 'msteams', serviceUrl: 'https://smba.trafficmanager.net/amer/',
      conversation: { id: CONV, tenantId: TENANT, conversationType: 'channel' },
      from: { id: '29:owner', aadObjectId: OWNER }, recipient: { id: `28:${BOT}` }, replyToId: 'card-status-1',
      value: { action: COMMAND_CARD_ACTION, op: 'run', command: '/context', sourceCommandId: statusCmd.id },
    },
    conversationId: CONV, botId: `28:${BOT}`, ownerOid: OWNER, bundle, relay: failingRelay,
  });
  assert.equal(failedDelivered.length, 1, 'Must stop and not send actionCard when a text chunk fails');
});
