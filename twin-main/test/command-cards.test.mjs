// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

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
  buildCommandSuggestedActions,
  buildConfirmationQuickActions,
  buildModelQuickActions,
  buildSessionQuickActions,
  buildSettingGetQuickActions,
  buildStatusQuickActions,
  formatSharedCommandMessage,
  isCommandShareable,
  parseCommandCardAction,
  shouldRenderCommandCard,
} from '../dist/agent/command-cards.js';
import { isModelCommandInput, parseModelCommand, renderModelSummary } from '../dist/agent/model-command.js';

const BOT = '00000000-0000-4000-8000-000000000101';
const TENANT = '22222222-2222-4222-8222-222222222222';
const OWNER = '11111111-2222-4333-8444-555555555555';
const OTHER = 'aaaaaaaa-bbbb-4ccc-8ddd-eeeeeeeeeeee';
const CONV = '19:test@thread.tacv2;messageid=111';

test('isCommandShareable restricts one-click sharing strictly to btw, ask, and todos', () => {
  for (const name of ['btw', 'ask', 'todos']) {
    assert.equal(isCommandShareable(name, '', { ok: true }), true, name);
    assert.equal(isCommandShareable(name, '', { ok: false }), false, `${name} failed`);
    assert.equal(isCommandShareable(name, '', { ok: true, confirmationRequired: true }), false, `${name} unconfirmed`);
  }
  for (const excluded of [
    'model', 'session', 'context', 'usage', 'status', 'progress', 'skills', 'mcp', 'help',
    'env', 'login', 'setting', 'stop', 'restart', 'new-session', 'diagnose',
  ]) {
    assert.equal(isCommandShareable(excluded, '', { ok: true }), false, excluded);
  }
});

test('buildModelQuickActions returns <=3 Action.Compose pills and surfaces /model scope=global only when different from global default', () => {
  const models = ['auto', 'fusion', 'gpt-6.2-sol', 'gpt-6.1-sol', 'gemini-4-neon', 'grok-4.7'];

  // Different from global default -> `/model scope=global` comes first + 2 preferred models
  const diffActions = buildModelQuickActions({
    currentModelId: 'gpt-6.1-sol',
    models,
    supportedEfforts: ['medium', 'high'],
    supportedTiers: ['default', 'long_context'],
    effort: 'high',
    tier: 'default',
  }, { canApplyGlobal: true, isGlobalDefault: false });
  assert.deepEqual(diffActions.map(a => a.command), ['/model scope=global', '/model gemini-4-neon', '/model gpt-6.2-sol']);

  // Already matching global default -> NO scope=global pill, 3 preferred alternative models
  const sameActions = buildModelQuickActions({
    currentModelId: 'gemini-4-neon',
    models,
    supportedEfforts: ['high'],
    supportedTiers: ['default'],
    effort: 'high',
    tier: 'default',
  }, { canApplyGlobal: true, isGlobalDefault: true });
  assert.deepEqual(sameActions.map(a => a.command), ['/model gpt-6.2-sol', '/model gpt-6.1-sol', '/model auto']);

  // /model renders as plain text + Action.Compose suggestedActions (NO heavy Adaptive Card)
  assert.equal(shouldRenderCommandCard('model', { quickActions: diffActions, shareable: false }, true), false);
  const sa = buildCommandSuggestedActions({ botAppId: BOT, displayName: 'Twin Dev' }, diffActions, true);
  assert.ok(sa);
  assert.equal(sa.actions.length, 3);
  assert.equal(sa.actions[0].type, 'Action.Compose');
  assert.equal(sa.actions[0].title, '/model scope=global');
  assert.match(sa.actions[0].value.data.body.content, /<at id="\d+">Twin Dev<\/at> \/model scope=global/);
  assert.equal(sa.actions[0].value.data.mentions[0].mentioned.user.id, `28:${BOT}`);

  // Personal 1:1 chat omits the bot mention
  const saPersonal = buildCommandSuggestedActions({ botAppId: BOT, displayName: 'Twin Dev' }, diffActions, false);
  assert.equal(saPersonal.actions[0].value.data.body.content, '/model scope=global');
  assert.equal(saPersonal.actions[0].value.data.mentions, undefined);

  // renderModelSummary fences usage in backticks and advertises scope=global
  const summary = renderModelSummary({
    currentModelId: 'gemini-4-neon',
    models: ['gemini-4-neon', 'gpt-6.2-sol'],
    supportedEfforts: ['high'],
    supportedTiers: ['default'],
    capabilitiesKnown: true,
    effort: 'high',
    tier: 'default',
  });
  assert.match(summary, /`\/model <id> \[effort=\.\.\.\] \[tier=default\|long_context\] \[scope=global\]`/);
});

test('buildCommandCards falls back to compact actionCard when shareable body exceeds 23 KB', () => {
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

test('subtracted quick-action builders emit minimal Action.Compose commands', () => {
  assert.deepEqual(buildSessionQuickActions('info').map(a => a.command), ['/session plan', '/session files', '/session checkpoints']);
  assert.deepEqual(buildSessionQuickActions('plan').map(a => a.command), ['/session files', '/session checkpoints', '/session info']);

  assert.deepEqual(buildStatusQuickActions({ idle: false }).map(a => a.command), ['/stop', '/progress', '/status']);
  assert.deepEqual(buildStatusQuickActions({ idle: true }), []);

  assert.deepEqual(
    buildConfirmationQuickActions('/new-session confirm').map(a => a.command),
    ['/new-session confirm'],
  );

  const settingActions = buildSettingGetQuickActions('suggested-actions', 'off|at|ai', { effective: { mode: 'ai' } });
  assert.deepEqual(settingActions.map(a => a.command), ['/setting set suggested-actions off', '/setting set suggested-actions at']);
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

test('TeamsCommands returns Action.Compose pills for /model and minimal share card for /btw while handleCommandCardClick stays fail-closed', async (t) => {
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
    config: () => ({ botAppId: BOT, aadTenantId: TENANT, ownerOid: OWNER, displayName: 'Twin Dev' }),
    conversations,
    users,
    supportsCommandCards: () => true,
    supportsCommandSuggestedActions: () => true,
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
          }, { canApplyGlobal: true, isGlobalDefault: currentModel === 'gpt-6-sol' }),
        };
      }
      if (name === 'btw') {
        return { ok: true, markdown: true, text: '42' };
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

  // 1. /model returns plain text + Action.Compose suggestedActions (NO card, NO share)
  const modelRes = await commands.handleWithRecord({
    botAppId: BOT, tenantId: TENANT, actorOid: OWNER, conversationId: CONV,
    activityId: 'act-1', command: '/model', deadline: Date.now() + 60_000,
  });
  assert.equal(modelRes.reply.card, undefined);
  assert.equal(modelRes.reply.shareable, undefined);
  assert.deepEqual(
    modelRes.reply.suggestedActions.actions.map(a => a.title),
    ['/model gemini-4-neon', '/model claude-opus'],
  );

  // 2. /model gemini-4-neon surfaces `/model scope=global` first in Action.Compose pills
  const switchedRes = await commands.handleWithRecord({
    botAppId: BOT, tenantId: TENANT, actorOid: OWNER, conversationId: CONV,
    activityId: 'act-2', command: '/model gemini-4-neon', deadline: Date.now() + 60_000,
  });
  assert.equal(switchedRes.reply.card, undefined);
  assert.equal(switchedRes.reply.suggestedActions.actions[0].title, '/model scope=global');

  // 3. /btw in shared channel returns minimal share Adaptive Card; non-owner / forged actions rejected
  const btwRes = await commands.handleWithRecord({
    botAppId: BOT, tenantId: TENANT, actorOid: OWNER, conversationId: CONV,
    activityId: 'act-btw', command: '/btw what is 6*7?', deadline: Date.now() + 60_000,
  });
  assert.ok(btwRes.reply.card);
  assert.equal(btwRes.reply.suggestedActions, undefined);

  await handleCommandCardClick({
    activity: {
      id: 'act-forged', type: 'message', channelId: 'msteams', serviceUrl: 'https://smba.trafficmanager.net/amer/',
      conversation: { id: CONV, tenantId: TENANT, conversationType: 'channel' },
      from: { id: '29:owner', aadObjectId: OWNER }, recipient: { id: `28:${BOT}` }, replyToId: 'card-msg-1',
      value: { action: COMMAND_CARD_ACTION, op: 'run', command: '/restart-copilot confirm', sourceCommandId: btwRes.id },
    },
    conversationId: CONV, botId: `28:${BOT}`, ownerOid: OWNER, bundle, relay,
  });
  assert.equal(cardUpdates.length, 0);

  await handleCommandCardClick({
    activity: {
      id: 'act-other', type: 'message', channelId: 'msteams', serviceUrl: 'https://smba.trafficmanager.net/amer/',
      conversation: { id: CONV, tenantId: TENANT, conversationType: 'channel' },
      from: { id: '29:other', aadObjectId: OTHER }, recipient: { id: `28:${BOT}` }, replyToId: 'card-msg-1',
      value: { action: COMMAND_CARD_ACTION, op: 'share', commandId: btwRes.id, mode: 'qa' },
    },
    conversationId: CONV, botId: `28:${BOT}`, ownerOid: OWNER, bundle, relay,
  });
  assert.equal(sharedPosts.length, 0);

  // 4. Valid owner Share Q&A posts once and updates card in place; second click is idempotent
  const shareAction = btwRes.reply.card.body.flatMap(b => b.type === 'ActionSet' ? b.actions : [])
    .find(a => a.data?.op === 'share' && a.data?.mode === 'qa');
  assert.ok(shareAction);
  for (const clickId of ['act-share-1', 'act-share-2']) {
    await handleCommandCardClick({
      activity: {
        id: clickId, type: 'message', channelId: 'msteams', serviceUrl: 'https://smba.trafficmanager.net/amer/',
        conversation: { id: CONV, tenantId: TENANT, conversationType: 'channel' },
        channelData: { tenant: { id: TENANT }, replyChain: { id: '111' } },
        from: { id: '29:owner', aadObjectId: OWNER }, recipient: { id: `28:${BOT}` }, replyToId: 'card-msg-1',
        value: shareAction.data,
      },
      conversationId: CONV, botId: `28:${BOT}`, ownerOid: OWNER, bundle, relay,
    });
  }
  assert.equal(sharedPosts.length, 1, 'Share must be idempotent');
  assert.match(JSON.stringify(cardUpdates.at(-1).card), /Shared to this conversation/);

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
          quickActions: [{ label: '/todos', command: '/todos', group: 'Inspect' }],
        };
      }
      if (name === 'todos') {
        return {
          ok: true,
          preformatted: true,
          text: bigOutput,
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
      value: { action: COMMAND_CARD_ACTION, op: 'run', command: '/todos', sourceCommandId: statusCmd.id },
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
      value: { action: COMMAND_CARD_ACTION, op: 'run', command: '/todos', sourceCommandId: statusCmd.id },
    },
    conversationId: CONV, botId: `28:${BOT}`, ownerOid: OWNER, bundle, relay: failingRelay,
  });
  assert.equal(failedDelivered.length, 1, 'Must stop and not send actionCard when a text chunk fails');
});
