// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import http from 'node:http';
import { mkdtempSync, mkdirSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import Database from 'better-sqlite3';
import { migrate, SCHEMA_VERSION } from '../dist/db.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { EventsRepo } from '../dist/repo/events.js';
import { BotMessagesRepo } from '../dist/repo/bot-messages.js';
import { ReplyResultsRepo } from '../dist/repo/reply-results.js';
import { WorkingHoursQueueRepo } from '../dist/repo/working-hours-queue.js';
import {
  BotProgressionRepo,
  classifyInboundEventForXp,
  formatLevelIcons,
  highestMajorMilestone,
  isMajorMilestone,
  levelFromTotalXp,
  rankForLevel,
  utcDayKey,
  xpForNextLevel,
} from '../dist/repo/bot-progression.js';
import { startDaemonServer } from '../dist/daemon/server.js';
import { DaemonClient } from '../dist/daemon/client.js';
import { Orchestrator } from '../dist/agent/orchestrator.js';

function createDb(t) {
  const db = new Database(':memory:');
  migrate(db);
  t.after(() => db.close());
  return db;
}

test('level curve follows min((N+1)*10, 100) with O(1) unbounded high levels', () => {
  assert.equal(xpForNextLevel(0), 10);
  assert.equal(xpForNextLevel(3), 40);
  assert.equal(xpForNextLevel(9), 100);
  assert.equal(xpForNextLevel(10), 100);
  assert.equal(xpForNextLevel(500), 100);

  assert.deepEqual(levelFromTotalXp(0), { level: 0, xpInLevel: 0, xpForNextLevel: 10 });
  assert.deepEqual(levelFromTotalXp(9), { level: 0, xpInLevel: 9, xpForNextLevel: 10 });
  assert.deepEqual(levelFromTotalXp(10), { level: 1, xpInLevel: 0, xpForNextLevel: 20 });
  assert.deepEqual(levelFromTotalXp(99), { level: 3, xpInLevel: 39, xpForNextLevel: 40 });
  assert.deepEqual(levelFromTotalXp(100), { level: 4, xpInLevel: 0, xpForNextLevel: 50 });
  assert.deepEqual(levelFromTotalXp(550), { level: 10, xpInLevel: 0, xpForNextLevel: 100 });
  assert.deepEqual(levelFromTotalXp(1450), { level: 19, xpInLevel: 0, xpForNextLevel: 100 });
  // Very high unbounded XP resolves cleanly without slow loops
  assert.deepEqual(levelFromTotalXp(550 + 1_000_000 * 100 + 37), {
    level: 1_000_010,
    xpInLevel: 37,
    xpForNextLevel: 100,
  });
});

test('base-4 QQ-style icons collapse crowns above 3 to 👑×N', () => {
  assert.equal(formatLevelIcons(0), '');
  assert.equal(formatLevelIcons(1), '⭐');
  assert.equal(formatLevelIcons(3), '⭐⭐⭐');
  assert.equal(formatLevelIcons(4), '🌙');
  assert.equal(formatLevelIcons(16), '☀️');
  assert.equal(formatLevelIcons(19), '☀️⭐⭐⭐');
  assert.equal(formatLevelIcons(37), '☀️☀️🌙⭐');
  assert.equal(formatLevelIcons(64), '👑');
  assert.equal(formatLevelIcons(192), '👑👑👑');
  assert.equal(formatLevelIcons(256), '👑×4');
  assert.equal(formatLevelIcons(260), '👑×4 🌙');
});

test('8-tier competitive rank maps exact level boundaries', () => {
  const cases = [
    [0, 'Bronze'], [3, 'Bronze'],
    [4, 'Silver'], [7, 'Silver'],
    [8, 'Gold'], [15, 'Gold'],
    [16, 'Platinum'], [31, 'Platinum'],
    [32, 'Diamond'], [47, 'Diamond'],
    [48, 'Master'], [63, 'Master'],
    [64, 'Grandmaster'], [127, 'Grandmaster'],
    [128, 'Challenger'], [500, 'Challenger'],
  ];
  for (const [lvl, expected] of cases) {
    assert.equal(rankForLevel(lvl), expected, `level ${lvl}`);
  }
  assert.equal(isMajorMilestone(0), false);
  assert.equal(isMajorMilestone(1), true);
  assert.equal(isMajorMilestone(2), false);
  assert.equal(isMajorMilestone(4), true);
  assert.equal(isMajorMilestone(16), true);
  assert.equal(isMajorMilestone(64), true);
  assert.equal(highestMajorMilestone(0), 0);
  assert.equal(highestMajorMilestone(3), 1);
  assert.equal(highestMajorMilestone(19), 16);
  assert.equal(highestMajorMilestone(20), 20);
});

test('classifyInboundEventForXp accepts real Teams & Peer turns and rejects non-eligible sources', () => {
  const selfBot = 'aaaaaaaa-0000-4000-8000-000000000001';
  const peerBot = 'bbbbbbbb-0000-4000-8000-000000000002';
  const userAad = '11111111-0000-4000-8000-000000000001';
  const ts = Date.UTC(2026, 11, 25, 10, 0, 0);

  // Real Teams user turn (+1, cap 10)
  const teamsCand = classifyInboundEventForXp({
    id: 'evt-teams-1',
    conversationId: '19:chan@thread.tacv2;messageid=100',
    ts,
    source: 'user',
    actorKind: 'user',
    actorId: userAad.toUpperCase(),
    kind: 'message',
    rawJson: JSON.stringify({ provenance: { source: 'teams' } }),
  }, 'channel', selfBot);
  assert.deepEqual(teamsCand, {
    eventId: 'evt-teams-1',
    ts,
    space: 'channel',
    actorKey: `user:${userAad}`,
    baseXp: 1,
    actorCap: 10,
  });

  // Real Peer message turn (+2, cap 6)
  const peerCand = classifyInboundEventForXp({
    id: 'evt-peer-1',
    conversationId: '19:chan@thread.tacv2;messageid=100',
    ts,
    source: 'system',
    actorKind: 'bot',
    actorId: peerBot,
    kind: 'message',
    rawJson: JSON.stringify({
      provenance: { source: 'bot' },
      peer: { messageId: 'evt-peer-1', senderBotId: peerBot },
    }),
  }, 'channel', selfBot);
  assert.deepEqual(peerCand, {
    eventId: 'evt-peer-1',
    ts,
    space: 'peer',
    actorKey: `peer:${peerBot}`,
    baseXp: 2,
    actorCap: 6,
  });

  // Real Peer task turn (+2, cap 6)
  const peerTaskCand = classifyInboundEventForXp({
    id: 'evt-peertask-1',
    conversationId: '19:grp@thread.v2',
    ts,
    source: 'system',
    actorKind: 'bot',
    actorId: peerBot,
    kind: 'message',
    rawJson: JSON.stringify({
      provenance: { source: 'bot' },
      peerTask: { taskId: 'evt-peertask-1', senderBotId: peerBot },
    }),
  }, 'groupChat', selfBot);
  assert.equal(peerTaskCand?.baseXp, 2);
  assert.equal(peerTaskCand?.actorCap, 6);

  // Twin Fleet forward (provenanceSource: 'bot', NO peer / peerTask / actorBotOwnerOid) -> rejected
  assert.equal(classifyInboundEventForXp({
    id: 'evt-fleet-1',
    conversationId: '19:grp@thread.v2',
    ts,
    source: 'system',
    actorKind: 'bot',
    actorId: peerBot,
    kind: 'message',
    rawJson: JSON.stringify({
      provenance: { source: 'bot' },
      event: { provenanceSource: 'bot', actorBotId: peerBot },
    }),
  }, 'groupChat', selfBot), null);

  // Self-bot Peer -> rejected
  assert.equal(classifyInboundEventForXp({
    id: 'evt-self-1',
    conversationId: '19:chan@thread.tacv2;messageid=100',
    ts,
    source: 'system',
    actorKind: 'bot',
    actorId: selfBot,
    kind: 'message',
    rawJson: JSON.stringify({
      provenance: { source: 'bot' },
      peer: { senderBotId: selfBot },
    }),
  }, 'channel', selfBot), null);

  // Excluded sources & internal conversations
  for (const [label, evt, kind] of [
    ['web-ui', { id: 'e1', conversationId: 'a:1', ts, source: 'user', actorKind: 'user', actorId: userAad, kind: 'message', rawJson: JSON.stringify({ provenance: { source: 'web-ui' } }) }, 'personal'],
    ['schedule', { id: 'e2', conversationId: 'a:1', ts, source: 'schedule', actorKind: 'system', actorId: null, kind: 'message', rawJson: JSON.stringify({ provenance: { source: 'schedule' } }) }, 'personal'],
    ['personal-fork', { id: 'e3', conversationId: 'twin.personal-task.abc', ts, source: 'user', actorKind: 'user', actorId: userAad, kind: 'message', rawJson: JSON.stringify({ provenance: { source: 'teams' } }) }, 'personal'],
    ['test-chat', { id: 'e4', conversationId: 'test.tc_123', ts, source: 'user', actorKind: 'user', actorId: userAad, kind: 'message', rawJson: JSON.stringify({ provenance: { source: 'teams' } }) }, 'personal'],
    ['peerReceipt', { id: 'e5', conversationId: '19:c@thread.tacv2;messageid=1', ts, source: 'system', actorKind: 'bot', actorId: peerBot, kind: 'peerReceipt', rawJson: JSON.stringify({ provenance: { source: 'bot' }, peer: { senderBotId: peerBot } }) }, 'channel'],
  ]) {
    assert.equal(classifyInboundEventForXp(evt, kind, selfBot), null, `should reject ${label}`);
  }
});

test('daily UTC caps enforce 10/human (cross-space), 6/peer, 25/bot, partial clamp, and idempotency', (t) => {
  const db = createDb(t);
  assert.ok(SCHEMA_VERSION >= 120);
  let now = Date.UTC(2026, 11, 25, 12, 0, 0);
  const repo = new BotProgressionRepo(db, () => now);
  const day1 = Date.UTC(2026, 11, 25, 1, 0, 0);

  // User 1 sends 12 turns across personal, groupChat, and channel -> capped at 10 XP
  let u1Sum = 0;
  for (let i = 0; i < 12; i++) {
    const space = i % 3 === 0 ? 'personal' : i % 3 === 1 ? 'groupChat' : 'channel';
    const res = repo.recordTurn({
      eventId: `u1-${i}`,
      ts: day1 + i * 1000,
      space,
      actorKey: 'user:u1',
      baseXp: 1,
      actorCap: 10,
    });
    u1Sum += res.awardedXp;
  }
  assert.equal(u1Sum, 10);

  // Duplicate eventId is strictly idempotent
  const dup = repo.recordTurn({
    eventId: 'u1-0',
    ts: day1,
    space: 'personal',
    actorKey: 'user:u1',
    baseXp: 1,
    actorCap: 10,
  });
  assert.equal(dup.awardedXp, 0);

  // Peer 1 sends 4 turns (+2 each) -> capped at 6 XP
  let p1Sum = 0;
  for (let i = 0; i < 4; i++) {
    p1Sum += repo.recordTurn({
      eventId: `p1-${i}`,
      ts: day1 + 20_000 + i * 1000,
      space: 'peer',
      actorKey: 'peer:b1',
      baseXp: 2,
      actorCap: 6,
    }).awardedXp;
  }
  assert.equal(p1Sum, 6);

  // Total so far = 16 XP. Add 8 XP from User 2 -> total 24 XP.
  for (let i = 0; i < 8; i++) {
    assert.equal(repo.recordTurn({
      eventId: `u2-${i}`,
      ts: day1 + 40_000 + i * 1000,
      space: 'channel',
      actorKey: 'user:u2',
      baseXp: 1,
      actorCap: 10,
    }).awardedXp, 1);
  }

  // Now 24/25 XP used on day 1. Peer 2 (+2 base) is clamped to remaining 1 XP!
  const clamped = repo.recordTurn({
    eventId: 'p2-0',
    ts: day1 + 60_000,
    space: 'peer',
    actorKey: 'peer:b2',
    baseXp: 2,
    actorCap: 6,
  });
  assert.equal(clamped.awardedXp, 1);
  assert.equal(clamped.snapshot.todayXp, 25);
  assert.equal(clamped.snapshot.totalXp, 25);
  assert.equal(clamped.snapshot.level, 1);
  assert.equal(clamped.snapshot.xpInLevel, 15);
  assert.equal(clamped.snapshot.xpForNextLevel, 20);
  assert.equal(clamped.snapshot.icons, '⭐');
  assert.equal(clamped.snapshot.rank, 'Bronze');

  // Next turn on same UTC day earns 0 XP
  assert.equal(repo.recordTurn({
    eventId: 'u3-0',
    ts: day1 + 70_000,
    space: 'personal',
    actorKey: 'user:u3',
    baseXp: 1,
    actorCap: 10,
  }).awardedXp, 0);

  // Next UTC day resets all caps
  const day2 = Date.UTC(2026, 11, 26, 0, 1, 0);
  assert.equal(utcDayKey(day2), '2026-12-26');
  now = day2;
  const nextDay = repo.recordTurn({
    eventId: 'u1-day2',
    ts: day2,
    space: 'personal',
    actorKey: 'user:u1',
    baseXp: 1,
    actorCap: 10,
  });
  assert.equal(nextDay.awardedXp, 1);
  assert.equal(nextDay.snapshot.todayXp, 1);
  assert.equal(nextDay.snapshot.totalXp, 26);
});

test('silent historical backfill requires correlated successful delivery receipts and sets watermark', (t) => {
  const db = createDb(t);
  const conversations = new ConversationsRepo(db);
  const events = new EventsRepo(db);
  const botMessages = new BotMessagesRepo(db);
  const replyResults = new ReplyResultsRepo(db);

  const c1 = 'a:owner-1on1';
  const c2 = '19:chan@thread.tacv2;messageid=1';
  conversations.upsertOnActivity({ id: c1, kind: 'personal', serviceUrl: 'https://example.invalid' });
  conversations.upsertOnActivity({ id: c2, kind: 'channel', serviceUrl: 'https://example.invalid' });

  const baseTs = Date.UTC(2026, 11, 20, 9, 0, 0);
  let msgSeq = 1;
  const recordDeliveredPost = (eventId, convId, ts, text, raw = {}, ref = null) => {
    events.append({
      id: eventId, conversationId: convId, ts,
      source: 'bot', actorKind: 'bot', actorName: 'Twin', kind: 'botPosted',
      text, raw,
    });
    botMessages.record({
      messageId: `teams-msg-${msgSeq++}`,
      conversationId: convId,
      replyEventId: eventId,
      text,
      sentAt: ts,
      ref,
    });
  };

  // 1. Valid Teams turn with 3 delivered botPosted chunks -> must count ONCE (+1 XP)
  events.append({
    id: 'h-valid-1', conversationId: c1, ts: baseTs + 1000,
    source: 'user', actorKind: 'user', actorId: 'user-a', kind: 'message',
    deliveryStatus: 'answered', raw: { provenance: { source: 'teams' } },
  });
  for (let i = 0; i < 3; i++) {
    recordDeliveredPost(`h-bot-post-${i}`, c1, baseTs + 1500 + i * 100, `chunk ${i}`, { originEventId: 'h-valid-1' });
  }

  // 2. <silent/> turn: deliveryStatus='answered' + silent marker -> 0 XP
  events.append({
    id: 'h-silent-1', conversationId: c1, ts: baseTs + 5000,
    source: 'user', actorKind: 'user', actorId: 'user-a', kind: 'message',
    deliveryStatus: 'answered', raw: { provenance: { source: 'teams' } },
  });
  events.append({
    id: 'h-silent-marker', conversationId: c1, ts: baseTs + 5100,
    source: 'bot', actorKind: 'bot', actorName: 'Twin', kind: 'message',
    text: '[silent: agent chose not to respond]', raw: { op: 'silent' },
  });

  // 3. Failed turn -> 0 XP
  events.append({
    id: 'h-failed-1', conversationId: c1, ts: baseTs + 6000,
    source: 'user', actorKind: 'user', actorId: 'user-a', kind: 'message',
    deliveryStatus: 'failed', raw: { provenance: { source: 'teams' } },
  });

  // 4. Steering burst: 2 user messages followed by 1 reply_results + 1 delivered botPosted -> 1 turn (+1 XP)
  events.append({
    id: 'h-steer-1', conversationId: c1, ts: baseTs + 10_000,
    source: 'user', actorKind: 'user', actorId: 'user-a', kind: 'message',
    deliveryStatus: 'answered', raw: { provenance: { source: 'teams' } },
  });
  replyResults.recordResult(c1, 'h-steer-1', ['Merged answer']);
  events.append({
    id: 'h-steer-2', conversationId: c1, ts: baseTs + 11_000,
    source: 'user', actorKind: 'user', actorId: 'user-a', kind: 'message',
    deliveryStatus: 'answered', raw: { provenance: { source: 'teams' } },
  });
  recordDeliveredPost('h-steer-post', c1, baseTs + 12_000, 'Merged answer', { originEventId: 'h-steer-1' });

  // 5. Real Peer turn in channel (+2 XP)
  events.append({
    id: 'h-peer-1', conversationId: c2, ts: baseTs + 20_000,
    source: 'system', actorKind: 'bot', actorId: 'peer-bot-1', kind: 'message',
    deliveryStatus: 'answered', raw: { provenance: { source: 'bot' }, peer: { senderBotId: 'peer-bot-1' } },
  });
  recordDeliveredPost('h-peer-post', c2, baseTs + 21_000, 'Peer reply');

  // 6. Fleet message (no raw.peer) + delivered botPosted -> 0 XP
  events.append({
    id: 'h-fleet-1', conversationId: c2, ts: baseTs + 30_000,
    source: 'system', actorKind: 'bot', actorId: 'fleet-bot-1', kind: 'message',
    deliveryStatus: 'answered', raw: { provenance: { source: 'bot' } },
  });
  recordDeliveredPost('h-fleet-post', c2, baseTs + 31_000, 'Fleet reply');

  // 7. Add 9 more valid user-b turns on a later day to reach Lv.1 (total 13 XP)
  const day2Ts = Date.UTC(2026, 11, 21, 9, 0, 0);
  for (let i = 0; i < 9; i++) {
    events.append({
      id: `h-d2-${i}`, conversationId: c2, ts: day2Ts + i * 2000,
      source: 'user', actorKind: 'user', actorId: 'user-b', kind: 'message',
      deliveryStatus: 'answered', raw: { provenance: { source: 'teams' } },
    });
    recordDeliveredPost(`h-d2-post-${i}`, c2, day2Ts + i * 2000 + 500, 'ok');
  }

  const repo = new BotProgressionRepo(db, () => Date.UTC(2026, 11, 25, 12, 0, 0));
  const bf = repo.backfillFromEvents('self-bot-id');
  assert.equal(bf.ran, true);
  assert.equal(bf.processedTurns, 12); // 1 + 1 (steer) + 1 (peer) + 9 = 12
  assert.equal(bf.awardedXp, 13);      // 1 + 1 + 2 + 9 = 13 XP -> Lv.1
  assert.equal(bf.snapshot.level, 1);
  assert.equal(bf.snapshot.icons, '⭐');
  assert.equal(bf.snapshot.rank, 'Bronze');
  assert.equal(repo.getState().backfillVersion, 1);
  assert.equal(repo.getState().lastCelebratedLevel, 1); // silent watermark prevents retroactive cards

  // Second run is a no-op
  const bf2 = repo.backfillFromEvents('self-bot-id');
  assert.equal(bf2.ran, false);
  assert.equal(bf2.awardedXp, 0);
  assert.equal(bf2.snapshot.totalXp, 13);
});

test('backfill rejects failed-only sends (with/without reply_results), unacked posts, and silent+unrelated posts; awards mixed chunks once', (t) => {
  const db = createDb(t);
  const conversations = new ConversationsRepo(db);
  const events = new EventsRepo(db);
  const botMessages = new BotMessagesRepo(db);
  const replyResults = new ReplyResultsRepo(db);

  const convId = '19:delivery-audit@thread.tacv2;messageid=42';
  conversations.upsertOnActivity({ id: convId, kind: 'channel', serviceUrl: 'https://example.invalid' });
  const ts = Date.UTC(2026, 11, 22, 8, 0, 0);

  // Case A: Failed-only send WITHOUT reply_results -> 0 XP
  events.append({
    id: 'fail-only-no-rr', conversationId: convId, ts: ts + 1000,
    source: 'user', actorKind: 'user', actorId: 'user-a', kind: 'message',
    deliveryStatus: 'answered', raw: { provenance: { source: 'teams' } },
  });
  events.append({
    id: 'fail-post-1', conversationId: convId, ts: ts + 1100,
    source: 'bot', actorKind: 'bot', actorName: 'Twin', kind: 'botPosted',
    text: 'failed reply', raw: { op: 'send' },
  });
  events.append({
    id: 'fail-err-1', conversationId: convId, ts: ts + 1200,
    source: 'system', actorKind: 'system', actorName: 'relay', kind: 'botPostFailed',
    replyToEventId: 'fail-post-1',
    text: 'Teams send failed', raw: { replyEventId: 'fail-post-1', error: { code: 'SEND_FAILED' } },
  });

  // Case B: Failed-only send WITH reply_results -> STILL 0 XP (reply_results is not delivery proof)
  events.append({
    id: 'fail-only-with-rr', conversationId: convId, ts: ts + 2000,
    source: 'user', actorKind: 'user', actorId: 'user-a', kind: 'message',
    deliveryStatus: 'answered', raw: { provenance: { source: 'teams' } },
  });
  replyResults.recordResult(convId, 'fail-only-with-rr', ['generated before send']);
  events.append({
    id: 'fail-post-2', conversationId: convId, ts: ts + 2100,
    source: 'bot', actorKind: 'bot', actorName: 'Twin', kind: 'botPosted',
    text: 'generated before send', raw: { op: 'send', originEventId: 'fail-only-with-rr' },
  });
  events.append({
    id: 'fail-err-2', conversationId: convId, ts: ts + 2200,
    source: 'system', actorKind: 'system', actorName: 'relay', kind: 'botPostFailed',
    replyToEventId: 'fail-post-2',
    text: 'Teams send failed', raw: { replyEventId: 'fail-post-2', error: { code: 'SEND_FAILED' } },
  });

  // Case C: Missing acknowledgment (botPosted without bot_messages row or botPostFailed) -> 0 XP
  events.append({
    id: 'unacked-turn', conversationId: convId, ts: ts + 3000,
    source: 'user', actorKind: 'user', actorId: 'user-a', kind: 'message',
    deliveryStatus: 'answered', raw: { provenance: { source: 'teams' } },
  });
  events.append({
    id: 'unacked-post', conversationId: convId, ts: ts + 3100,
    source: 'bot', actorKind: 'bot', actorName: 'Twin', kind: 'botPosted',
    text: 'never acked', raw: { op: 'send' },
  });

  // Case D: Silent input followed by unrelated confirmed posts -> 0 XP
  events.append({
    id: 'silent-before-unrelated', conversationId: convId, ts: ts + 4000,
    source: 'user', actorKind: 'user', actorId: 'user-a', kind: 'message',
    deliveryStatus: 'answered', raw: { provenance: { source: 'teams' } },
  });
  events.append({
    id: 'silent-op-row', conversationId: convId, ts: ts + 4100,
    source: 'bot', actorKind: 'bot', actorName: 'Twin', kind: 'message',
    text: '[silent: agent chose not to respond]', raw: { op: 'silent' },
  });
  events.append({
    id: 'unrelated-post-1', conversationId: convId, ts: ts + 4200,
    source: 'bot', actorKind: 'bot', actorName: 'Twin', kind: 'botPosted',
    text: 'Proactive message', raw: { op: 'send' },
  });
  botMessages.record({
    messageId: 'teams-unrelated-1', conversationId: convId, replyEventId: 'unrelated-post-1',
    text: 'Proactive message', sentAt: ts + 4200,
  });

  // Case D2: Silent input (without silent marker) followed by scheduled/operator unrelated post -> 0 XP
  events.append({
    id: 'silent-before-operator', conversationId: convId, ts: ts + 5000,
    source: 'user', actorKind: 'user', actorId: 'user-a', kind: 'message',
    deliveryStatus: 'answered', raw: { provenance: { source: 'teams' } },
  });
  events.append({
    id: 'operator-post', conversationId: convId, ts: ts + 5100,
    source: 'bot', actorKind: 'bot', actorName: 'Twin', kind: 'botPosted',
    text: 'Manual operator post', raw: { operatorMessage: { text: 'Manual operator post' } },
  });
  botMessages.record({
    messageId: 'teams-operator-1', conversationId: convId, replyEventId: 'operator-post',
    text: 'Manual operator post', sentAt: ts + 5100,
  });

  // Case E: Mixed failed + successful chunks in one turn -> exactly +1 XP once
  events.append({
    id: 'mixed-turn', conversationId: convId, ts: ts + 6000,
    source: 'user', actorKind: 'user', actorId: 'user-b', kind: 'message',
    deliveryStatus: 'answered', raw: { provenance: { source: 'teams' } },
  });
  events.append({
    id: 'mixed-chunk-fail', conversationId: convId, ts: ts + 6100,
    source: 'bot', actorKind: 'bot', actorName: 'Twin', kind: 'botPosted',
    text: 'chunk 1 failed', raw: { op: 'send' },
  });
  events.append({
    id: 'mixed-chunk-fail-err', conversationId: convId, ts: ts + 6150,
    source: 'system', actorKind: 'system', actorName: 'relay', kind: 'botPostFailed',
    replyToEventId: 'mixed-chunk-fail',
    text: 'Teams send failed', raw: { replyEventId: 'mixed-chunk-fail', error: { code: 'SEND_FAILED' } },
  });
  events.append({
    id: 'mixed-chunk-ok-1', conversationId: convId, ts: ts + 6200,
    source: 'bot', actorKind: 'bot', actorName: 'Twin', kind: 'botPosted',
    text: 'chunk 2 ok', raw: { op: 'send' },
  });
  botMessages.record({
    messageId: 'teams-mixed-ok-1', conversationId: convId, replyEventId: 'mixed-chunk-ok-1',
    text: 'chunk 2 ok', sentAt: ts + 6200,
  });
  events.append({
    id: 'mixed-chunk-ok-2', conversationId: convId, ts: ts + 6300,
    source: 'bot', actorKind: 'bot', actorName: 'Twin', kind: 'botPosted',
    text: 'chunk 3 ok', raw: { op: 'send' },
  });
  botMessages.record({
    messageId: 'teams-mixed-ok-2', conversationId: convId, replyEventId: 'mixed-chunk-ok-2',
    text: 'chunk 3 ok', sentAt: ts + 6300,
  });

  const repo = new BotProgressionRepo(db, () => Date.UTC(2026, 11, 25, 12, 0, 0));
  const bf = repo.backfillFromEvents('self-bot');
  assert.equal(bf.ran, true);
  assert.equal(bf.processedTurns, 1);
  assert.equal(bf.awardedXp, 1);
  assert.equal(bf.snapshot.totalXp, 1);
  assert.equal(bf.snapshot.level, 0);
  assert.equal(repo.getState().lastCelebratedLevel, 0);
});

test('backfill groups interleaved legacy Steering turn (no originEventId) as 1 XP and two separate turns as 2 XP', (t) => {
  const db = createDb(t);
  const conversations = new ConversationsRepo(db);
  const events = new EventsRepo(db);
  const botMessages = new BotMessagesRepo(db);

  const steerConv = '19:legacy-steer@thread.tacv2;messageid=101';
  const separateConv = '19:legacy-separate@thread.tacv2;messageid=202';
  conversations.upsertOnActivity({ id: steerConv, kind: 'channel', serviceUrl: 'https://example.invalid' });
  conversations.upsertOnActivity({ id: separateConv, kind: 'channel', serviceUrl: 'https://example.invalid' });

  const baseTs = Date.UTC(2026, 11, 23, 10, 0, 0);

  // Scenario 1 (interleaved legacy Steering, pre-upgrade format with no originEventId):
  // opener A (t+1s) -> delivered progress P1 (t+2s) -> same-user steer S (t+3s) -> delivered final P2 (t+4s)
  // single reply_results row for A recorded at t+5s -> must award EXACTLY 1 XP (event A only).
  events.append({
    id: 'steer-opener-A', conversationId: steerConv, ts: baseTs + 1000,
    source: 'user', actorKind: 'user', actorId: 'user-s', kind: 'message',
    deliveryStatus: 'answered', raw: { provenance: { source: 'teams' } },
  });
  events.append({
    id: 'steer-progress-P1', conversationId: steerConv, ts: baseTs + 2000,
    source: 'bot', actorKind: 'bot', actorName: 'Twin', kind: 'botPosted',
    text: 'Working on it…', raw: { op: 'send' },
  });
  botMessages.record({
    messageId: 'teams-steer-p1', conversationId: steerConv, replyEventId: 'steer-progress-P1',
    text: 'Working on it…', sentAt: baseTs + 2000,
  });
  events.append({
    id: 'steer-mid-S', conversationId: steerConv, ts: baseTs + 3000,
    source: 'user', actorKind: 'user', actorId: 'user-s', kind: 'message',
    deliveryStatus: 'answered', raw: { provenance: { source: 'teams' } },
  });
  events.append({
    id: 'steer-final-P2', conversationId: steerConv, ts: baseTs + 4000,
    source: 'bot', actorKind: 'bot', actorName: 'Twin', kind: 'botPosted',
    text: 'Final answer incorporating steer', raw: { op: 'send' },
  });
  botMessages.record({
    messageId: 'teams-steer-p2', conversationId: steerConv, replyEventId: 'steer-final-P2',
    text: 'Final answer incorporating steer', sentAt: baseTs + 4000,
  });
  const rrSteer = new ReplyResultsRepo(db, () => baseTs + 5000);
  rrSteer.recordResult(steerConv, 'steer-opener-A', ['Working on it…', 'Final answer incorporating steer']);

  // Scenario 2 (two genuinely separate successful legacy turns, no originEventId):
  // Turn 1: B1 (t+10s) -> delivered R1 (t+11s) -> reply_results(B1, t+12s)
  // Turn 2: B2 (t+20s) -> delivered R2 (t+21s) -> reply_results(B2, t+22s)
  // Must award EXACTLY 2 XP (events B1 and B2).
  events.append({
    id: 'sep-turn-1', conversationId: separateConv, ts: baseTs + 10_000,
    source: 'user', actorKind: 'user', actorId: 'user-t', kind: 'message',
    deliveryStatus: 'answered', raw: { provenance: { source: 'teams' } },
  });
  events.append({
    id: 'sep-reply-1', conversationId: separateConv, ts: baseTs + 11_000,
    source: 'bot', actorKind: 'bot', actorName: 'Twin', kind: 'botPosted',
    text: 'First answer', raw: { op: 'send' },
  });
  botMessages.record({
    messageId: 'teams-sep-r1', conversationId: separateConv, replyEventId: 'sep-reply-1',
    text: 'First answer', sentAt: baseTs + 11_000,
  });
  new ReplyResultsRepo(db, () => baseTs + 12_000).recordResult(separateConv, 'sep-turn-1', ['First answer']);

  events.append({
    id: 'sep-turn-2', conversationId: separateConv, ts: baseTs + 20_000,
    source: 'user', actorKind: 'user', actorId: 'user-t', kind: 'message',
    deliveryStatus: 'answered', raw: { provenance: { source: 'teams' } },
  });
  events.append({
    id: 'sep-reply-2', conversationId: separateConv, ts: baseTs + 21_000,
    source: 'bot', actorKind: 'bot', actorName: 'Twin', kind: 'botPosted',
    text: 'Second answer', raw: { op: 'send' },
  });
  botMessages.record({
    messageId: 'teams-sep-r2', conversationId: separateConv, replyEventId: 'sep-reply-2',
    text: 'Second answer', sentAt: baseTs + 21_000,
  });
  new ReplyResultsRepo(db, () => baseTs + 22_000).recordResult(separateConv, 'sep-turn-2', ['Second answer']);

  const repo = new BotProgressionRepo(db, () => Date.UTC(2026, 11, 25, 12, 0, 0));
  const bf = repo.backfillFromEvents('self-bot');
  assert.equal(bf.ran, true);
  assert.equal(bf.processedTurns, 3); // 1 (interleaved steering) + 2 (two separate turns)
  assert.equal(bf.awardedXp, 3);
  const xpRows = db.prepare('SELECT event_id AS eventId, xp FROM bot_xp_events ORDER BY ts ASC').all();
  assert.deepEqual(xpRows, [
    { eventId: 'steer-opener-A', xp: 1 },
    { eventId: 'sep-turn-1', xp: 1 },
    { eventId: 'sep-turn-2', xp: 1 },
  ]);
});

test('backfill preserves queued FIFO arrivals (A arrives -> B queues -> A replies -> B replies = 2 XP; B undelivered = 1 XP on A)', (t) => {
  const db = createDb(t);
  const conversations = new ConversationsRepo(db);
  const events = new EventsRepo(db);
  const botMessages = new BotMessagesRepo(db);

  const bothDeliveredConv = '19:fifo-both@thread.tacv2;messageid=301';
  const bUndeliveredConv = '19:fifo-only-a@thread.tacv2;messageid=302';
  conversations.upsertOnActivity({ id: bothDeliveredConv, kind: 'channel', serviceUrl: 'https://example.invalid' });
  conversations.upsertOnActivity({ id: bUndeliveredConv, kind: 'channel', serviceUrl: 'https://example.invalid' });

  const baseTs = Date.UTC(2026, 11, 24, 9, 0, 0);

  // Variant 1: A arrives at +10, B queues at +20 (different actor!), P for A at +30,
  // A result at +35, Q for B at +40, B result at +50 (no originEventId on either post).
  // Must award 2 XP attributed to BOTH A (user-alpha) and B (user-beta).
  events.append({
    id: 'fifo-A', conversationId: bothDeliveredConv, ts: baseTs + 10,
    source: 'user', actorKind: 'user', actorId: 'user-alpha', kind: 'message',
    deliveryStatus: 'answered', raw: { provenance: { source: 'teams' } },
  });
  events.append({
    id: 'fifo-B', conversationId: bothDeliveredConv, ts: baseTs + 20,
    source: 'user', actorKind: 'user', actorId: 'user-beta', kind: 'message',
    deliveryStatus: 'answered', raw: { provenance: { source: 'teams' } },
  });
  events.append({
    id: 'fifo-P', conversationId: bothDeliveredConv, ts: baseTs + 30,
    source: 'bot', actorKind: 'bot', actorName: 'Twin', kind: 'botPosted',
    text: 'Reply for A', raw: { op: 'send' },
  });
  botMessages.record({
    messageId: 'teams-fifo-P', conversationId: bothDeliveredConv, replyEventId: 'fifo-P',
    text: 'Reply for A', sentAt: baseTs + 30,
  });
  new ReplyResultsRepo(db, () => baseTs + 35).recordResult(bothDeliveredConv, 'fifo-A', ['Reply for A']);
  events.append({
    id: 'fifo-Q', conversationId: bothDeliveredConv, ts: baseTs + 40,
    source: 'bot', actorKind: 'bot', actorName: 'Twin', kind: 'botPosted',
    text: 'Reply for B', raw: { op: 'send' },
  });
  botMessages.record({
    messageId: 'teams-fifo-Q', conversationId: bothDeliveredConv, replyEventId: 'fifo-Q',
    text: 'Reply for B', sentAt: baseTs + 40,
  });
  new ReplyResultsRepo(db, () => baseTs + 50).recordResult(bothDeliveredConv, 'fifo-B', ['Reply for B']);

  // Variant 2: A arrives at +110, B queues at +120, P for A delivers at +130, A result at +135,
  // B has a failed/undelivered reply at +140 and result at +150 -> ONLY A earns 1 XP.
  events.append({
    id: 'fifo2-A', conversationId: bUndeliveredConv, ts: baseTs + 110,
    source: 'user', actorKind: 'user', actorId: 'user-alpha', kind: 'message',
    deliveryStatus: 'answered', raw: { provenance: { source: 'teams' } },
  });
  events.append({
    id: 'fifo2-B', conversationId: bUndeliveredConv, ts: baseTs + 120,
    source: 'user', actorKind: 'user', actorId: 'user-beta', kind: 'message',
    deliveryStatus: 'answered', raw: { provenance: { source: 'teams' } },
  });
  events.append({
    id: 'fifo2-P', conversationId: bUndeliveredConv, ts: baseTs + 130,
    source: 'bot', actorKind: 'bot', actorName: 'Twin', kind: 'botPosted',
    text: 'Reply for A2', raw: { op: 'send' },
  });
  botMessages.record({
    messageId: 'teams-fifo2-P', conversationId: bUndeliveredConv, replyEventId: 'fifo2-P',
    text: 'Reply for A2', sentAt: baseTs + 130,
  });
  new ReplyResultsRepo(db, () => baseTs + 135).recordResult(bUndeliveredConv, 'fifo2-A', ['Reply for A2']);
  events.append({
    id: 'fifo2-Q-failed', conversationId: bUndeliveredConv, ts: baseTs + 140,
    source: 'bot', actorKind: 'bot', actorName: 'Twin', kind: 'botPosted',
    text: 'Failed reply for B2', raw: { op: 'send' },
  });
  events.append({
    id: 'fifo2-Q-err', conversationId: bUndeliveredConv, ts: baseTs + 142,
    source: 'system', actorKind: 'system', actorName: 'relay', kind: 'botPostFailed',
    replyToEventId: 'fifo2-Q-failed',
    text: 'Teams send failed', raw: { replyEventId: 'fifo2-Q-failed', error: { code: 'SEND_FAILED' } },
  });
  new ReplyResultsRepo(db, () => baseTs + 150).recordResult(bUndeliveredConv, 'fifo2-B', ['Failed reply for B2']);

  const repo = new BotProgressionRepo(db, () => Date.UTC(2026, 11, 25, 12, 0, 0));
  const bf = repo.backfillFromEvents('self-bot');
  assert.equal(bf.ran, true);
  assert.equal(bf.processedTurns, 3);
  assert.equal(bf.awardedXp, 3);
  const xpRows = db
    .prepare('SELECT event_id AS eventId, actor_key AS actorKey, xp FROM bot_xp_events ORDER BY ts ASC')
    .all();
  assert.deepEqual(xpRows, [
    { eventId: 'fifo-A', actorKey: 'user:user-alpha', xp: 1 },
    { eventId: 'fifo-B', actorKey: 'user:user-beta', xp: 1 },
    { eventId: 'fifo2-A', actorKey: 'user:user-alpha', xp: 1 },
  ]);
});

test('daemon forwards validated progression snapshot from bot /api/healthz', async (t) => {
  const root = mkdtempSync(join(tmpdir(), 'twin-prog-daemon-'));
  t.after(() => rmSync(root, { recursive: true, force: true }));

  const botAppId = 'cccccccc-0000-4000-8000-000000000003';
  const ownerOid = '11111111-2222-4333-8444-555555555555';
  const botDir = join(root, botAppId);
  mkdirSync(botDir, { recursive: true });
  writeFileSync(join(botDir, 'config.json'), JSON.stringify({
    botAppId,
    displayName: 'ProgBot',
    ownerOid,
    ownerUpn: 'owner@example.com',
  }));

  const progression = {
    totalXp: 1450,
    level: 19,
    icons: '☀️⭐⭐⭐',
    rank: 'Platinum',
    xpInLevel: 0,
    xpForNextLevel: 100,
    todayXp: 12,
    dailyCap: 25,
    updatedAt: 1798180000000,
  };

  const healthServer = http.createServer((req, res) => {
    if (req.url === '/api/healthz') {
      res.writeHead(200, { 'content-type': 'application/json' });
      res.end(JSON.stringify({
        ok: true,
        botAppId,
        ready: true,
        busy: false,
        activeThreadCount: 0,
        activeThreads: [],
        progression,
        updateIdle: true,
        idleMs: 1000,
        relayConnected: true,
        version: '0.9.66',
        pid: process.pid,
      }));
      return;
    }
    res.writeHead(404);
    res.end();
  });
  await new Promise((resolve) => healthServer.listen(0, '127.0.0.1', resolve));
  t.after(() => new Promise((resolve) => healthServer.close(resolve)));
  const port = healthServer.address().port;

  const daemon = await startDaemonServer({
    dataRoot: root,
    disableDevtunnel: true,
    disableAutoUpdater: true,
    autoExitOnEmpty: false,
    extensions: {},
  });
  t.after(() => daemon.stop());

  const client = new DaemonClient(root);
  await client.registerBot({
    botAppId,
    displayName: 'ProgBot',
    ownerOid,
    ownerUpn: 'owner@example.com',
    dataDir: botDir,
    pid: process.pid,
    port,
    version: '0.9.66',
  });

  const list = await client.listBots();
  const bot = list.bots.find((b) => b.botAppId === botAppId);
  assert.ok(bot);
  assert.deepEqual(bot.progression, progression);
});

test('Orchestrator settles steering burst once and emits compact botState(progression)', (t) => {
  const db = createDb(t);
  const conversations = new ConversationsRepo(db);
  const events = new EventsRepo(db);
  const now = Date.UTC(2026, 11, 25, 14, 0, 0);
  const progression = new BotProgressionRepo(db, () => now);
  const convId = '19:chan@thread.tacv2;messageid=999';
  conversations.upsertOnActivity({ id: convId, kind: 'channel', serviceUrl: 'https://example.invalid' });
  const conv = conversations.get(convId);

  events.append({
    id: 'steer-a', conversationId: convId, ts: now - 2000,
    source: 'user', actorKind: 'user', actorId: 'user-1', kind: 'message',
    deliveryStatus: 'answered', raw: { provenance: { source: 'teams' } },
  });
  events.append({
    id: 'steer-b', conversationId: convId, ts: now - 1000,
    source: 'user', actorKind: 'user', actorId: 'user-1', kind: 'message',
    deliveryStatus: 'answered', raw: { provenance: { source: 'teams' } },
  });

  const emitted = [];
  const fakeOrchestrator = {
    closed: false,
    opts: {
      botAppId: 'self-bot',
      events,
      progression,
      relay: {
        setBotState(topic, data) {
          emitted.push({ topic, data });
        },
      },
    },
    publishRelayProgression() {
      return Orchestrator.prototype.publishRelayProgression.call(this);
    },
  };

  // Steering burst with 2 consumed event IDs settles at most once (+1 XP) and broadcasts progression.
  Orchestrator.prototype.settleTurnProgression.call(fakeOrchestrator, conv, ['steer-a', 'steer-b']);
  assert.equal(emitted.length, 1);
  assert.equal(emitted[0].topic, 'progression');
  assert.equal(emitted[0].data.totalXp, 1);
  assert.equal(emitted[0].data.level, 0);
  assert.equal(emitted[0].data.rank, 'Bronze');
  assert.equal(emitted[0].data.todayXp, 1);
  assert.equal(emitted[0].data.dailyCap, 25);
  // Privacy contract: snapshot contains only aggregate progression fields.
  assert.deepEqual(
    Object.keys(emitted[0].data).sort(),
    ['dailyCap', 'icons', 'level', 'rank', 'todayXp', 'totalXp', 'updatedAt', 'xpForNextLevel', 'xpInLevel'],
  );
});

test('Peer task progression settles 0 while deferred, +2 once on later retry acceptance, and 0 on replay', async (t) => {
  const db = createDb(t);
  const conversations = new ConversationsRepo(db);
  const events = new EventsRepo(db);
  const now = Date.UTC(2026, 11, 25, 15, 0, 0);
  const progression = new BotProgressionRepo(db, () => now);
  const convId = '19:peer-group@thread.v2';
  conversations.upsertOnActivity({ id: convId, kind: 'groupChat', serviceUrl: 'https://example.invalid' });

  const peerBotId = 'dddddddd-0000-4000-8000-000000000004';
  const taskId = 'ptask-retry-1';
  events.append({
    id: taskId,
    conversationId: convId,
    ts: now,
    source: 'system',
    actorKind: 'bot',
    actorId: peerBotId,
    kind: 'message',
    deliveryStatus: 'delivered',
    raw: {
      provenance: { source: 'bot' },
      peerTask: { taskId, senderBotId: peerBotId },
    },
  });

  const emitted = [];
  let shouldAccept = false;
  let updateCalls = 0;
  const fakeOrchestrator = {
    closed: false,
    opts: {
      botAppId: 'self-bot',
      conversations,
      events,
      progression,
      relay: {
        setBotState(topic, data) {
          emitted.push({ topic, data });
        },
      },
    },
    peerRelay: {
      async updatePeerTask() {
        updateCalls++;
        return shouldAccept ? { ok: true } : { ok: false, error: { code: 'TRANSIENT', message: 'retry later' } };
      },
    },
    peerTaskTurns: new Map(),
    peerTaskTurnKeyByTaskId: new Map(),
    activePeerTaskIds: new Set(),
    pendingPeerTaskUpdates: new Map(),
    publishRelayProgression() {
      return Orchestrator.prototype.publishRelayProgression.call(this);
    },
    settlePeerTaskProgression(input) {
      return Orchestrator.prototype.settlePeerTaskProgression.call(this, input);
    },
  };

  const peerTask = {
    taskId,
    messageId: 'msg-1',
    conversationId: convId,
    senderBotId: peerBotId,
    targetBotId: 'self-bot',
    text: 'do work',
  };
  fakeOrchestrator.peerTaskTurns.set(taskId, peerTask);
  fakeOrchestrator.peerTaskTurnKeyByTaskId.set(taskId, taskId);
  fakeOrchestrator.activePeerTaskIds.add(taskId);
  fakeOrchestrator.pendingPeerTaskUpdates.set(taskId, {
    state: 'completed',
    text: 'Completed artifact',
    turnKey: taskId,
    conversationId: convId,
    senderBotId: peerBotId,
    ts: now,
  });

  // 1. All 3 initial updatePeerTask attempts fail -> deferred, 0 XP awarded.
  const firstAccepted = await Orchestrator.prototype.flushPeerTaskTerminalUpdate.call(fakeOrchestrator, taskId);
  assert.equal(firstAccepted, false);
  assert.equal(updateCalls, 3);
  assert.equal(progression.snapshot().totalXp, 0);
  assert.equal(emitted.length, 0);
  assert.equal(fakeOrchestrator.pendingPeerTaskUpdates.has(taskId), true);

  // 2. Later retry succeeds -> +2 XP awarded once & progression broadcast.
  shouldAccept = true;
  const accepted = await Orchestrator.prototype.flushPeerTaskTerminalUpdate.call(fakeOrchestrator, taskId);
  assert.equal(accepted, true);
  assert.equal(progression.snapshot().totalXp, 2);
  assert.equal(emitted.length, 1);
  assert.equal(emitted[0].topic, 'progression');
  assert.equal(emitted[0].data.totalXp, 2);

  // 3. Replays (flush again or duplicate callback) award 0 additional XP.
  assert.equal(await Orchestrator.prototype.flushPeerTaskTerminalUpdate.call(fakeOrchestrator, taskId), true);
  Orchestrator.prototype.settlePeerTaskProgression.call(fakeOrchestrator, {
    taskId,
    turnKey: taskId,
    conversationId: convId,
    senderBotId: peerBotId,
    ts: now,
  });
  assert.equal(progression.snapshot().totalXp, 2);
  assert.equal(emitted.length, 1);
});

test('Peer task held by working hours awards 0 while held, +2 once on confirmed release, and 0 on replay', async (t) => {
  const db = createDb(t);
  const conversations = new ConversationsRepo(db);
  const events = new EventsRepo(db);
  const workingHoursQueue = new WorkingHoursQueueRepo(db);
  const now = Date.UTC(2026, 11, 25, 16, 0, 0);
  const progression = new BotProgressionRepo(db, () => now);
  const convId = '19:peer-wh@thread.v2';
  conversations.upsertOnActivity({ id: convId, kind: 'groupChat', serviceUrl: 'https://example.invalid' });

  const peerBotId = 'eeeeeeee-0000-4000-8000-000000000005';
  const taskId = 'ptask-wh-1';
  const turnKey = 'wh-drain-evt-1';
  events.append({
    id: turnKey,
    conversationId: convId,
    ts: now,
    source: 'system',
    actorKind: 'bot',
    actorId: peerBotId,
    kind: 'message',
    deliveryStatus: 'answered',
    raw: {
      provenance: { source: 'bot' },
      peerTask: { taskId, senderBotId: peerBotId },
    },
  });

  const emitted = [];
  const fakeOrchestrator = {
    closed: false,
    opts: {
      botAppId: 'self-bot',
      conversations,
      events,
      progression,
      workingHoursQueue,
      relay: {
        setBotState(topic, data) {
          emitted.push({ topic, data });
        },
      },
    },
    peerRelay: {
      async updatePeerTask() { return { ok: true }; },
    },
    publishRelayProgression() {
      return Orchestrator.prototype.publishRelayProgression.call(this);
    },
    settlePeerTaskProgression(input) {
      return Orchestrator.prototype.settlePeerTaskProgression.call(this, input);
    },
  };

  // 1. Held by working hours -> 0 XP while queued, payload preserves turnKey & senderBotId.
  workingHoursQueue.enqueue({
    idempotencyKey: `peer-wh:${taskId}`,
    direction: 'outbound',
    sourceType: 'peer_task_result',
    conversationId: convId,
    senderKey: `bot:${peerBotId}`,
    actorName: 'PeerBot',
    payload: {
      taskId,
      turnKey,
      senderBotId: peerBotId,
      state: 'completed',
      text: 'Completed during off-hours',
    },
    nowMs: now,
  });
  assert.equal(progression.snapshot().totalXp, 0);
  const queued = db
    .prepare('SELECT payload_json AS payloadJson, created_at AS createdAt FROM working_hours_queue WHERE conversation_id = ?')
    .all(convId);
  assert.equal(queued.length, 1);
  const payload = JSON.parse(queued[0].payloadJson);
  assert.equal(payload.turnKey, turnKey);
  assert.equal(payload.senderBotId, peerBotId);
  assert.equal(payload.state, 'completed');

  // 2. Confirmed working-hours release settles +2 XP once under stable turnKey.
  Orchestrator.prototype.settlePeerTaskProgression.call(fakeOrchestrator, {
    taskId: payload.taskId,
    turnKey: payload.turnKey,
    conversationId: convId,
    senderBotId: payload.senderBotId,
    ts: queued[0].createdAt,
  });
  assert.equal(progression.snapshot().totalXp, 2);
  assert.equal(emitted.length, 1);

  // 3. Replay after release awards 0 additional XP.
  Orchestrator.prototype.settlePeerTaskProgression.call(fakeOrchestrator, {
    taskId: payload.taskId,
    turnKey: payload.turnKey,
    conversationId: convId,
    senderBotId: payload.senderBotId,
    ts: queued[0].createdAt,
  });
  assert.equal(progression.snapshot().totalXp, 2);
  assert.equal(emitted.length, 1);
});
