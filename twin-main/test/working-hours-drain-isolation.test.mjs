// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { openDb, migrate } from '../dist/db.js';
import { ConversationsRepo } from '../dist/repo/conversations.js';
import { EventsRepo } from '../dist/repo/events.js';
import { SessionsRepo } from '../dist/repo/sessions.js';
import { PendingEventsRepo } from '../dist/repo/pending-events.js';
import { BotMessagesRepo } from '../dist/repo/bot-messages.js';
import { GlobalUsersRepo } from '../dist/repo/global-users.js';
import { SchedulesRepo } from '../dist/schedule/repo.js';
import { WorkingHoursQueueRepo, buildWorkingHoursIdempotencyKey } from '../dist/repo/working-hours-queue.js';
import { WorkingHoursScanner } from '../dist/working-hours-scanner.js';
import { resolveWorkingHoursConfig } from '../dist/working-hours.js';
import { Orchestrator } from '../dist/agent/orchestrator.js';
import { ExternalToolPolicy } from '../dist/agent/external-tool-gate.js';

const TENANT_A = '11111111-1111-4111-8111-111111111111';
const OWNER_OID = '22222222-2222-4222-8222-222222222222';
const SELF_BOT_ID = '33333333-3333-4333-8333-333333333333';
const ALLOW_PERSON_OID = '44444444-4444-4444-8444-444444444444';
const OTHER_PERSON_OID = '55555555-5555-4555-8555-555555555555';
const OTHER_BOT_ID = '66666666-6666-4666-8666-666666666666';

// Monday 23:10 Asia/Shanghai (outside Mon–Fri 09:00–18:00)
const MON_2310_SH = Date.parse('2026-10-12T15:10:00.000Z');
// Tuesday 09:05 Asia/Shanghai (inside Mon–Fri 09:00–18:00)
const TUE_0905_SH = Date.parse('2026-10-13T01:05:00.000Z');

function sampleConfig(overrides = {}) {
  return {
    enabled: true,
    timeZone: 'Asia/Shanghai',
    days: [1, 2, 3, 4, 5],
    start: '09:00',
    end: '18:00',
    allowedPeople: [],
    allowedBots: [],
    ...overrides,
  };
}

function makeOrchestratorHarness(initialNowMs, extraOpts = {}) {
  const dir = mkdtempSync(join(tmpdir(), 'twin-wh-iso-'));
  const db = openDb(join(dir, 'twin.db'));
  migrate(db);
  let nowMs = initialNowMs;
  const conversations = new ConversationsRepo(db);
  const events = new EventsRepo(db);
  const sessions = new SessionsRepo(db);
  const pendingEvents = new PendingEventsRepo(db);
  const botMessages = new BotMessagesRepo(db);
  const users = new GlobalUsersRepo(db, () => 30);
  users.setAccessMode('open');
  const schedules = new SchedulesRepo(db);
  const workingHoursQueue = new WorkingHoursQueueRepo(db);
  const externalToolPolicy = extraOpts.externalToolPolicy === true
    ? new ExternalToolPolicy(join(dir, 'external-tool-policy.json'), () => false)
    : extraOpts.externalToolPolicy;

  const relayStub = {
    isConnected: () => true,
    send: async () => ({ ok: true, id: `sent-${Date.now()}` }),
    editMessage: async () => ({ ok: true }),
    deleteMessage: async () => ({ ok: true }),
    sendReaction: async () => ({ ok: true }),
    sendPeerMessage: async () => ({ ok: true }),
    updatePeerTask: async () => ({ ok: true }),
  };

  const pushedTurns = [];
  let lastWorkerOpts = null;

  const orchestrator = new Orchestrator({
    botAppId: SELF_BOT_ID,
    botDisplayName: 'Twin Test',
    ownerUpn: 'owner@example.com',
    ownerAadId: OWNER_OID,
    tenantId: TENANT_A,
    conversations,
    events,
    sessions,
    pendingEvents,
    botMessages,
    users,
    schedules,
    workingHoursQueue,
    ...(externalToolPolicy ? { externalToolPolicy } : {}),
    twinPeerNetworkEnabled: true,
    workingHours: extraOpts.workingHours ?? resolveWorkingHoursConfig(sampleConfig()),
    workingHoursNow: () => nowMs,
    relay: relayStub,
    output: relayStub,
    log: () => {},
    createWorker: (opts) => {
      lastWorkerOpts = opts;
      let activeActor;
      return {
        pushUserTurn: (text, meta, attachments, admission) => {
          pushedTurns.push({ conversationId: opts.conversationId, text, meta, attachments, admission });
          activeActor = meta ? {
            source: meta.source,
            aadId: meta.actorAadId,
            botId: meta.actorBotId,
            name: meta.actorName,
          } : undefined;
        },
        getActiveActor: () => activeActor,
        setModel: () => {},
        isBusy: () => false,
        shutdown: async () => {},
      };
    },
  });

  const scanner = new WorkingHoursScanner({
    queue: workingHoursQueue,
    getConfig: () => orchestrator.getWorkingHoursConfig(),
    isRelayConnected: () => true,
    processBatch: (batch) => orchestrator.processWorkingHoursBatch(batch),
    now: () => nowMs,
    concurrency: 1,
  });

  return {
    conversations,
    events,
    users,
    externalToolPolicy,
    workingHoursQueue,
    orchestrator,
    scanner,
    pushedTurns,
    getWorkerOpts: () => lastWorkerOpts,
    setNow: (ms) => { nowMs = ms; },
    cleanup: () => {
      scanner.stop();
      db.close();
      rmSync(dir, { recursive: true, force: true });
    },
  };
}

test('working-hours drain isolates different senders, tool policies, roleGuidance, and chronological interleaving', async () => {
  const ALICE_RESTRICTED_OID = '12121212-1212-4121-8121-121212121212';
  const BOB_PRIVILEGED_OID = '34343434-3434-4343-8343-343434343434';
  const THREAD_ID = '19:wh-iso-chan@thread.tacv2;messageid=1700000000001';

  const h = makeOrchestratorHarness(MON_2310_SH, {
    externalToolPolicy: true,
    workingHours: resolveWorkingHoursConfig(sampleConfig()),
  });
  try {
    h.conversations.upsertOnActivity({
      id: THREAD_ID,
      kind: 'channel',
      serviceUrl: 'https://smba.trafficmanager.net/amer/',
      tenantId: TENANT_A,
      displayNameHint: 'Shared Channel Thread',
    });

    h.externalToolPolicy.set('none', undefined, true);
    h.externalToolPolicy.setIdentity(ALICE_RESTRICTED_OID, { mode: 'none' });
    h.externalToolPolicy.setIdentity(BOB_PRIVILEGED_OID, { mode: 'all' });

    h.users.recordSeen(ALICE_RESTRICTED_OID, 'Alice Restricted');
    h.users.recordSeen(BOB_PRIVILEGED_OID, 'Bob Privileged');
    h.users.setRole(BOB_PRIVILEGED_OID, {
      name: 'Release Operator',
      instructions: 'Authorized to trigger repo actions.',
    });

    // Queue outside working hours in interleaved chronological order:
    // Alice (t+0) -> Bob (t+1m) -> Alice follow-up 1 (t+2m) -> Alice follow-up 2 (t+3m)
    const sendAs = async (actorAadId, actorName, text, activityId, offsetMs) => {
      h.setNow(MON_2310_SH + offsetMs);
      const admitted = await h.orchestrator.handle({
        conversationId: THREAD_ID,
        serviceUrl: 'https://smba.trafficmanager.net/amer/',
        tenantId: TENANT_A,
        kind: 'channel',
        text,
        provenanceSource: 'teams',
        eventSource: 'user',
        actorName,
        actorAadId,
        botMentioned: true,
        activityId,
      });
      assert.equal(admitted, false, 'message outside working hours must be held');
    };

    await sendAs(ALICE_RESTRICTED_OID, 'Alice Restricted', 'ALICE_TOOL_REQUEST: run powershell script', 'act-iso-a1', 0);
    await sendAs(BOB_PRIVILEGED_OID, 'Bob Privileged', 'Good morning', 'act-iso-b1', 60_000);
    await sendAs(ALICE_RESTRICTED_OID, 'Alice Restricted', 'Alice follow-up 1', 'act-iso-a2', 120_000);
    await sendAs(ALICE_RESTRICTED_OID, 'Alice Restricted', 'Alice follow-up 2', 'act-iso-a3', 180_000);

    assert.equal(h.workingHoursQueue.summary(MON_2310_SH + 200_000).queuedInbound, 4);
    assert.equal(h.pushedTurns.length, 0);

    h.setNow(TUE_0905_SH);
    await h.scanner.scan('window-open');
    assert.equal(h.workingHoursQueue.summary(TUE_0905_SH).queuedInbound, 0);
    assert.equal(h.workingHoursQueue.summary(TUE_0905_SH).needsOwner, 0);

    // Must drain as 3 distinct turns in strict chronological order:
    // [Alice 1], [Bob 1], [Alice 2 + Alice 3 coalesced]
    assert.equal(h.pushedTurns.length, 3, 'different senders must split while consecutive same-sender messages coalesce');
    const [turn1, turn2, turn3] = h.pushedTurns;
    const workerOpts = h.getWorkerOpts();

    // Turn 1: Alice restricted (no tools, no Bob roleGuidance, no Bob text, no Alice follow-ups)
    assert.equal(turn1.meta.source, 'teams');
    assert.equal(turn1.meta.actorAadId, ALICE_RESTRICTED_OID);
    assert.equal(turn1.admission.mode, 'sequential', 'drained turns must not steer into another sender turn');
    assert.equal(workerOpts.canExecuteTools(turn1.meta, 'powershell'), false);
    assert.ok(turn1.text.includes('ALICE_TOOL_REQUEST: run powershell script'));
    assert.equal(turn1.text.includes('Good morning'), false);
    assert.equal(turn1.text.includes('Release Operator'), false);
    assert.equal(turn1.text.includes('Alice follow-up 1'), false);

    // Turn 2: Bob privileged (tools allowed, Bob roleGuidance present, no Alice text)
    assert.equal(turn2.meta.source, 'teams');
    assert.equal(turn2.meta.actorAadId, BOB_PRIVILEGED_OID);
    assert.equal(turn2.admission.mode, 'sequential');
    assert.equal(workerOpts.canExecuteTools(turn2.meta, 'powershell'), true);
    assert.ok(turn2.text.includes('Good morning'));
    assert.ok(turn2.text.includes('Release Operator'));
    assert.ok(turn2.text.includes('Authorized to trigger repo actions.'));
    assert.equal(turn2.text.includes('ALICE_TOOL_REQUEST'), false);

    // Turn 3: Alice's two consecutive follow-ups coalesced chronologically, still restricted
    assert.equal(turn3.meta.source, 'teams');
    assert.equal(turn3.meta.actorAadId, ALICE_RESTRICTED_OID);
    assert.equal(turn3.admission.mode, 'sequential');
    assert.equal(workerOpts.canExecuteTools(turn3.meta, 'powershell'), false);
    assert.ok(turn3.text.indexOf('Alice follow-up 1') >= 0);
    assert.ok(turn3.text.indexOf('Alice follow-up 1') < turn3.text.indexOf('Alice follow-up 2'));
    assert.equal(turn3.text.includes('Release Operator'), false);
    assert.equal(turn3.text.includes('Good morning'), false);
  } finally {
    h.cleanup();
  }
});

test('working-hours drain isolates mixed teams/peer_message provenances, per-sender droppedCount, unknown senders, and direct mixed batches', async () => {
  const h = makeOrchestratorHarness(MON_2310_SH, {
    workingHours: resolveWorkingHoursConfig(sampleConfig()),
  });
  try {
    h.conversations.upsertOnActivity({
      id: 'conv-mixed-prov',
      kind: 'groupChat',
      serviceUrl: 'https://smba.trafficmanager.net/amer/',
      tenantId: TENANT_A,
      displayNameHint: 'Mixed Human + Peer Group',
    });

    // 1. Human -> Peer Bot (2 consecutive messages) -> Human
    h.setNow(MON_2310_SH);
    await h.orchestrator.handle({
      conversationId: 'conv-mixed-prov',
      serviceUrl: 'https://smba.trafficmanager.net/amer/',
      tenantId: TENANT_A,
      kind: 'groupChat',
      text: 'Human request 1',
      provenanceSource: 'teams',
      eventSource: 'user',
      actorName: 'Bob',
      actorAadId: OTHER_PERSON_OID,
      botMentioned: true,
      activityId: 'act-mix-h1',
    });

    h.setNow(MON_2310_SH + 60_000);
    await h.orchestrator.handlePeerMessage({
      messageId: 'pm-mix-1',
      contextId: 'ctx-mix-1',
      conversationId: 'conv-mixed-prov',
      senderBotId: OTHER_BOT_ID,
      targetBotId: SELF_BOT_ID,
      text: 'Peer bot message 1',
    });
    h.setNow(MON_2310_SH + 120_000);
    await h.orchestrator.handlePeerMessage({
      messageId: 'pm-mix-2',
      contextId: 'ctx-mix-2',
      conversationId: 'conv-mixed-prov',
      senderBotId: OTHER_BOT_ID,
      targetBotId: SELF_BOT_ID,
      text: 'Peer bot message 2',
    });

    h.setNow(MON_2310_SH + 180_000);
    await h.orchestrator.handle({
      conversationId: 'conv-mixed-prov',
      serviceUrl: 'https://smba.trafficmanager.net/amer/',
      tenantId: TENANT_A,
      kind: 'groupChat',
      text: 'Human request 2',
      provenanceSource: 'teams',
      eventSource: 'user',
      actorName: 'Bob',
      actorAadId: OTHER_PERSON_OID,
      botMentioned: true,
      activityId: 'act-mix-h2',
    });

    h.setNow(TUE_0905_SH);
    await h.scanner.scan('mixed-reopen');
    assert.equal(h.pushedTurns.length, 3, 'human -> peer_message(x2) -> human must drain as 3 chronological turns');

    const [t1, t2, t3] = h.pushedTurns;
    assert.equal(t1.meta.source, 'teams');
    assert.equal(t1.meta.actorAadId, OTHER_PERSON_OID);
    assert.equal(t1.meta.actorBotId, undefined);
    assert.ok(t1.text.includes('Human request 1'));
    assert.equal(t1.text.includes('Peer bot message'), false);

    assert.equal(t2.meta.source, 'bot');
    assert.equal(t2.meta.actorBotId, OTHER_BOT_ID);
    assert.equal(t2.meta.actorAadId, undefined);
    assert.ok(t2.text.indexOf('Peer bot message 1') >= 0);
    assert.ok(t2.text.indexOf('Peer bot message 1') < t2.text.indexOf('Peer bot message 2'));
    assert.equal(t2.text.includes('Human request'), false);

    assert.equal(t3.meta.source, 'teams');
    assert.equal(t3.meta.actorAadId, OTHER_PERSON_OID);
    assert.ok(t3.text.includes('Human request 2'));
    assert.equal(t3.text.includes('Peer bot message'), false);

    // 2. Per-sender droppedCount isolation + unknown:* non-coalescing at queue level
    const senderA = `human:${TENANT_A}:${ALLOW_PERSON_OID}`;
    const senderB = `human:${TENANT_A}:${OTHER_PERSON_OID}`;
    h.workingHoursQueue.enqueue({
      idempotencyKey: buildWorkingHoursIdempotencyKey({
        targetBotId: SELF_BOT_ID,
        sourceType: 'teams',
        conversationId: 'conv-drop-iso',
        senderKey: senderB,
        messageId: 'b-first',
      }),
      direction: 'inbound',
      sourceType: 'teams',
      conversationId: 'conv-drop-iso',
      senderKey: senderB,
      payload: { event: { text: 'B first' } },
      nowMs: MON_2310_SH,
    });
    for (let i = 1; i <= 22; i++) {
      h.workingHoursQueue.enqueue({
        idempotencyKey: buildWorkingHoursIdempotencyKey({
          targetBotId: SELF_BOT_ID,
          sourceType: 'teams',
          conversationId: 'conv-drop-iso',
          senderKey: senderA,
          messageId: `a-${i}`,
        }),
        direction: 'inbound',
        sourceType: 'teams',
        conversationId: 'conv-drop-iso',
        senderKey: senderA,
        payload: { event: { text: `A ${i}` } },
        nowMs: MON_2310_SH + i * 1000,
      });
    }
    const claimB = h.workingHoursQueue.claimNextWorkUnit({ nowMs: TUE_0905_SH });
    assert.equal(claimB?.rows.length, 1);
    assert.equal(claimB?.rows[0].senderKey, senderB);
    assert.equal(claimB?.droppedCount, 0, 'Bob must not absorb Alice per-sender overflow count');
    h.workingHoursQueue.markDone(claimB.rows.map(r => r.id), TUE_0905_SH);

    const claimA = h.workingHoursQueue.claimNextWorkUnit({ nowMs: TUE_0905_SH + 1000 });
    assert.equal(claimA?.rows.length, 20);
    assert.equal(claimA?.rows[0].senderKey, senderA);
    assert.equal(claimA?.droppedCount, 2, 'Alice must receive her own dropped count');
    h.workingHoursQueue.markDone(claimA.rows.map(r => r.id), TUE_0905_SH + 1000);

    // Unidentified (unknown:*) senders must never coalesce with each other
    for (let i = 1; i <= 2; i++) {
      h.workingHoursQueue.enqueue({
        idempotencyKey: buildWorkingHoursIdempotencyKey({
          targetBotId: SELF_BOT_ID,
          sourceType: 'teams',
          conversationId: 'conv-unknown-iso',
          senderKey: 'unknown:teams:conv-unknown-iso',
          messageId: `u-${i}`,
        }),
        direction: 'inbound',
        sourceType: 'teams',
        conversationId: 'conv-unknown-iso',
        senderKey: 'unknown:teams:conv-unknown-iso',
        payload: { event: { text: `Anon ${i}` } },
        nowMs: MON_2310_SH + i * 1000,
      });
    }
    const u1 = h.workingHoursQueue.claimNextWorkUnit({ nowMs: TUE_0905_SH + 2000 });
    assert.equal(u1?.rows.length, 1, 'unknown:* sender rows must be claimed individually');
    h.workingHoursQueue.markDone(u1.rows.map(r => r.id), TUE_0905_SH + 2000);
    const u2 = h.workingHoursQueue.claimNextWorkUnit({ nowMs: TUE_0905_SH + 3000 });
    assert.equal(u2?.rows.length, 1);
    h.workingHoursQueue.markDone(u2.rows.map(r => r.id), TUE_0905_SH + 3000);

    // 3. Defense-in-depth: direct processWorkingHoursBatch with a synthetic mixed batch still splits by sender
    const turnsBeforeDirect = h.pushedTurns.length;
    await h.orchestrator.processWorkingHoursBatch({
      conversationId: 'conv-mixed-prov',
      direction: 'inbound',
      droppedCount: 0,
      rows: [
        {
          id: 'whq_direct_1',
          idempotencyKey: 'k1',
          payloadHash: 'h1',
          direction: 'inbound',
          sourceType: 'teams',
          conversationId: 'conv-mixed-prov',
          senderKey: senderA,
          actorName: 'Alice Direct',
          status: 'claimed',
          payloadJson: JSON.stringify({
            event: {
              conversationId: 'conv-mixed-prov',
              serviceUrl: 'https://smba.trafficmanager.net/amer/',
              tenantId: TENANT_A,
              kind: 'groupChat',
              text: 'Direct Alice prompt',
              provenanceSource: 'teams',
              eventSource: 'user',
              actorName: 'Alice Direct',
              actorAadId: ALLOW_PERSON_OID,
              botMentioned: true,
              activityId: 'act-direct-a',
            },
          }),
          createdAt: MON_2310_SH,
          expiresAt: TUE_0905_SH + 86_400_000,
          claimedAt: TUE_0905_SH,
          completedAt: null,
          errorText: null,
        },
        {
          id: 'whq_direct_2',
          idempotencyKey: 'k2',
          payloadHash: 'h2',
          direction: 'inbound',
          sourceType: 'teams',
          conversationId: 'conv-mixed-prov',
          senderKey: senderB,
          actorName: 'Bob Direct',
          status: 'claimed',
          payloadJson: JSON.stringify({
            event: {
              conversationId: 'conv-mixed-prov',
              serviceUrl: 'https://smba.trafficmanager.net/amer/',
              tenantId: TENANT_A,
              kind: 'groupChat',
              text: 'Direct Bob prompt',
              provenanceSource: 'teams',
              eventSource: 'user',
              actorName: 'Bob Direct',
              actorAadId: OTHER_PERSON_OID,
              botMentioned: true,
              activityId: 'act-direct-b',
            },
          }),
          createdAt: MON_2310_SH + 60_000,
          expiresAt: TUE_0905_SH + 86_400_000,
          claimedAt: TUE_0905_SH,
          completedAt: null,
          errorText: null,
        },
      ],
    });
    assert.equal(h.pushedTurns.length, turnsBeforeDirect + 2, 'defense-in-depth batch partitioning must split mixed senders');
    assert.equal(h.pushedTurns.at(-2).meta.actorAadId, ALLOW_PERSON_OID);
    assert.ok(h.pushedTurns.at(-2).text.includes('Direct Alice prompt'));
    assert.equal(h.pushedTurns.at(-2).text.includes('Direct Bob prompt'), false);
    assert.equal(h.pushedTurns.at(-1).meta.actorAadId, OTHER_PERSON_OID);
    assert.ok(h.pushedTurns.at(-1).text.includes('Direct Bob prompt'));
    assert.equal(h.pushedTurns.at(-1).text.includes('Direct Alice prompt'), false);
  } finally {
    h.cleanup();
  }
});
