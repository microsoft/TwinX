// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import test from 'node:test';
import { currentConversationContext } from '../dist/conversation-context.js';
import { HostMetricsSampler } from '../dist/daemon/host-metrics.js';
import { buildRelayActivityPayload, Orchestrator, RELAY_ACTIVITY_MAX_BYTES } from '../dist/agent/orchestrator.js';
import { NativePermissionManager } from '../dist/agent/native-permissions.js';
import { teamsMessageUrl } from '../dist/teams-links.js';
import { RelayClient as SharedRelayClient } from '../dist/relay/client.js';

test('teamsMessageUrl builds latest channel reply link and falls back cleanly when messageId is absent', () => {
  const conv = {
    id: '19:chan123@thread.tacv2;messageid=1700000000000',
    kind: 'channel',
    displayName: 'Test thread',
    teamsTeamId: 'team-1',
    teamsChannelId: '19:chan123@thread.tacv2',
    teamsRootMessageId: '1700000000000',
    teamsChatId: null,
  };
  const ctx = currentConversationContext(conv, { botAppId: 'bot-1' });
  const latest = teamsMessageUrl(ctx, '1700000099999');
  assert.ok(latest?.includes('/1700000099999'));
  assert.ok(latest?.includes('parentMessageId=1700000000000'));
  assert.equal(teamsMessageUrl(ctx, null), null);
  assert.ok(ctx.teamsThreadUrl?.includes('/1700000000000'));
});

test('SharedRelayClient.setBotState deduplicates identical payloads, rejects reserved topic, and emits over connected socket', () => {
  const emitted = [];
  const client = new SharedRelayClient({
    relayUrl: 'wss://relay.example',
    botAppId: '11111111-1111-4111-8111-111111111111',
    pkce: { ensureToken: async () => ({ accessToken: 'tok' }) },
  });
  client.socket = {
    connected: true,
    emit(event, payload) { emitted.push({ event, payload }); },
  };

  // Reserved 'presence' and invalid topics are ignored.
  client.setBotState('presence', { online: true });
  client.setBotState('../bad', { ok: true });
  assert.equal(emitted.length, 0);

  // First emission sends; identical payload is deduplicated.
  client.setBotState('activity', { activeTurns: 1, activeThreads: [] });
  client.setBotState('activity', { activeTurns: 1, activeThreads: [] });
  assert.equal(emitted.length, 1);
  assert.equal(emitted[0].event, 'botState');
  assert.deepEqual(emitted[0].payload, {
    type: 'botState',
    topic: 'activity',
    data: { activeTurns: 1, activeThreads: [] },
  });

  // Clearing with null sends once, then deduplicates.
  client.setBotState('activity', null);
  client.setBotState('activity', null);
  assert.equal(emitted.length, 2);
  assert.deepEqual(emitted[1].payload, { type: 'botState', topic: 'activity', data: null });
});

test('HostMetricsSampler reports valid memory/cores and computes bounded CPU% after tick delta', async () => {
  const sampler = new HostMetricsSampler();
  const cold = sampler.sample();
  assert.ok(cold.memTotalBytes > 0);
  assert.ok(cold.memUsedBytes >= 0 && cold.memUsedBytes <= cold.memTotalBytes);
  assert.ok(cold.memUsedPercent >= 0 && cold.memUsedPercent <= 100);
  assert.ok(cold.cpuCores >= 1);

  await new Promise((r) => setTimeout(r, 250));
  const warm = sampler.sample();
  assert.ok(warm.cpuPercent === null || (warm.cpuPercent >= 0 && warm.cpuPercent <= 100));
  assert.ok(warm.processRssBytes === null || warm.processRssBytes > 0);
  assert.ok(warm.diskTotalBytes !== null && warm.diskTotalBytes > 0);
  assert.ok(warm.diskUsedPercent !== null && warm.diskUsedPercent >= 0 && warm.diskUsedPercent <= 100);
  sampler.stop();
});

test('buildRelayActivityPayload preserves exact activeTurns, fits multibyte Chinese previews to UTF-8 budget, and resets to idle', () => {
  const mkThread = (i) => ({
    conversationId: `19:channel-${i}-abcdef0123456789@thread.tacv2;messageid=179793800000${i}`,
    title: `中文频道标题测试-${i}-${'测试'.repeat(20)}`,
    kind: 'channel',
    inFlight: true,
    pendingDepth: i % 3,
    detail: 'Active turn',
    consolePath: `#/conversations/19%3Achannel-${i}`,
    teamsThreadUrl: `https://teams.microsoft.com/l/message/19%3Achannel-${i}/179793800000${i}?parentMessageId=1797930000000`,
    currentTurnMessage: '中文多字节消息预览内容测试'.repeat(16),
    actorName: 'Alice Example',
    source: 'teams',
    startedAt: 1_797_938_000_000 + i,
  });

  // 8 multibyte Chinese rows under tight 8 KiB budget: never exceeds 8192 bytes, keeps activeTurns === 8.
  const eight = Array.from({ length: 8 }, (_, i) => mkThread(i));
  const tight = buildRelayActivityPayload(eight, 8 * 1024);
  const pending = buildRelayActivityPayload(eight, 8 * 1024, 2);
  assert.equal(pending.pendingPermissionCount, 2);
  assert.ok(Buffer.byteLength(JSON.stringify(pending), 'utf8') <= 8 * 1024);
  assert.equal(tight.activeTurns, 8);
  assert.ok(Buffer.byteLength(JSON.stringify(tight), 'utf8') <= 8 * 1024);
  assert.ok(tight.activeThreads.length >= 1);

  // Under default 100 KiB budget, all 8 multibyte Chinese rows fit cleanly.
  const normal = buildRelayActivityPayload(eight);
  assert.equal(normal.activeTurns, 8);
  assert.equal(normal.activeThreads.length, 8);
  assert.ok(Buffer.byteLength(JSON.stringify(normal), 'utf8') <= RELAY_ACTIVITY_MAX_BYTES);

  // >50 threads keeps exact count (60) without undercounting, caps preview list, and fits 100 KiB.
  const sixty = Array.from({ length: 60 }, (_, i) => mkThread(i));
  const large = buildRelayActivityPayload(sixty);
  assert.equal(large.activeTurns, 60);
  assert.ok(large.activeThreads.length <= 50 && large.activeThreads.length > 0);
  assert.ok(Buffer.byteLength(JSON.stringify(large), 'utf8') <= RELAY_ACTIVITY_MAX_BYTES);

  // Return to idle
  assert.deepEqual(buildRelayActivityPayload([]), { activeTurns: 0, activeThreads: [] });
});

test('Orchestrator.publishRelayActivity publishes explicit idle payload when online and null only on shutdown', () => {
  const calls = [];
  let active = [];
  const fakeOrchestrator = {
    nativePermissions: { pendingCount: () => 0 },
    closed: false,
    relayActivityTimer: null,
    opts: {
      relay: {
        setBotState(topic, data) {
          calls.push({ topic, data });
        },
      },
    },
    activeThreadsSnapshot() {
      return active;
    },
  };

  // Boot / online idle -> explicit idle payload (NOT null), so Relay snapshots retain activity.
  Orchestrator.prototype.publishRelayActivity.call(fakeOrchestrator, true);
  assert.deepEqual(calls.at(-1), {
    topic: 'activity',
    data: { activeTurns: 0, activeThreads: [] },
  });

  // Pending permission count surfaces in activity payload while pending and omits when 0.
  fakeOrchestrator.nativePermissions.pendingCount = () => 2;
  Orchestrator.prototype.publishRelayActivity.call(fakeOrchestrator, true);
  assert.deepEqual(calls.at(-1).data, { activeTurns: 0, activeThreads: [], pendingPermissionCount: 2 });
  fakeOrchestrator.nativePermissions.pendingCount = () => 0;

  // Active turn -> non-empty payload.
  active = [{
    conversationId: 'conv-1',
    title: 'Thread 1',
    kind: 'personal',
    inFlight: true,
    pendingDepth: 0,
    detail: 'Active turn',
    consolePath: '#/conversations/conv-1',
    teamsThreadUrl: null,
    currentTurnMessage: 'hello',
    actorName: 'Owner',
    source: 'teams',
    startedAt: 1_700_000_000_000,
  }];
  Orchestrator.prototype.publishRelayActivity.call(fakeOrchestrator, true);
  assert.equal(calls.at(-1).topic, 'activity');
  assert.equal(calls.at(-1).data.activeTurns, 1);
  assert.equal(calls.at(-1).data.activeThreads.length, 1);

  // Return to idle -> explicit idle payload again (NOT null).
  active = [];
  Orchestrator.prototype.publishRelayActivity.call(fakeOrchestrator, true);
  assert.deepEqual(calls.at(-1), {
    topic: 'activity',
    data: { activeTurns: 0, activeThreads: [] },
  });

  // Shutdown -> explicit null clear (rate-limit exempt on Relay).
  fakeOrchestrator.closed = true;
  Orchestrator.prototype.publishRelayActivity.call(fakeOrchestrator, true);
  assert.deepEqual(calls.at(-1), {
    topic: 'activity',
    data: null,
  });
});

test('SharedRelayClient caches explicit idle activity before connect, deduplicates, and replays on reconnect', () => {
  const emitted = [];
  const client = new SharedRelayClient({
    relayUrl: 'wss://relay.example',
    botAppId: '11111111-1111-4111-8111-111111111111',
    pkce: { ensureToken: async () => ({ accessToken: 'tok' }) },
  });

  // Seeded before connect (mirroring connectIfReady): stored in botStates without emitting yet.
  client.setBotState('activity', { activeTurns: 0, activeThreads: [] });
  client.setBotState('activity', { activeTurns: 0, activeThreads: [] });
  assert.equal(emitted.length, 0);
  assert.deepEqual(client.botStates.get('activity')?.data, { activeTurns: 0, activeThreads: [] });

  // Simulate socket connect replay loop and verify steady-state idle remains deduplicated.
  client.socket = {
    connected: true,
    emit(event, payload) { emitted.push({ event, payload }); },
  };
  for (const [topic, entry] of client.botStates.entries()) {
    client.emitBotState(topic, entry.data);
  }
  assert.equal(emitted.length, 1);
  assert.deepEqual(emitted[0].payload, {
    type: 'botState',
    topic: 'activity',
    data: { activeTurns: 0, activeThreads: [] },
  });

  // Calling setBotState again with the same idle payload (e.g. from onConnected) emits 0 extra frames.
  client.setBotState('activity', { activeTurns: 0, activeThreads: [] });
  assert.equal(emitted.length, 1);
});

test('NativePermissionManager.pendingCount counts only active non-test-chat pending permissions', async () => {
  const botAppId = '11111111-1111-4111-8111-111111111111';
  const ownerAadId = '22222222-2222-4222-8222-222222222222';
  const manager = new NativePermissionManager({ botAppId, ownerAadId });
  let sessionActive = true;
  assert.equal(manager.pendingCount(), 0);

  // Active non-test-chat pending permission counts as 1.
  const view = await manager.registerPending({
    conversationId: '19:group@thread.v2',
    isTestChat: false,
    sessionId: 'sess-1',
    sessionEpoch: 1,
    event: { requestId: 'req-1', permissionRequest: { kind: 'shell', fullCommandText: 'echo hi' } },
    executionIdentity: ownerAadId,
    submitDecision: async () => ({ success: true }),
    isSessionActive: () => sessionActive,
  });
  assert.equal(manager.pendingCount(), 1);

  // Test chat pending permission is excluded.
  await manager.registerPending({
    conversationId: 'test.1',
    isTestChat: true,
    sessionId: 'sess-tc',
    sessionEpoch: 1,
    event: { requestId: 'req-tc', permissionRequest: { kind: 'shell', fullCommandText: 'echo tc' } },
    executionIdentity: ownerAadId,
    submitDecision: async () => ({ success: true }),
    isSessionActive: () => true,
  });
  assert.equal(manager.pendingCount(), 1);

  // Inactive session drops count to 0.
  sessionActive = false;
  assert.equal(manager.pendingCount(), 0);
  sessionActive = true;
  assert.equal(manager.pendingCount(), 1);

  // Approving drops count back to 0.
  const res = await manager.submitDecision({
    botAppId,
    conversationId: '19:group@thread.v2',
    sessionId: 'sess-1',
    requestId: 'req-1',
    operationDigest: view.operationDigest,
    decision: 'approve-once',
    surface: 'console',
    principal: ownerAadId,
  });
  assert.equal(res.ok, true);
  assert.equal(manager.pendingCount(), 0);
});
