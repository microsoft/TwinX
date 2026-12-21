// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import assert from 'node:assert/strict';
import { existsSync, readdirSync, readFileSync } from 'node:fs';
import { createServer } from 'node:http';
import { join } from 'node:path';
import test from 'node:test';
import JSZip from 'jszip';
import { Server } from 'socket.io';

import { Activity } from '@microsoft/agents-activity';
import { buildTwinConfigManifest, TWIN_CONFIG_FILENAME, TWIN_CONFIG_VERSION } from '../dist/portal/twin-bundle.js';
import { handleTeamsCommand } from '../dist/relay/commands.js';
import { mountTwinNamespace } from '../dist/relay/ws.js';
import { sendBotCommand, state } from '../dist/relay/state.js';

function walkJs(dir) {
  const out = [];
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    const full = join(dir, entry.name);
    if (entry.isDirectory()) out.push(...walkJs(full));
    else if (entry.isFile() && entry.name.endsWith('.js')) out.push(full);
  }
  return out;
}

async function waitFor(predicate, timeoutMs = 3_000) {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    if (predicate()) return;
    await new Promise(resolve => setTimeout(resolve, 10));
  }
  assert.fail('condition was not met before timeout');
}

const twinMainClientPath = new URL('../../twin-main/dist/relay/client.js', import.meta.url);
const twinMainConfigPath = new URL('../../twin-main/dist/config.js', import.meta.url);
const hasTwinMainDist = existsSync(twinMainClientPath) && existsSync(twinMainConfigPath);

test('compiled twin-relay dist JS contains zero runtime imports from protocol/', () => {
  const distDir = new URL('../dist', import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, '$1');
  const runtimeImport = /\b(?:import|export)\s[^;\n]*['"](?:\.\.\/)+protocol\/[^'"]+['"]|\bimport\s*\(\s*['"](?:\.\.\/)+protocol\/[^'"]+['"]/;
  const leaks = [];
  for (const file of walkJs(distDir)) {
    const text = readFileSync(file, 'utf8');
    if (runtimeImport.test(text)) leaks.push(file);
  }
  assert.deepEqual(leaks, []);
});

test('buildTwinConfigManifest emits the complete v1 TwinConfigManifest contract', () => {
  const manifest = buildTwinConfigManifest({
    bot: {
      botAppId: '22222222-2222-4222-8222-222222222222',
      ownerOid: '11111111-1111-4111-8111-111111111111',
      ownerUpn: 'owner@example.com',
      ownerDisplayName: 'Owner Name',
      displayName: 'Core Bot',
      createdAt: 1700000000000,
    },
    cfg: {
      publicBaseUrl: 'https://relay.example.com',
      tenantId: '33333333-3333-4333-8333-333333333333',
      appRegClientId: '44444444-4444-4444-8444-444444444444',
      twinScope: 'twin.connect',
    },
    issuedToOid: '11111111-1111-4111-8111-111111111111',
  });
  assert.equal(manifest.version, TWIN_CONFIG_VERSION);
  assert.equal(manifest.relayUrl, 'wss://relay.example.com');
  assert.equal(manifest.relayPublicBaseUrl, 'https://relay.example.com');
  assert.equal(manifest.aadScope, 'api://44444444-4444-4444-8444-444444444444/twin.connect');
  assert.deepEqual(Object.keys(manifest).sort(), [
    'aadAudience',
    'aadScope',
    'aadTenantId',
    'botAppId',
    'createdAt',
    'displayName',
    'issuedAt',
    'issuedTo',
    'ownerDisplayName',
    'ownerOid',
    'ownerUpn',
    'relayPublicBaseUrl',
    'relayUrl',
    'version',
  ]);
});

test('cross-package TwinConfigManifest round-trip: twin-relay producer -> twin-main reader', { skip: !hasTwinMainDist }, async () => {
  const { readBundle } = await import(twinMainConfigPath.href);
  const manifest = buildTwinConfigManifest({
    bot: {
      botAppId: '22222222-2222-4222-8222-222222222222',
      ownerOid: '11111111-1111-4111-8111-111111111111',
      ownerUpn: 'owner@example.com',
      ownerDisplayName: 'Owner Name',
      displayName: 'Core Bot',
      createdAt: 1700000000000,
    },
    cfg: {
      publicBaseUrl: 'https://relay.example.com',
      tenantId: '33333333-3333-4333-8333-333333333333',
      appRegClientId: '44444444-4444-4444-8444-444444444444',
      twinScope: 'twin.connect',
    },
    issuedToOid: '11111111-1111-4111-8111-111111111111',
  });
  const zip = new JSZip();
  zip.file(TWIN_CONFIG_FILENAME, JSON.stringify(manifest));
  const { config } = await readBundle(await zip.generateAsync({ type: 'nodebuffer' }));
  assert.equal(config.version, 1);
  assert.equal(config.botAppId, manifest.botAppId);
  assert.equal(config.relayUrl, manifest.relayUrl);
  assert.equal(config.relayPublicBaseUrl, manifest.relayPublicBaseUrl);
  assert.equal(config.aadTenantId, manifest.aadTenantId);
  assert.equal(config.aadAudience, manifest.aadAudience);
  assert.equal(config.aadScope, manifest.aadScope);
  assert.equal(config.issuedTo, manifest.issuedTo);
});

test('cross-package core wire contract over real Socket.IO loopback', { skip: !hasTwinMainDist }, async () => {
  const { RelayClient } = await import(twinMainClientPath.href);
  const BOT = '22222222-2222-4222-8222-222222222222';
  const OWNER = '11111111-1111-4111-8111-111111111111';
  const TENANT = '33333333-3333-4333-8333-333333333333';

  state.bots.clear();
  state.buffer.clear();
  state.conversationRefs.clear();

  const botRow = {
    botAppId: BOT,
    ownerOid: OWNER,
    ownerUpn: 'owner@example.com',
    ownerDisplayName: 'Owner Name',
    displayName: 'Loopback Bot',
    status: 'active',
    adminEnabled: null,
    updatedAt: 1700000001000,
  };
  const repo = {
    reload: async () => {},
    getByBotAppId: (id) => (id === BOT ? botRow : null),
    readAuthPolicy: async (id) => (id === BOT ? botRow : null),
  };

  const sentToTeams = [];
  const fakeAdapter = {
    ConnectorClientKey: Symbol('connector'),
    async continueConversation(_botId, _ref, cb) {
      await cb({
        sendActivity: async (act) => {
          sentToTeams.push({ op: 'send', act });
          return { id: 'teams-msg-42' };
        },
        updateActivity: async (act) => {
          sentToTeams.push({ op: 'update', act });
          return { id: act.id };
        },
        deleteActivity: async (id) => {
          sentToTeams.push({ op: 'delete', id });
        },
        turnState: new Map(),
      });
    },
  };
  const layer = { adapters: new Map([[BOT, fakeAdapter]]), authConfig: { tenantId: TENANT } };

  const httpServer = createServer();
  const io = new Server(httpServer);
  mountTwinNamespace(io.of('/twin'), {
    tenantId: TENANT,
    audience: 'aud',
    requiredScope: 'twin.connect',
    getLayer: () => layer,
    repo,
    joseVerifier: async () => ({ tid: TENANT, oid: OWNER, preferred_username: 'owner@example.com', scp: 'twin.connect' }),
  });

  await new Promise(resolve => httpServer.listen(0, '127.0.0.1', resolve));
  const { port } = httpServer.address();

  state.buffer.set(BOT, new Map([['act-1', {
    id: 'act-1',
    activity: { type: 'message', id: 'act-1', text: 'hello with image', entities: [{ type: 'mention', text: '<at>Bot</at>' }] },
    workspaceWikiPublicSource: true,
    attachmentToken: { token: 'short-lived-token', expiresAt: '2026-12-02T12:00:00Z' },
    receivedAt: Date.now(),
    expiresAt: Date.now() + 60_000,
  }]]));

  const receivedCommands = [];
  const client = new RelayClient({
    relayUrl: `http://127.0.0.1:${port}`,
    botAppId: BOT,
    pkce: { ensureToken: async () => ({ accessToken: 'valid-token' }) },
    onSocketReady: (sock) => {
      sock.on('teamsCommand', (req, ack) => {
        receivedCommands.push(req);
        ack({
          ok: true,
          text: 'Status: idle',
          markdown: true,
          confirmationRequired: false,
          nativeCommandId: 'cmd-1',
        });
      });
    },
  });
  const activities = [];
  const profiles = [];
  const commands = [];
  client.on('activity', a => activities.push(a));
  client.on('botProfile', p => profiles.push(p));
  client.on('command', c => commands.push(c));

  try {
    await client.connect();
    await waitFor(() => client.isConnected() && activities.length === 1 && profiles.length === 1);

    // Inbound rich activity preserves outer markers & attachmentToken outside activity.
    assert.equal(activities[0].id, 'act-1');
    assert.equal(activities[0].workspaceWikiPublicSource, true);
    assert.deepEqual(activities[0].attachmentToken, { token: 'short-lived-token', expiresAt: '2026-12-02T12:00:00Z' });
    assert.equal(activities[0].activity.text, 'hello with image');
    assert.equal(profiles[0].displayName, 'Loopback Bot');

    // Outbound send/update/delete over the real Socket.IO wire.
    const sendRes = await client.send({
      conversationId: '19:chat@thread.v2',
      serviceUrl: 'https://smba.trafficmanager.net/amer/',
      tenantId: TENANT,
      conversationName: 'Test Chat',
      activity: { type: 'message', text: 'reply from main' },
    });
    assert.equal(sendRes.messageId, 'teams-msg-42');
    assert.equal(sendRes.error, undefined);

    const updateRes = await client.update({
      conversationId: '19:chat@thread.v2',
      messageId: 'teams-msg-42',
      serviceUrl: 'https://smba.trafficmanager.net/amer/',
      tenantId: TENANT,
      conversationName: 'Test Chat',
      activity: { type: 'message', text: 'updated from main' },
    });
    assert.equal(updateRes.messageId, 'teams-msg-42');

    const deleteRes = await client.deleteActivity({
      conversationId: '19:chat@thread.v2',
      messageId: 'teams-msg-42',
      serviceUrl: 'https://smba.trafficmanager.net/amer/',
      tenantId: TENANT,
      conversationName: 'Test Chat',
    });
    assert.equal(deleteRes.messageId, 'teams-msg-42');
    assert.deepEqual(sentToTeams.map(s => s.op), ['send', 'update', 'delete']);

    // Control command round-trip.
    assert.equal(sendBotCommand(BOT, 'update'), true);
    await waitFor(() => commands.length === 1);
    assert.equal(commands[0].command, 'update');

    // Native teamsCommand RPC round-trip (Relay handleTeamsCommand -> Main socket ack).
    const personalReplies = [];
    const cmdActivity = Activity.fromObject({
      type: 'message',
      id: 'teams-cmd-1',
      channelId: 'msteams',
      text: '/status',
      from: { id: '29:owner-mri', aadObjectId: OWNER, name: 'Owner Name' },
      recipient: { id: `28:${BOT}`, name: 'Loopback Bot' },
      conversation: { id: 'a:personal-chat', conversationType: 'personal', tenantId: TENANT },
      channelData: { tenant: { id: TENANT } },
    });
    const handled = await handleTeamsCommand(cmdActivity, false, {
      bot: botRow,
      tenantId: TENANT,
      connector: undefined,
      sendPersonal: async (text, markdown) => { personalReplies.push({ text, markdown }); },
      currentBot: async () => botRow,
    });
    assert.equal(handled, true);
    assert.equal(receivedCommands.length, 1);
    assert.equal(receivedCommands[0].botAppId, BOT);
    assert.equal(receivedCommands[0].tenantId, TENANT);
    assert.equal(receivedCommands[0].actorOid, OWNER);
    assert.equal(receivedCommands[0].command, '/status');
    assert.equal(typeof receivedCommands[0].deadline, 'number');
    assert.deepEqual(personalReplies, [{ text: 'Status: idle', markdown: true }]);

    // Old client without teams-commands capability fails closed privately.
    const savedCaps = state.bots.get(BOT).caps;
    state.bots.get(BOT).caps = savedCaps.filter(c => c !== 'teams-commands');
    try {
      const legacyReplies = [];
      const legacyActivity = Activity.fromObject({
        type: 'message',
        id: 'teams-cmd-2',
        channelId: 'msteams',
        text: '/status',
        from: { id: '29:owner-mri', aadObjectId: OWNER, name: 'Owner Name' },
        recipient: { id: `28:${BOT}`, name: 'Loopback Bot' },
        conversation: { id: 'a:personal-chat', conversationType: 'personal', tenantId: TENANT },
        channelData: { tenant: { id: TENANT } },
      });
      await handleTeamsCommand(legacyActivity, false, {
        bot: botRow,
        tenantId: TENANT,
        connector: undefined,
        sendPersonal: async (text, markdown) => { legacyReplies.push({ text, markdown }); },
        currentBot: async () => botRow,
      });
      assert.equal(receivedCommands.length, 1, 'must not emit teamsCommand without capability');
      assert.match(legacyReplies[0].text, /not supported|offline/i);
    } finally {
      state.bots.get(BOT).caps = savedCaps;
    }

    // Unconfigured Peer service returns structured failure without affecting ordinary Teams sends.
    const unconfiguredPeers = await client.listPeers('19:chat@thread.v2', false);
    assert.equal(unconfiguredPeers.ok, false);
    assert.ok(unconfiguredPeers.error?.message);

    // Peer eligibility + Relay -> Main Peer callbacks, peerDeliveryAccepted & peerDeliveryFailed over real Socket.IO loopback.
    assert.equal(client.hasRelayCapability('peer-delivery-receipts-v1'), true);
    const eligibility = await client.getPeerNetworkEligibility();
    assert.deepEqual(eligibility, { ok: true, eligible: false });

    const receivedPeerMessages = [];
    const receivedPeerTasks = [];
    const receivedPeerAccepted = [];
    const receivedPeerFailures = [];
    client.on('peerMessage', (msg, ack) => { receivedPeerMessages.push(msg); ack({ ok: true }); });
    client.on('peerTask', (task, ack) => { receivedPeerTasks.push(task); ack({ ok: true }); });
    client.on('peerTaskProbe', (input, ack) => ack({ known: input.taskId === 'task-1' }));
    client.on('peerTaskCancel', (input, ack) => ack({ stopped: input.taskId === 'task-1', reason: 'stopped' }));
    client.on('peerDeliveryAccepted', (event) => receivedPeerAccepted.push(event));
    client.on('peerDeliveryFailed', (event) => receivedPeerFailures.push(event));

    const serverSock = state.bots.get(BOT).socket;
    const msgAck = await serverSock.timeout(3_000).emitWithAck('peerMessage', {
      type: 'peerMessage',
      messageId: 'pm-1',
      contextId: 'ctx-1',
      conversationId: '19:chan@thread.tacv2;messageid=10',
      senderBotId: '99999999-9999-4999-8999-999999999999',
      targetBotId: BOT,
      requestId: 'req-pm-1',
      text: 'hello peer',
      message: { messageId: 'pm-1', role: 1, parts: [{ text: 'hello peer' }] },
      channelContext: {
        serviceUrl: 'https://smba.trafficmanager.net/amer/',
        tenantId: TENANT,
        kind: 'channel',
        channelId: '19:chan@thread.tacv2',
      },
    });
    assert.deepEqual(msgAck, { ok: true });
    assert.equal(receivedPeerMessages.length, 1);
    assert.equal(receivedPeerMessages[0].message?.messageId, 'pm-1');

    const taskAck = await serverSock.timeout(3_000).emitWithAck('peerTask', {
      type: 'peerTask',
      taskId: 'task-1',
      messageId: 'tm-1',
      requestId: 'req-task-1',
      contextId: 'ctx-2',
      conversationId: '19:group@thread.v2',
      senderBotId: '99999999-9999-4999-8999-999999999999',
      targetBotId: BOT,
      text: 'run task',
    });
    assert.deepEqual(taskAck, { ok: true });
    assert.equal(receivedPeerTasks.length, 1);

    assert.deepEqual(await serverSock.timeout(3_000).emitWithAck('peerTaskProbe', { taskId: 'task-1' }), { known: true });
    assert.deepEqual(
      await serverSock.timeout(3_000).emitWithAck('peerTaskCancel', { taskId: 'task-1', conversationId: '19:group@thread.v2' }),
      { stopped: true, reason: 'stopped' },
    );

    // Malformed peerDeliveryAccepted without peerMessageId is ignored by RelayClient.
    serverSock.emit('peerDeliveryAccepted', {
      type: 'peerDeliveryAccepted',
      requestId: 'req-send-bad',
      clientMessageId: 'cmsg-bad',
      messageId: 'teams-msg-42',
      conversationId: '19:chat@thread.v2',
      accepted: [{
        targetBotId: '99999999-9999-4999-8999-999999999999',
        peerRequestId: 'cmsg-bad:99999999-9999-4999-8999-999999999999',
        contextId: 'peer-context-42',
      }],
    });
    serverSock.emit('peerDeliveryAccepted', {
      type: 'peerDeliveryAccepted',
      requestId: 'req-send-1',
      clientMessageId: 'cmsg-1',
      messageId: 'teams-msg-42',
      conversationId: '19:chat@thread.v2',
      accepted: [{
        targetBotId: '99999999-9999-4999-8999-999999999999',
        peerRequestId: 'cmsg-1:99999999-9999-4999-8999-999999999999',
        peerMessageId: 'peer-message-42',
        contextId: 'peer-context-42',
      }],
    });
    await waitFor(() => receivedPeerAccepted.length === 1);
    assert.equal(receivedPeerAccepted[0].accepted[0].peerMessageId, 'peer-message-42');

    serverSock.emit('peerDeliveryFailed', {
      type: 'peerDeliveryFailed',
      requestId: 'req-send-1',
      clientMessageId: 'cmsg-1',
      messageId: 'teams-msg-42',
      conversationId: '19:chat@thread.v2',
      reason: 'rate-limited',
      failures: [{ targetBotId: '99999999-9999-4999-8999-999999999999', peerRequestId: 'pr-1', code: 'RATE_LIMITED', message: 'limit reached' }],
      acceptedTargetBotIds: [],
    });
    await waitFor(() => receivedPeerFailures.length === 1);
    assert.equal(receivedPeerFailures[0].reason, 'rate-limited');
    assert.equal(receivedPeerFailures[0].failures[0].code, 'RATE_LIMITED');
  } finally {
    client.shutdown();
    await new Promise(resolve => io.close(resolve));
    state.bots.clear();
    state.buffer.clear();
    state.conversationRefs.clear();
  }
});
