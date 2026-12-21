// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

import { randomBytes, randomUUID } from 'node:crypto';
import { createServer } from 'node:http';
import { mkdir } from 'node:fs/promises';
import { join } from 'node:path';
import { productRequire, productUrl } from './env.mjs';
import { startLocalPeer } from './local-peer.mjs';

export async function startLocalRelay(teams, bots, runDir, { enablePeer = false, admins = [] } = {}) {
  const requireRelay = productRequire('twin-relay');
  const express = requireRelay('express');
  const { Server } = requireRelay('socket.io');
  const { Activity } = requireRelay('@microsoft/agents-activity');

  await mkdir(join(runDir, 'relay'), { recursive: true });
  process.env.TWIN_REFS_PATH = join(runDir, 'relay', 'refs.json');

  const { mountTwinNamespace } = await import(productUrl('twin-relay', 'dist/relay/ws.js'));
  const { initializeRefs, getBotConnectionInfo } = await import(productUrl('twin-relay', 'dist/relay/state.js'));
  const { handleInboundTurn } = await import(productUrl('twin-relay', 'dist/relay/teams.js'));
  const { openRelayData } = await import(productUrl('twin-relay', 'dist/registry/runtime.js'));
  const { configureRelayHttp } = await import(productUrl('twin-relay', 'dist/http.js'));

  const first = bots[0].config;
  const tenantId = first.aadTenantId;
  const owners = [...new Set(bots.map((b) => b.config.ownerOid))];

  const cfg = {
    port: 0,
    tenantId,
    appRegClientId: first.aadAudience,
    twinScope: 'twin.connect',
    publicBaseUrl: 'http://127.0.0.1:1',
    wamOidcEnabled: false,
    azureSubscriptionId: 'local-only',
    azureResourceGroup: 'local-only',
    azureRegion: 'local-only',
    runningOnAzure: false,
    registryDbPath: join(runDir, 'relay', 'registry.json'),
    cookieSecret: randomBytes(32).toString('hex'),
    uamiClientId: '',
    admins: [],
    creatorBootstrap: owners,
    settingsPath: join(runDir, 'relay', 'settings.json'),
    offlineNotice: false,
  };

  const data = await openRelayData(cfg);
  const { backend, repo, settings, adminSettings } = data;
  for (const { config: bcfg } of bots) {
    await backend.upsertBot({
      ownerOid: bcfg.ownerOid,
      ownerUpn: bcfg.ownerUpn,
      ownerDisplayName: bcfg.ownerDisplayName ?? bcfg.ownerUpn,
      botAppId: bcfg.botAppId,
      displayName: bcfg.displayName,
      status: 'active',
      uamiName: 'simulated',
      uamiResourceId: 'simulated',
      azureBotName: 'simulated',
      manifestId: bcfg.botAppId,
      iconColor: null,
      iconOutline: null,
      createdAt: Date.now(),
      updatedAt: Date.now(),
      provisioningMode: 'manual',
      peerReceptionEnabled: true,
    });
  }
  await repo.reload();
  await settings.setNetworkUsers(owners);
  await settings.setDbAdmins(admins);
  const { revision, ...initialAdmin } = await adminSettings.reload();
  await adminSettings.update({ ...initialAdmin, peerMessagesEnabled: enablePeer }, revision);
  await initializeRefs();

  const adapters = new Map(bots.map((b) => [b.config.botAppId, teams.adapter(b.config.botAppId)]));
  const layer = { adapters, authConfig: { tenantId } };

  const app = express();
  const http = createServer(app);
  await new Promise((resolveListen, reject) => {
    http.once('error', reject);
    http.listen(0, '127.0.0.1', resolveListen);
  });
  const address = http.address();
  if (!address || typeof address === 'string') throw new Error('Relay port unavailable.');
  const url = `http://127.0.0.1:${address.port}`;
  cfg.port = address.port;
  cfg.publicBaseUrl = url;

  let peer;
  let peerService;
  let io;

  const close = async () => {
    try {
      await peer?.close();
    } finally {
      try {
        if (io) {
          await new Promise((resolveClose) => io.close(() => resolveClose()));
        } else {
          await new Promise((resolveClose) => http.close(() => resolveClose()));
        }
      } finally {
        await backend.close();
      }
    }
  };

  try {
    const tokens = new Map(bots.map((b) => [b.config.botAppId, randomUUID()]));
    const joseVerifier = async (token) => {
      const bot = bots.find((b) => tokens.get(b.config.botAppId) === token)?.config;
      if (!bot) throw new Error('INVALID_TOKEN');
      return {
        tid: bot.aadTenantId,
        oid: bot.ownerOid,
        preferred_username: bot.ownerUpn,
        scp: 'twin.connect',
      };
    };

    if (enablePeer) {
      const { PeerCentralRouter } = await import(productUrl('twin-relay', 'dist/peer/routing.js'));
      const { createRelayPeer } = await import(productUrl('twin-relay', 'dist/peer/runtime.js'));
      const { InMemoryPeerInboxStore } = await import(productUrl('twin-relay', 'dist/peer/inbox-store.js'));
      const { InMemoryPeerTaskStore } = await import(productUrl('twin-relay', 'dist/peer/task-store.js'));
      const { PeerBearerAuthenticator } = await import(productUrl('twin-relay', 'dist/peer/auth.js'));
      const { mountPeerA2ARoute } = await import(productUrl('twin-relay', 'dist/peer/a2a.js'));

      peer = await startLocalPeer(tenantId, url, runDir, (ev, fields) => teams.evidence(ev, fields));
      const routing = {
        services: { test: { url: peer.url, callerOid: peer.peerOid } },
        managementServiceKey: 'test',
        conversationRoutes: Object.fromEntries(teams.spaces.map((s) => [s.id, 'test'])),
        revision: 'local',
      };
      const central = new PeerCentralRouter({ read: async () => routing }, peer.credential, peer.audience);
      const inbox = new InMemoryPeerInboxStore();
      const tasks = new InMemoryPeerTaskStore();
      await inbox.initialize();
      await tasks.initialize();
      peerService = createRelayPeer(cfg, data, () => layer, { central, inbox, tasks });
      const peerAuth = new PeerBearerAuthenticator({
        tenantId,
        audience: peer.audience,
        callerOid: peer.peerOid,
        jwksUri: peer.jwksUri,
      });
      configureRelayHttp(app);
      mountPeerA2ARoute(app, peerAuth, peerService, url);
    } else {
      configureRelayHttp(app);
    }

    app.get('/api/health', (_req, res) => {
      res.json({ ok: true, mode: 'local-e2e' });
    });

    io = new Server(http, { cors: { origin: url } });
    mountTwinNamespace(io.of('/twin'), {
      tenantId,
      audience: first.aadAudience,
      requiredScope: 'twin.connect',
      joseVerifier,
      getLayer: () => layer,
      repo,
      peerService,
      readNetworkUsers: () => settings.get().networkUsers,
    });

    for (const space of teams.spaces) {
      for (const botId of space.bots) {
        const bot = repo.getByBotAppId(botId);
        const adapter = adapters.get(botId);
        if (!bot || !adapter) continue;
        const activity = Activity.fromObject({
          type: 'conversationUpdate',
          channelId: 'msteams',
          serviceUrl: teams.serviceUrl,
          from: { id: `29:${bot.ownerOid}`, aadObjectId: bot.ownerOid, name: bot.ownerUpn },
          recipient: { id: `28:${botId}`, name: bot.displayName },
          conversation: {
            id: space.id,
            conversationType: space.kind,
            tenantId,
            isGroup: space.kind === 'channel' || space.kind === 'groupChat',
          },
          membersAdded: [{ id: `28:${botId}` }],
          channelData: {
            tenant: { id: tenantId },
            ...(space.kind === 'channel'
              ? { team: { id: teams.teamId }, channel: { id: space.id } }
              : { chat: { id: space.id } }),
          },
        });
        await handleInboundTurn(adapter.context(activity), botId, layer, repo, {
          getLayer: () => layer,
          offlineNotice: false,
        });
        if (peerService) {
          await peerService.observeAuthenticatedInbound(bot, space.id);
        }
      }
    }

    if (peerService) {
      for (const { config: bcfg } of bots) {
        await peerService.setReception(bcfg.botAppId, true);
      }
    }

    const deliver = async (input) => {
      const adapter = adapters.get(input.botId);
      if (!adapter) throw new Error(`No adapter for bot ${input.botId}`);
      await handleInboundTurn(adapter.context(input.activity), input.botId, layer, repo, {
        getLayer: () => layer,
        offlineNotice: false,
        isTargeted: input.command ? true : undefined,
        rawEnvelope: input.rawEnvelope,
        ...(peerService
          ? { onAuthenticatedInbound: (bot, id) => peerService.observeAuthenticatedInbound(bot, id) }
          : {}),
      });
    };

    const disconnectAllSockets = () => {
      for (const socket of io.of('/twin').sockets.values()) {
        socket.conn.close();
      }
    };

    return {
      url,
      tokens,
      deliver,
      disconnectAllSockets,
      connectionInfo: (botAppId) => getBotConnectionInfo(botAppId),
      close,
    };
  } catch (error) {
    await close().catch(() => {});
    throw error;
  }
}
