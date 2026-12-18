// twin-relay entry point.
//
// Combines the multi-bot relay (per-owner WS + per-bot Bot Framework
// adapters) with the management portal (AAD-gated /portal/* pages).
//
// One Express app:
//   /api/messages            -- multi-bot inbound, dispatched by JWT aud
//   /api/health              -- liveness
//   /api/twin/relay-stats    -- per-relay counters
//   /portal/*                -- portal (AAD sign-in required except /portal/auth/*)
//   /twin                    -- socket.io namespace, AAD JWT, per-owner routing

import express, { type Request as ExpressReq, type Response as ExpressRes } from 'express';
import { rateLimit } from 'express-rate-limit';
import { configureRelayHttp, mountRelayNotFound } from './http.js';
import { mountAgentVersions, renderInstallScript } from './agent-versions.js';
import { existsSync, readFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';
import { join } from 'node:path';
import http from 'node:http';
import { Server as SocketIOServer } from 'socket.io';

import { loadConfig } from './config.js';
import { log } from './shared/log.js';
import { overlayPublicDir, resolvePublicAsset, resolvePublicDir } from './shared/public-dir.js';
import { getInstanceId } from './shared/instance-config.js';
import { initTelemetry, flushTelemetry } from './shared/telemetry.js';
import {
  state,
  initializeRefs,
  retryPendingRefs,
  stats as   relayStats,
  getBotConnectionInfo,
  restoreConnectionHistory,
  kickBot,
  pushBotProfile,
  listConnectedBotIds,
  sendBotCommand,
} from './relay/state.js';
import { buildTeamsLayer, mountMessagesRoute, type TeamsLayer } from './relay/teams.js';
import { mountTwinNamespace, sweepBuffer } from './relay/ws.js';
import { PresenceNotifications, PRESENCE_STARTUP_GRACE_MS } from './relay/presence.js';
import { sendPresence } from './relay/presence-send.js';
import { openPresenceHistory, type PresenceHistoryStore } from './registry/presence-history.js';
import { PresenceConnections } from './registry/presence-connections.js';
import { buildAadTokenVerifier, AuthError } from './relay/auth.js';
import { WamSessions } from './relay/wam-session.js';
import { effectiveBotEnabled } from './registry/bots-repo.js';
import { openRelayData } from './registry/runtime.js';
import { BotsRepo } from './registry/bots-repo.js';
import { openIdentityStore } from './identity/store.js';
import { IdentityManager } from './identity/manager.js';
import { AzureOps } from './portal/azure-ops.js';
import { buildAuth } from './portal/auth.js';
import { buildPortalRouter } from './portal/routes.js';
import { peerPortalBindings } from './portal/peer-bindings.js';
import { createProductPagesRouter, serveHandbookFavicon } from './portal/handbook.js';
import { TEAMS_ICON_PROCESSOR } from './shared/teams-icon.js';
import { createPeerCredential } from './peer/client.js';
import { openOptionalPeerStores } from './peer/bootstrap.js';
import { createPeerReceptionEligibilitySync, PeerRelayService } from './peer/service.js';
import { messageStats } from './shared/message-stats.js';
import { createRelayPeer } from './peer/runtime.js';
import { PeerBearerAuthenticator } from './peer/auth.js';
import { mountPeerA2ARoute } from './peer/a2a.js';
import type { PeerRoutingStore } from './peer/routing-store.js';
import { PeerCentralRouter } from './peer/routing.js';

interface DeployMarker {
  buildSha: string;
  builtAt: string;
  deploymentId: string;
  source: 'package' | 'environment';
}

function loadDeployMarker(): DeployMarker {
  const markerPath = fileURLToPath(new URL('./deploy-marker.json', import.meta.url));
  if (!existsSync(markerPath)) {
    return {
      buildSha: process.env.BUILD_SHA || 'unknown',
      builtAt: process.env.BUILT_AT || 'unknown',
      deploymentId: process.env.DEPLOYMENT_ID || 'unknown',
      source: 'environment',
    };
  }
  const parsed = JSON.parse(readFileSync(markerPath, 'utf8')) as Partial<DeployMarker>;
  if (
    typeof parsed.buildSha !== 'string'
    || typeof parsed.builtAt !== 'string'
    || typeof parsed.deploymentId !== 'string'
  ) {
    throw new Error(`invalid deploy marker: ${markerPath}`);
  }
  return {
    buildSha: parsed.buildSha,
    builtAt: parsed.builtAt,
    deploymentId: parsed.deploymentId,
    source: 'package',
  };
}

async function main(): Promise<void> {
  // App Insights first — before the HTTP server exists — so request
  // auto-collection and console→trace capture are in place from boot. No-op
  // when APPLICATIONINSIGHTS_CONNECTION_STRING is unset (local dev).
  initTelemetry();
  const cfg = loadConfig();
  // Build marker — print on every boot so "did my deploy actually take?"
  // is answered by reading the first log line, not by guessing. Per
  // AGENTS.md: "Log the version / build marker on every boot."
  const deployMarker = loadDeployMarker();
  log.info('[boot] starting twin-relay', {
    port: cfg.port,
    azure: cfg.runningOnAzure,
    publicBaseUrl: cfg.publicBaseUrl,
    tenant: cfg.tenantId.slice(0, 8),
    buildSha: deployMarker.buildSha,
    builtAt: deployMarker.builtAt,
    deploymentId: deployMarker.deploymentId,
    markerSource: deployMarker.source,
    authValidator: 'jose',
    authClientId: cfg.appRegClientId,
    wamOidcEnabled: cfg.wamOidcEnabled,
    nodeVersion: process.version,
    imageProcessor: TEAMS_ICON_PROCESSOR,
    platform: process.platform,
    arch: process.arch,
    cwd: process.cwd(),
  });

  // 1. Open the registry backend (Azure Table or JSON files; selected by env).
  const { backend, repo, settings, adminSettings, users, userBotLimits } = await openRelayData(cfg);
  const identities = new IdentityManager(await openIdentityStore(cfg), cfg, new AzureOps(cfg), repo);
  log.info('[boot] registry opened', { backend: backend.describe(), bots: repo.listAll().length });

  // 1a. Portal settings: creator allowlist + DB-backed admin list. The env
  // var TWIN_ALLOWED_CREATOR_OIDS only seeds the first boot — thereafter the
  // backend is authoritative and admins edit from the UI.
  log.info('[boot] settings opened', {
    allowedCreators: settings.get().allowedCreators.length,
    dbAdmins: settings.get().dbAdmins.length,
  });

  const readConnectorFallbackEnabled = () => adminSettings.readConnectorFallbackEnabled();
  log.info('[boot] Connector fallback policy', {
    connectorFallbackEnabled: await readConnectorFallbackEnabled(), source: 'admin-settings',
  });

  // 1b. Users: every successful portal sign-in upserts here. Powers the
  // admin "All users" table.
  log.info('[boot] users opened', { count: users.listAll().length });

  // 2. Load relay state before accepting any inbound or outbound work.
  const loadedRefs = await initializeRefs();
  log.info('[boot] relay state loaded', {
    refs: state.conversationRefs.size,
    source: loadedRefs.source,
    imported: loadedRefs.imported,
  });

  // 3. Build initial TeamsLayer from registry.
  let teamsLayer: TeamsLayer = buildTeamsLayer(repo.listActive(), cfg.tenantId, identities.resolve, readConnectorFallbackEnabled);
  log.info('[boot] TeamsLayer built', { bots: teamsLayer.adapters.size });
  let peerService: PeerRelayService | undefined;
  let peerAuthenticator: PeerBearerAuthenticator | undefined;
  let peerRouting: PeerRoutingStore | undefined;
  const stores = cfg.peer ? await openOptionalPeerStores(cfg) : undefined;
  if (cfg.peer && stores) {
    const { inbox, tasks, routing } = stores;
    peerRouting = routing;
    const central = new PeerCentralRouter(
      peerRouting,
      createPeerCredential(cfg.uamiClientId, Boolean(process.env.WEBSITE_INSTANCE_ID)),
      cfg.peer.audience,
    );
    peerService = createRelayPeer(cfg, { backend, repo, settings, adminSettings, users, userBotLimits },
      () => teamsLayer, { central, inbox, tasks });
    const migrateLegacyCapabilityCards = async (): Promise<void> => {
      let migratedCapabilityCards = 0;
      let retainedLegacyCapabilityCards = 0;
      for (const legacyBot of repo.listAll().filter((bot) => bot.capabilityCard)) {
        const card = legacyBot.capabilityCard!;
        try {
          const result = await peerService!.migrateCapabilityCard(legacyBot.botAppId, {
            capabilities: card.capabilities,
            interests: card.interests,
            availability: card.availability,
            published: card.published,
            version: card.version,
            updatedAt: new Date(card.updatedAt).toISOString(),
            ...(card.published
              ? { publishedAt: new Date(card.publishedAt ?? card.updatedAt).toISOString() }
              : {}),
          });
          const current = repo.getByBotAppId(legacyBot.botAppId);
          if (!current) continue;
          try {
            await repo.clearLegacyCapabilityCard(
              legacyBot.botAppId,
              current.revision,
            );
            migratedCapabilityCards += 1;
            log.info('[peer] legacy capability card migrated', {
              event: 'peer.capability-card.migration.succeeded',
              botAppId: legacyBot.botAppId,
              legacyVersion: card.version,
              authoritativeVersion: result.capabilityCard.version,
              imported: result.imported,
              published: result.capabilityCard.published,
            });
          } catch (err) {
            retainedLegacyCapabilityCards += 1;
            log.warn('[peer] legacy capability card cleanup failed', {
              event: 'peer.capability-card.legacy-cleanup.failed',
              botAppId: legacyBot.botAppId,
              err: err instanceof Error ? err.stack : String(err),
            });
          }
        } catch (err) {
          retainedLegacyCapabilityCards += 1;
          log.warn('[peer] legacy capability card migration failed', {
            event: 'peer.capability-card.migration.failed',
            botAppId: legacyBot.botAppId,
            legacyVersion: card.version,
            err: err instanceof Error ? err.stack : String(err),
          });
        }
      }
      log.info('[peer] legacy capability card migration complete', {
        event: 'peer.capability-card.migration.completed',
        migratedCount: migratedCapabilityCards,
        retainedLegacyCount: retainedLegacyCapabilityCards,
      });
    };
    void migrateLegacyCapabilityCards();
    peerAuthenticator = new PeerBearerAuthenticator({
      tenantId: cfg.tenantId,
      audience: cfg.peer.inboundAudience,
      isAllowedCaller: (oid) => central.isAllowedCaller(oid),
    });
    const peerRoutingConfig = stores.routingConfig;
    log.info('[boot] peer relay enabled', {
      peerAudience: cfg.peer.audience,
      peerAuthValidator: 'jose',
      peerServiceKeys: Object.keys(peerRoutingConfig.services),
      peerConversationRouteCount: Object.keys(peerRoutingConfig.conversationRoutes).length,
      peerManagementServiceKey: peerRoutingConfig.managementServiceKey,
    });
  }
  // Use only the configured management service (which may be test-only). The
  // marker is written after Peer confirms durable reception, so failures retry.
  const syncPeerReceptionEligibility = peerService
    ? createPeerReceptionEligibilitySync(
        repo,
        () => settings.get().networkUsers,
        (botAppId) => peerService!.setReception(botAppId, true, undefined, true),
      )
    : undefined;
  if (syncPeerReceptionEligibility) {
    void syncPeerReceptionEligibility()
      .then((result) => log.info('[peer] startup Network eligibility sync complete', {
        event: 'peer.reception.eligibility.startup.completed',
        ...result,
      }))
      .catch((err) => log.warn('[peer] startup Network eligibility sync failed', {
        event: 'peer.reception.eligibility.startup.failed',
        err: err instanceof Error ? err.stack : String(err),
      }));
  }
  let presenceHistory: PresenceHistoryStore | undefined;
  const connections = new PresenceConnections(backend);
  const presenceRepo = new BotsRepo(backend);
  let presenceInitRetry: NodeJS.Timeout | undefined;
  let pruning = false;
  let presenceStopping = false;
  let pruneAgain = false;
  let pruneFollowup: NodeJS.Timeout | undefined;
  const prunePresence = async (): Promise<void> => {
    if (presenceStopping || !presenceHistory) return;
    if (pruning) { pruneAgain = true; return; }
    pruning = true;
    let more = false;
    try {
      const policy = await adminSettings.readPresenceRetention();
      const result = await presenceHistory.prune(policy);
      more = result.hasMore;
      log.info('[presence] history pruned', { ...result, ...policy });
    } catch (error) {
      log.error('[presence] history pruning failed', { err: error instanceof Error ? error.stack : String(error) });
    } finally {
      pruning = false;
      if (!presenceStopping && (more || pruneAgain)) {
        pruneAgain = false;
        pruneFollowup = setTimeout(() => { void prunePresence(); }, 1_000);
        pruneFollowup.unref();
      }
    }
  };
  // Capture bounded per-bot transport timing immediately; evaluation waits for the durable baseline.
  const presence = new PresenceNotifications({
    startedAt: state.startedAt,
    initial: [],
    save: async (event) => {
      if (!presenceHistory) throw new Error('Presence history is not initialized');
      if (!await connections.confirm(event)) return false;
      await presenceHistory.append(event);
      return true;
    },
    send: (row, isCurrent, suppressionReason) => sendPresence({
      repo: presenceRepo,
      tenantId: cfg.tenantId,
      getLayer: () => teamsLayer,
      isPersistedCurrent: (row) => connections.isCurrent(row),
      readGates: async (botAppId) => {
        await presenceRepo.reload('delay');
        const bot = presenceRepo.getByBotAppId(botAppId);
        const adminEnabled = await adminSettings.readPresenceNotificationsEnabled();
        return {
          adminEnabled,
          botEnabled: !!bot?.presenceNotificationsEnabled
            && (bot.status === 'active' || bot.status === 'disabled'),
        };
      },
    }, row, isCurrent, suppressionReason),
  });
  const initializePresence = async (): Promise<void> => {
    try {
      const history = await openPresenceHistory();
      const initial = await backend.loadPresenceStates();
      if (presenceStopping) return;
      presenceHistory = history;
      restoreConnectionHistory(initial);
      presence.restoreBaseline(initial);
      presence.start();
      void prunePresence();
      log.info('[boot] presence notifications initialized', { startupGraceMs: PRESENCE_STARTUP_GRACE_MS });
    } catch (error) {
      log.error('[presence] initialization failed', {
        err: error instanceof Error ? error.stack : String(error), retryMs: 30_000,
      });
      if (!presenceStopping) {
        presenceInitRetry = setTimeout(() => { void initializePresence(); }, 30_000);
        presenceInitRetry.unref();
      }
    }
  };
  // Optional observation must never hold the relay's existing startup/auth/forwarding path.
  void initializePresence();
  const presencePruneTimer = setInterval(() => { void prunePresence(); }, 60 * 60_000);
  presencePruneTimer.unref();

  // 4. Express + socket.io.
  const app = express();
  configureRelayHttp(app, {
    getStrongCspConfig: () => adminSettings.getStrongCspConfig(),
  });

  app.get('/api/health', async (_req, res) => {
    res.status(200).json({
      name: 'twin-relay',
      instanceId: getInstanceId(),
      status: 'ok',
      authValidator: 'jose',
      uptime: process.uptime(),
      buildSha: deployMarker.buildSha,
      builtAt: deployMarker.builtAt,
      deploymentId: deployMarker.deploymentId,
      markerSource: deployMarker.source,
      wamOidcEnabled: cfg.wamOidcEnabled,
      connectorFallbackEnabled: await readConnectorFallbackEnabled(),
      strongCspMode: adminSettings.getStrongCspConfig().mode,
      imageProcessor: TEAMS_ICON_PROCESSOR,
      platform: process.platform,
      arch: process.arch,
    });
  });
  app.get('/api/twin/relay-stats', (_req, res) => {
    res.json(relayStats());
  });

  if (peerService && peerAuthenticator) {
    mountPeerA2ARoute(
      app,
      peerAuthenticator,
      peerService,
      cfg.publicBaseUrl.replace(/\/$/, ''),
    );
  }

  // Mount /api/messages BEFORE portal so its global JWT middleware sees only
  // /api/messages paths (it returns next() for everything else).
  mountMessagesRoute(
    app,
    () => teamsLayer,
    repo,
    cfg.offlineNotice,
    () => adminSettings.getOfflineAutoReply(),
    peerService
      ? (bot, conversationId) => peerService!.observeAuthenticatedInbound(bot, conversationId)
      : undefined,
  );

  const joseVerifier = buildAadTokenVerifier(cfg.tenantId, cfg.appRegClientId);
  const wamSessions = new WamSessions({
    enabled: cfg.wamOidcEnabled, tenantId: cfg.tenantId, audience: cfg.appRegClientId,
    issuer: cfg.publicBaseUrl, signingSecret: cfg.cookieSecret, verifyIdToken: joseVerifier,
    authorizeBot: async (botAppId, oid) => {
      const bot = await repo.readAuthPolicy(botAppId);
      if (!bot || bot.ownerOid !== oid || !effectiveBotEnabled(bot)) {
        throw new AuthError('INVALID_TOKEN', 'Bot is unavailable or owned by another user');
      }
    },
  });

  // Portal at /portal
  app.use(
    '/portal',
    buildPortalRouter({
      cfg,
      repo,
      settings,
      adminSettings,
      peerRouting,
      identities,
      users,
      userBotLimits,
      wamSessions,
      onPresenceSettingsChanged: (botAppId) => presence.settingsChanged(botAppId),
      get presenceHistory() { return presenceHistory; },
      onPresenceRetentionChanged: () => { void prunePresence(); },
      onRegistryChange: () => {
        teamsLayer = buildTeamsLayer(repo.listActive(), cfg.tenantId, identities.resolve, readConnectorFallbackEnabled);
        log.info('[boot] TeamsLayer rebuilt', { bots: teamsLayer.adapters.size });
      },
      getConnectionInfo: (botAppId) => getBotConnectionInfo(botAppId),
      kickBot: (botAppId, reason) => kickBot(botAppId, reason),
      pushBotProfile: (botAppId, profile) => pushBotProfile(botAppId, profile),
      listConnectedBotIds: () => listConnectedBotIds(),
      sendCommand: (botAppId, command) => sendBotCommand(botAppId, command),
      ...(peerService ? peerPortalBindings(peerService, cfg.tenantId) : {}),
      syncPeerReceptionEligibility,
    }),
  );

  // Twin local-agent distribution artifacts. Hotpushed by hotpush.ps1 into the
  // WRITABLE overlay (/home/data/public), so they update live without a redeploy
  // — required under WEBSITE_RUN_FROM_PACKAGE where wwwroot is read-only. Each
  // asset resolves overlay-first, then the copy baked into the deploy package.
  // Mounted AFTER /portal so nothing under /portal is shadowed; before the root
  // product page. The code bundle carries no identity/secrets. Distribution
  // routes keep their current access independently of browser-page sign-in.
  //   GET /install.ps1            -> bootstrap (irm .../install.ps1 | iex)
  //   GET /install.sh             -> bootstrap (curl -fsSL .../install.sh | bash)
  //   GET /uninstall.ps1          -> teardown  (irm .../uninstall.ps1 | iex)
  //   GET /install-voice-devagent.ps1 -> DevAgent installer (Windows; needs a local twin-main checkout)
  //   GET /agent/version.json     -> { version, bundle, sha256, size }
  //   GET /agent/<zip>            -> the versioned bundle zip
  {
    mountAgentVersions(app, name => resolvePublicAsset(import.meta.url, `agent/${name}`), cfg.agentDistributionUrl);
    const publicAssetRateLimit = rateLimit({
      windowMs: 60_000,
      limit: 600,
      standardHeaders: true,
      legacyHeaders: false,
      validate: false,
    });
    const serveInstallScript = (name: string) => (_req: ExpressReq, res: ExpressRes) => {
      const f = resolvePublicAsset(import.meta.url, name);
      if (!f) {
        res.status(404).type('text/plain').send(`${name} not published yet`);
        return;
      }
      if (name === 'install.ps1' || name === 'install.sh') {
        const rendered = renderInstallScript(readFileSync(f, 'utf8'), cfg.publicBaseUrl);
        res.set('Cache-Control', 'no-store').type('text/plain; charset=utf-8').send(rendered);
        return;
      }
      res.type('text/plain').sendFile(f);
    };
    app.get('/install.ps1', publicAssetRateLimit, serveInstallScript('install.ps1'));
    app.get('/install.sh', publicAssetRateLimit, serveInstallScript('install.sh'));
    app.get('/uninstall.ps1', publicAssetRateLimit, serveInstallScript('uninstall.ps1'));
    // DevAgent installer (Windows-only; assumes a local twin-main checkout).
    app.get('/install-voice-devagent.ps1', publicAssetRateLimit, serveInstallScript('install-voice-devagent.ps1'));
    // /agent/*: writable overlay (hotpush target) first, then the bundled copy
    // baked into the deploy package. fallthrough:true on the overlay so a miss
    // falls back to the bundled static; the bundled mount is fallthrough:false
    // (404s if neither has it).
    app.use(
      '/agent',
      express.static(join(overlayPublicDir(), 'agent'), { maxAge: '5m', fallthrough: true, index: false }),
    );
    app.use(
      '/agent',
      express.static(join(resolvePublicDir(import.meta.url), 'agent'), {
        maxAge: '5m',
        fallthrough: false,
        index: false,
      }),
    );
    app.get('/favicon.svg', publicAssetRateLimit, serveHandbookFavicon);
  }

  // Reuse the Portal session cookie and its existing sign-in callback.
  const productAuth = buildAuth(cfg);
  app.use(createProductPagesRouter(productAuth.requireSession));

  // Resolve the factory after App Insights patches the HTTP module.
  const httpServer = http.createServer(app);

  const io = new SocketIOServer(httpServer, {
    maxHttpBufferSize: 4 * 1024 * 1024,
    pingInterval: 25_000,
    pingTimeout: 20_000,
  });

  wamSessions.mount(app);
  mountRelayNotFound(app);

  mountTwinNamespace(io.of('/twin'), {
    tenantId: cfg.tenantId,
    audience: cfg.appRegClientId,
    requiredScope: cfg.twinScope,
    wamOidcEnabled: cfg.wamOidcEnabled,
    wamSessions,
    joseVerifier,
    readTeamsManifestTemplate: () => adminSettings.readTeamsManifestTemplate(),
    getLayer: () => teamsLayer,
    getOfflineAutoReply: () => adminSettings.getOfflineAutoReply(),
    repo,
    connections,
    onConnectionChanged: (botAppId, connected, connectionId, baseline) => presence.observe(botAppId, connected, connectionId, baseline),
    peerService,
    readNetworkUsers: () => settings.get().networkUsers,
  });

  messageStats.start();

  // Sweep stale buffer entries.
  const sweepHandle = setInterval(() => {
    const swept = sweepBuffer();
    if (swept > 0) log.info('[buffer] swept', { count: swept });
  }, 30_000);
  sweepHandle.unref();

  const refsRetryHandle = setInterval(() => {
    void retryPendingRefs()
      .then(({ attempted, failed }) => {
        if (attempted > 0) log.info('[refs] retried pending writes', { attempted, failed });
      })
      .catch((err) => log.warn('[refs] retry failed', { err: (err as Error).message }));
  }, 60_000);
  refsRetryHandle.unref();

  httpServer.listen(cfg.port, () => {
    log.info('[boot] listening', { port: cfg.port, bots: teamsLayer.adapters.size });
  });

  process.on('SIGTERM', () => {
    messageStats.stop();
    presenceStopping = true;
    clearInterval(presencePruneTimer);
    if (pruneFollowup) clearTimeout(pruneFollowup);
    if (presenceInitRetry) clearTimeout(presenceInitRetry);
    presence.stop();
    log.info('[boot] SIGTERM');
    flushTelemetry();
    for (const botState of state.bots.values()) {
      if (botState.socket?.connected) {
        botState.socket.emit('kick', { type: 'kick', reason: 'SHUTDOWN' });
        botState.socket.disconnect(true);
      }
    }
    io.close();
    httpServer.close(() => process.exit(0));
    setTimeout(() => process.exit(1), 5000).unref();
  });
}

main().catch((err) => {
  log.error('[boot] fatal', { err: (err as Error).message, stack: (err as Error).stack });
  process.exit(1);
});
