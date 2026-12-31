// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// /portal/* routes: bots list, register, detail, deprovision, teams-zip.
//
// Calls into AzureOps to provision/deprovision real Azure resources.
// On register/deprovision, also signals the relay to rebuild its TeamsLayer
// (so the new bot's audience is accepted on /api/messages immediately).

import { Router } from 'express';
import express from 'express';
import { rateLimit } from 'express-rate-limit';
import multer from 'multer';
import { createHash, randomUUID } from 'node:crypto';

import type { AppConfig } from '../config.js';
import { classifyAgentVersion, compareAgentVersions, parseAgentVersion } from '../agent-versions.js';
import { log } from '../shared/log.js';
import { networkDiagnostics } from '../shared/network-diagnostics.js';
import { peerReadScope, type PeerReadScope } from '../peer/read-scope.js';
import {
  BOT_DISPLAY_NAME_MAX_LENGTH,
  BotRevisionConflictError,
  BotsRepo,
  effectiveBotEnabled,
  normalizeBotDisplayName,
  type BotRecord,
} from '../registry/bots-repo.js';
import { type SettingsStore, matchesCreatorEntry, isValidCreatorEntry } from '../registry/settings.js';
import {
  AdminSettingsConflictError,
  AdminSettingsValidationError,
  BOT_OFFLINE_AUTO_REPLY_MAX_LENGTH,
  normalizeBotOfflineAutoReply,
  normalizeCspReportUri,
  normalizePeerMessageRateLimitPerHour,
  normalizePresenceRetention,
  normalizeStrongCspMode,
  type AdminSettings,
  type AdminSettingsInput,
  type AdminSettingsStore,
} from './admin-settings.js';
import { PresenceHistoryCursorError, type PresenceHistoryStore } from '../registry/presence-history.js';
import type { UsersRepo } from '../registry/users.js';
import {
  USER_BOT_LIMIT_MAX,
  USER_BOT_LIMIT_MIN,
  UserBotLimitValidationError,
  normalizeUserBotLimitKey,
  normalizeUserBotLimitValue,
  type UserBotLimitRow,
  type UserBotLimitsStore,
} from '../registry/user-bot-limits.js';
import { AzureOps, IdentityBindingAccessError, uamiNameFor, azureBotNameFor } from './azure-ops.js';
import type { IdentityManager } from '../identity/manager.js';
import { identityRouter, identityFormBody } from '../identity/routes.js';
import { buildAuth, isAdmin, canCreate, userRole, type PortalSession } from './auth.js';
import { needsFollowUp, readChecklist, retirementForm, retirementSummary } from './retirement.js';
import type { WamSessions } from '../relay/wam-session.js';
import {
  renderBotsList,
  renderPeerJoinPage,
  renderRegisterOnboarding,
  shell,
  renderRegisterForm,
  renderBotEditForm,
  renderZipConfirmPage,
  renderBotDetail,
  renderErrorPage,
  renderAccessDenied,
  renderAdminCreators,
  renderAdminAdmins,
  renderAdminSettings,
  renderUsersList,
  renderAdminBots,
  type FleetConnectionInfo,
  type AdminColumnFacet,
  type AdminListView,
  type UserListRow,
  type UserPatternRow,
  type PeerMembershipView,
} from './pages.js';
import type {
  PeerCapabilityCardRecord,
  PeerDirectoryEntry,
} from '../peer/types.js';
import {
  PeerRoutingConflictError,
  PeerRoutingValidationError,
  type PeerRoutingConfig,
  type PeerRoutingStore,
  type PeerServiceKey,
} from '../peer/routing-store.js';
import { handbookBody, handbookRoute, loadHandbook, loadHandbookAsset, serveHandbookJson } from './handbook.js';
import { normalizeRoutingUserOid, normalizeRoutingUpn, openRoutingStore, type RoutingStore } from './routing-store.js';
import { createPortalRouting } from './routing.js';
import { registerRoutingAdminRoutes, routingFormBody } from './routing-admin.js';
import { getInstanceId, isTestEnvironment } from '../shared/instance-config.js';
import { renderPortalNetwork, type PortalNetworkBot, type PortalNetworkScope } from './network-page.js';
import { buildTeamsZip, bumpManifestVersion } from './teams-zip.js';
import type { BotProfileSyncPayload } from '../relay/state.js';
import { parseTopicFilterQuery, type BotEventBus } from '../relay/bot-events.js';
import { registerManifestEditor } from './manifest-editor.js';
import { normalizeTeamsManifestTemplate, ManifestTemplateValidationError } from './teams-manifest-template.js';
import { resolveTeamsIcon } from './bot-icon.js';
import { zipContentDisposition } from './zip-filename.js';
import { normalizeCapabilityCard } from '../registry/capability-card.js';
import { join } from 'node:path';
import { existsSync, readFileSync } from 'node:fs';
import { resolvePublicAsset, resolvePublicDir } from '../shared/public-dir.js';
import {
  TEAMS_ICON_MAX_CONCURRENT_UPLOADS,
  TEAMS_ICON_UPLOAD_MAX_BYTES,
  TeamsIconBusyError,
  processTeamsIcon,
} from '../shared/teams-icon.js';

// Busboy (multer 2.x) emits LIMIT_FILE_SIZE when bytes > fileSize:
// exactly 8 MiB reaches the canonical processor; 8 MiB + 1 does not.
const upload = multer({
  storage: multer.memoryStorage(),
  limits: {
    fileSize: TEAMS_ICON_UPLOAD_MAX_BYTES,
    files: 2,
    fields: 20,
    parts: 22,
    fieldNameSize: 100,
    fieldSize: 64 * 1024,
  },
});
const RELEASE_ICON_UPLOAD = Symbol('releaseIconUpload');
type IconUploadRequest = import('express').Request & { [RELEASE_ICON_UPLOAD]?: () => void };

function releaseIconUpload(req: import('express').Request): void {
  (req as IconUploadRequest)[RELEASE_ICON_UPLOAD]?.();
}

export interface AgentReleaseVersions {
  stable: string | null;
  preview: string | null;
}

/**
 * Read the latest published Stable and Preview agent versions from the selected
 * distribution (`version.json` / `prerelease.json`, or `/api/agent/versions` on
 * a shared distribution host). Cached for a short TTL so we don't stat/fetch on
 * every page render. Missing or unreadable pointers resolve to null independently.
 */
let _latestVerCache: { value: AgentReleaseVersions; at: number; source?: string } | null = null;
const LATEST_VER_TTL_MS = 30_000;

function readLocalAgentVersionFile(name: 'version.json' | 'prerelease.json'): string | null {
  try {
    // Prefer the writable overlay (hotpush target) then the bundled copy.
    const f = resolvePublicAsset(import.meta.url, 'agent', name);
    if (!f) return null;
    const parsed = JSON.parse(readFileSync(f, 'utf8')) as { version?: unknown };
    return parseAgentVersion(parsed?.version);
  } catch (err) {
    log.warn('[portal] local agent version unavailable', { file: name, err: (err as Error).message });
    return null;
  }
}

export async function readAgentReleaseVersions(
  source?: string,
  opts?: { bypassCache?: boolean },
): Promise<AgentReleaseVersions> {
  const now = Date.now();
  if (!opts?.bypassCache && _latestVerCache && _latestVerCache.source === source && now - _latestVerCache.at < LATEST_VER_TTL_MS) {
    return _latestVerCache.value;
  }
  let value: AgentReleaseVersions = { stable: null, preview: null };
  try {
    if (source) {
      const response = await fetch(`${source}/api/agent/versions`, { signal: AbortSignal.timeout(5000), cache: 'no-store' });
      if (response.status === 404) {
        // Fallback for older shared distribution hosts that only serve /agent/version.json.
        const legacy = await fetch(`${source}/agent/version.json`, { signal: AbortSignal.timeout(5000), cache: 'no-store' });
        if (!legacy.ok) throw new Error(`Agent version metadata: HTTP ${legacy.status}`);
        const parsed = (await legacy.json()) as { version?: unknown };
        const stable = parseAgentVersion(parsed?.version);
        if (!stable) throw new Error('Invalid published agent version');
        value = { stable, preview: null };
      } else {
        if (!response.ok) throw new Error(`Agent version catalog: HTTP ${response.status}`);
        const parsed = (await response.json()) as {
          stable?: { version?: unknown } | null;
          preview?: { version?: unknown } | null;
        };
        value = {
          stable: parseAgentVersion(parsed?.stable?.version),
          preview: parseAgentVersion(parsed?.preview?.version),
        };
      }
    } else {
      value = {
        stable: readLocalAgentVersionFile('version.json'),
        preview: readLocalAgentVersionFile('prerelease.json'),
      };
    }
  } catch (err) {
    log.warn('[portal] latest agent version unavailable', { source: source ?? 'local', err: (err as Error).message });
    value = { stable: null, preview: null };
  }
  _latestVerCache = { value, at: now, source };
  return value;
}

/** Read-only probe of a single bot's WS connection state. Injected by the relay. */
export type ConnectionProbe = (botAppId: string) => FleetConnectionInfo;

/** Force-disconnect a connected bot. Returns true if a connection was kicked. */
export type KickBot = (botAppId: string, reason: string) => boolean;

/** Send an out-of-band control command to a connected bot (portal Update button).
 *  Returns true if a live WS connection received the emit. */
export type SendCommand = (botAppId: string, command: 'update') => boolean;

function registrationBotLimit(): number {
  return isTestEnvironment() ? 100 : 10;
}

function botLimitReachedMessage(limit: number): string {
  if (limit === 0) {
    return 'Bot registration is disabled for your account (limit: 0 bots). Contact a Portal administrator to request access.';
  }
  return `Soft cap reached (${limit} bots per user). Deprovision one first.`;
}

export interface PortalDeps {
  authFactory?: typeof buildAuth;
  azureOperations?: Pick<AzureOps,
    'createUami' | 'assignIdentityToThisWebApp' | 'createAzureBot' | 'enableTeamsChannel'
    | 'refreshUamiActivityWithRetry' | 'deleteAzureBot' | 'deleteUami'
    | 'unassignIdentityFromThisWebApp' | 'refreshUamiActivity'> & Partial<Pick<AzureOps, 'updateAzureBot'>>;
  cfg: AppConfig;
  repo: BotsRepo;
  settings: SettingsStore;
  adminSettings: AdminSettingsStore;
  peerRouting?: PeerRoutingStore;
  users: UsersRepo;
  userBotLimits?: UserBotLimitsStore;
  /** Called after register/deprovision so the relay rebuilds connections + adapters. */
  onRegistryChange: () => void;
  /** Cancel/reconcile pending presence notifications after a durable settings write. */
  onPresenceSettingsChanged?: (botAppId?: string) => void;
  onPresenceRetentionChanged?: () => void;
  presenceHistory?: PresenceHistoryStore;
  /** Look up WS connection state for the admin fleet view. */
  getConnectionInfo: ConnectionProbe;
  /** Admin "Kick" button — terminates the bot's WS connection. */
  kickBot: KickBot;
  /** Push updated bot display name & color icon to a live connected agent. */
  pushBotProfile?: (botAppId: string, profile: BotProfileSyncPayload) => boolean;
  /** List currently connected botAppIds (used to broadcast manifest version updates). */
  listConnectedBotIds?: () => string[];
  /** Owner "Update" button — pushes an update+restart command to the bot's WS. */
  sendCommand: SendCommand;
  /** Optional WAM session verifier for local-agent Bearer calls on bot-scoped routes. */
  wamSessions?: Pick<WamSessions, 'authorizeBearer'>;
  /** Owner-only Peer membership read; central service enforces relay bot ownership. */
  readPeerMemberships?: (botAppId: string, serviceKey?: PeerServiceKey) => Promise<PeerMembershipView[]>;
  /** Scoped published-card directory; source ownership and current participation are rechecked. */
  readPeerDirectory?: (
    botAppId: string,
    scopeId: string,
    serviceKey?: PeerServiceKey,
    includePresence?: boolean,
  ) => Promise<PeerDirectoryEntry[]>;
  /** Owner card authority lives at Peer; Relay only authenticates and proxies. */
  readPeerCapabilityCard?: (botAppId: string, serviceKey?: PeerServiceKey) => Promise<PeerCapabilityCardRecord | undefined>;
  readPeerReception?: (botAppId: string, serviceKey?: PeerServiceKey) => Promise<boolean>;
  writePeerReception?: (botAppId: string, enabled: boolean, serviceKey?: PeerServiceKey) => Promise<boolean>;
  /** One-time auto-enable for all locally-owned bots whose owners match Network eligibility. */
  syncPeerReceptionEligibility?: () => Promise<{ enabled: number; failed: number }>;
  writePeerCapabilityCard?: (
    botAppId: string,
    input: {
      expectedVersion: number;
      capabilities: string[];
      interests: string[];
      availability: PeerCapabilityCardRecord['availability'];
      published: boolean;
    },
    serviceKey?: PeerServiceKey,
  ) => Promise<PeerCapabilityCardRecord>;
  /** Shared exact-scope display-name authority lives at Peer. */
  writePeerScopeDisplayName?: (
    botAppId: string,
    scopeId: string,
    displayName: string,
    serviceKey?: PeerServiceKey,
  ) => Promise<{ scopeId: string; displayName: string; updatedAt: string }>;
  /** Injectable store for focused routing tests; cloud uses the shared tables. */
  routingStore?: RoutingStore;
  /** Optional generic owner-scoped SSE event bus (presence + ephemeral bot topics). */
  botEvents?: BotEventBus;
  instanceId?: string;
  identities?: IdentityManager;
}

export function buildPortalRouter(deps: PortalDeps): Router {
  const {
    cfg, repo, settings, users, onRegistryChange, getConnectionInfo, kickBot, sendCommand,
    adminSettings,
  } = deps;
  const azure = deps.azureOperations ?? new AzureOps(cfg);
  // Per-relay process: completed requests are replayable for one hour.
  // ponytail: multi-worker deployments need a shared durable operation store.
  type Registration = {
    id: string; ownerOid: string; startedAt: number; finishedAt?: number;
    status: 'running' | 'succeeded' | 'failed'; redirect?: string; error?: string;
  };
  const registrations = new Map<string, Registration>();
  const registrationKey = (oid: string, id: string) => `${oid}:${id}`;
  const isAdminNow = (s: PortalSession): boolean => isAdmin(s, cfg, settings.get().dbAdmins);
  const routingStore = deps.routingStore ?? openRoutingStore(cfg);
  const instanceId = deps.instanceId ?? getInstanceId();
  const portalRouting = createPortalRouting(routingStore, { publicBaseUrl: cfg.publicBaseUrl, instanceId }, isAdminNow);
  const WAM_BOT_ROUTE_RE = /^\/bots\/([^/]+)\/(?:appearance|edit|icon\/(?:color|outline)|teams-zip)$/i;
  const WAM_PRESET_ICON_RE = /^\/preset-icons\/[^/]+\/[^/]+$/i;
  const WAM_GUIDES_RE = /^\/guides(?:\/[^/]+)?$/i;
  const auth = (deps.authFactory ?? buildAuth)(cfg, {
    verifyWamSession: deps.wamSessions
      ? async (token, req) => {
          const botMatch = WAM_BOT_ROUTE_RE.exec(req.path);
          let expectedBotAppId: string | undefined;
          if (botMatch) {
            try { expectedBotAppId = decodeURIComponent(botMatch[1]); } catch { return null; }
          } else if (!(req.method === 'GET' && (WAM_PRESET_ICON_RE.test(req.path) || WAM_GUIDES_RE.test(req.path)))) {
            return null;
          }
          const verified = await deps.wamSessions!.authorizeBearer(token, expectedBotAppId);
          const bot = repo.getByBotAppId(verified.botAppId);
          const upn = bot?.ownerUpn ?? 'unknown';
          const name = bot?.ownerDisplayName || upn;
          return { oid: verified.oid, upn, name, exp: verified.expiresAt };
        }
      : undefined,
    onSignIn: (sess) => {
      // Track every successful sign-in so admins see the full portal user list.
      users.upsertSignIn({ oid: sess.oid, upn: sess.upn, name: sess.name })
        .catch((err) => log.warn('[portal] upsertSignIn failed', { err: (err as Error).message }));
      // Also re-stamp any bot rows owned by this user with the fresh AAD
      // display name / UPN. The bot row's ownerDisplayName is captured at
      // create time and would otherwise drift forever (and any out-of-band
      // edit to that field would persist). Fire-and-forget — caching means
      // the in-process listAll() picks up the change immediately.
      repo.refreshOwnerOnSignIn(sess.oid, sess.upn, sess.name)
        .catch((err) => log.warn('[portal] refreshOwnerOnSignIn failed', { err: (err as Error).message }));
    },
  });

  // Convenience: check `canCreate` against the *current* settings (re-reads on
  // every call so admin edits take effect immediately without a process
  // restart).
  const allowedNow = (): readonly string[] => settings.get().allowedCreators;
  const networkUsersNow = (): readonly string[] => settings.get().networkUsers ?? [];
  const dbAdminsNow = (): readonly string[] => settings.get().dbAdmins;
  const sessionCanCreate = (s: PortalSession): boolean =>
    canCreate(s, cfg, allowedNow(), matchesCreatorEntry);
  const roleOf = (s: PortalSession) => userRole(s, cfg, allowedNow(), dbAdminsNow());
  const peerEnabled = cfg.peerEnabled === true;
  const networkEligible = (s: PortalSession): boolean =>
    peerEnabled && networkUsersNow().some((entry) => matchesCreatorEntry(entry, s.upn, s.oid));
  const showNetwork = (s: PortalSession, optIn?: boolean): boolean =>
    peerEnabled && ((optIn ?? adminSettings?.getCached?.()?.peerSelfEnrollmentEnabled ?? true) || networkEligible(s));
  const ownerWorkspace = (s: PortalSession, res: express.Response) => ({
    bots: (repo.listByOwnerOid ? repo.listByOwnerOid(s.oid) : []).map(bot => ({ bot, connection: getConnectionInfo(bot.botAppId) })),
    canCreate: sessionCanCreate(s),
    showNetwork: showNetwork(s, res.locals.peerOptIn),
  });
  const errArgs = (s: PortalSession) => ({ role: roleOf(s), isAdmin: isAdminNow(s) });
  const effectiveBotLimitForSession = async (s: PortalSession): Promise<number> => {
    const defaultLimit = registrationBotLimit();
    if (!deps.userBotLimits) return defaultLimit;
    const { override } = await deps.userBotLimits.resolveForUser({ oid: s.oid, upn: s.upn });
    return override ? override.limit : defaultLimit;
  };
  const scalar = (raw: unknown): unknown => Array.isArray(raw) ? raw[raw.length - 1] : raw;
  const presenceEnabledValue = (raw: unknown): boolean | null => {
    const value = scalar(raw);
    if (value === true || value === 'on') return true;
    if (value === false || value === 'off') return false;
    return null;
  };

  const router = Router();
  const networkRequests = new WeakMap<express.Request, {
    requestId: string;
    started: number;
    phaseStarted: number;
    phase: string;
    phases: Record<string, number>;
    finished: boolean;
  }>();
  const networkPhase = (req: express.Request, nextPhase: string, fields: Record<string, unknown> = {}): void => {
    const timing = networkRequests.get(req);
    if (!timing || timing.finished) return;
    const now = performance.now();
    const durationMs = Math.round(now - timing.phaseStarted);
    timing.phases[timing.phase] = durationMs;
    if (process.env.TWIN_LOG_DEBUG === '1') {
      log.debug('[portal] network phase completed', {
        event: 'portal.network.phase.completed', requestId: timing.requestId,
        phase: timing.phase, durationMs, elapsedMs: Math.round(now - timing.started), ...fields,
      });
    }
    timing.phase = nextPhase;
    timing.phaseStarted = now;
  };
  router.use((req, res, next) => {
    if (req.method !== 'GET' || req.path !== '/' || scalar(req.query.tab) !== 'network') {
      next();
      return;
    }
    const started = performance.now();
    const phases: Record<string, number> = {};
    const timing = {
      requestId: randomUUID(), started, phaseStarted: started, phase: 'authentication',
      phases, finished: false,
    };
    const reads: PeerReadScope = { active: true, routing: new Map(), metadata: new Map() };
    networkRequests.set(req, timing);
    res.setHeader('x-twin-network-request-id', timing.requestId);
    if (process.env.TWIN_LOG_DEBUG === '1') {
      log.debug('[portal] network request started', {
        event: 'portal.network.request.started', requestId: timing.requestId, diagnosticVersion: 1,
        hasCookie: Boolean(req.headers.cookie), hasAuthorization: Boolean(req.headers.authorization),
      });
    }
    const finish = (): void => {
      if (timing.finished) return;
      const now = performance.now();
      timing.phases[timing.phase] = Math.round(now - timing.phaseStarted);
      timing.finished = true;
      reads.active = false;
      reads.routing.clear();
      reads.metadata.clear();
      log.info('[portal] network request completed', {
        event: 'portal.network.request.completed', requestId: timing.requestId, diagnosticVersion: 1,
        statusCode: res.statusCode, outcome: res.writableFinished ? 'finished' : 'aborted',
        durationMs: Math.round(now - timing.started), phases: timing.phases,
      });
    };
    res.once('finish', finish);
    res.once('close', finish);
    peerReadScope.run(reads, () => networkDiagnostics.run(timing, next));
  });
  let activeIconUploads = 0;
  // Serialize appearance edits per bot so concurrent Azure GET/PATCH + registry
  // writes never interleave or roll back over a committed sibling edit.
  const appearanceEditQueues = new Map<string, Promise<void>>();
  const serializeAppearanceEdit = <T>(botAppId: string, work: () => Promise<T>): Promise<T> => {
    const prior = appearanceEditQueues.get(botAppId) ?? Promise.resolve();
    const result = prior.then(work, work);
    const tail = result.then(() => undefined, () => undefined);
    appearanceEditQueues.set(botAppId, tail);
    void tail.finally(() => {
      if (appearanceEditQueues.get(botAppId) === tail) appearanceEditQueues.delete(botAppId);
    });
    return result;
  };
  const limitIconUpload: import('express').RequestHandler = (req, res, next) => {
    if (activeIconUploads >= TEAMS_ICON_MAX_CONCURRENT_UPLOADS) {
      const session = (req as { session?: PortalSession }).session!;
      const editMatch = /^\/bots\/([^/]+)\/edit$/.exec(req.path);
      if (editMatch) {
        if ((req.get('accept') || '').includes('application/json')) {
          res.status(503).json({ error: 'Image processing is busy. Please try again in a moment.' });
          return;
        }
        const bot = repo.getByBotAppId(decodeURIComponent(editMatch[1]));
        if (bot && canManage(session, bot, cfg, dbAdminsNow())) {
          res.status(503).send(renderBotEditForm({
            session,
            bot,
            role: roleOf(session),
            isAdmin: isAdminNow(session),
            presets: presetManifest,
            error: 'Image processing is busy. Please try again in a moment.',
          }));
          return;
        }
        res.status(503).send(renderErrorPage({
          session,
          status: 503,
          message: 'Image processing is busy. Please try again in a moment.',
          ...errArgs(session),
        }));
        return;
      }
      res.status(503).send(renderRegisterForm({
        session,
        role: roleOf(session),
        publicBaseUrl: cfg.publicBaseUrl,
        azureResourceGroup: cfg.azureResourceGroup,
        presets: presetManifest,
        error: 'Image processing is busy. Please try again in a moment.',
      }));
      return;
    }
    activeIconUploads += 1;
    let released = false;
    const release = (): void => {
      if (released) return;
      released = true;
      activeIconUploads -= 1;
    };
    (req as IconUploadRequest)[RELEASE_ICON_UPLOAD] = release;
    res.once('finish', release);
    res.once('close', release);
    next();
  };
  auth.mountAuthRoutes(router);

  // Coarse rate limit before session validation; key by credential hash so
  // users behind a shared corporate NAT do not share one bucket, while
  // unauthenticated traffic falls back to IP. Stricter per-owner mutation
  // (60/min) and Network render (20/min) limits remain below.
  const portalRateKey = (req: express.Request): string => {
    const cred = req.headers.authorization ?? req.headers.cookie;
    if (cred) return createHash('sha256').update(cred).digest('base64url').slice(0, 22);
    return req.ip ?? 'unknown';
  };
  const portalRateLimit = rateLimit({
    windowMs: 60_000,
    limit: 600,
    standardHeaders: true,
    legacyHeaders: false,
    validate: false,
    skip: (req) => req.method === 'GET' && /^\/preset-icons\//.test(req.path),
    keyGenerator: portalRateKey,
  });
  const presetIconRateLimit = rateLimit({
    windowMs: 60_000,
    limit: 3000,
    standardHeaders: true,
    legacyHeaders: false,
    validate: false,
    keyGenerator: portalRateKey,
  });
  router.use(portalRateLimit);

  // All /portal routes below require sign-in.
  router.use(auth.requireSession);
  // Retain narrower owning-route limits before the shared CSRF form decoder.
  // Reuse the parsers, rather than consuming a larger body before they can run.
  router.use('/admin/routing', routingFormBody);
  if (deps.identities) router.use('/admin/identity', identityFormBody);
  const scopeNameFormBody = express.urlencoded({ extended: false, limit: '4kb' });
  router.post('/network/scopes/display-name', scopeNameFormBody);
  // Cloud Portal cookies and embedded Teams writes must prove same-origin.
  // Auth routes above retain their own OIDC/logout/grant checks.
  router.use(auth.requireCsrf);
  router.get('/api/bots', (req, res) => {
    const session = (req as express.Request & { session?: PortalSession }).session!;
    const rawOffset = req.query.offset;
    const offset = rawOffset === undefined ? 0 : Number(rawOffset);
    if (!Number.isInteger(offset) || offset < 0) {
      res.status(400).json({ error: 'INVALID_OFFSET' });
      return;
    }
    const rows = (repo.listByOwnerOid ? repo.listByOwnerOid(session.oid) : [])
      .slice()
      .sort((a, b) => a.botAppId.localeCompare(b.botAppId));
    res.setHeader('Cache-Control', 'no-store');
    res.json({
      bots: rows.slice(offset, offset + 100).map((bot) => {
        const connection = getConnectionInfo(bot.botAppId);
        return {
          botAppId: bot.botAppId,
          displayName: bot.displayName,
          online: connection.connected,
          connectedSince: connection.connected ? connection.connectedSince ?? null : null,
          lastSeenAt: connection.lastSeenAt ?? null,
          createdAt: bot.createdAt,
          agentVersion: connection.agentVersion ?? null,
          machineName: connection.machineName ?? null,
        };
      }),
      nextOffset: offset + 100 < rows.length ? offset + 100 : null,
    });
  });
  if (deps.botEvents) {
    const botEvents = deps.botEvents;
    router.get('/api/events', (req, res) => {
      const session = (req as express.Request & { session?: PortalSession }).session!;
      const topicFilter = parseTopicFilterQuery(req.query.topics);
      const rows = (repo.listByOwnerOid ? repo.listByOwnerOid(session.oid) : [])
        .slice()
        .sort((a, b) => a.botAppId.localeCompare(b.botAppId));
      const baseUrl = cfg.publicBaseUrl.replace(/\/$/, '');
      const snapshot = {
        bots: rows.map((bot) => {
          const connection = getConnectionInfo(bot.botAppId);
          return {
            botAppId: bot.botAppId,
            displayName: bot.displayName,
            portalUrl: `${baseUrl}/portal/bots/${encodeURIComponent(bot.botAppId)}`,
            presence: {
              online: connection.connected,
              connectedSince: connection.connected ? connection.connectedSince ?? null : null,
              agentVersion: connection.agentVersion ?? null,
              machineName: connection.machineName ?? null,
              devBoxUniqueId: null,
              devTunnel: {
                status: 'unavailable' as const,
                url: null,
                tunnelId: null,
              },
            },
            topics: botEvents.getBotTopics(bot.botAppId, topicFilter),
          };
        }),
        ts: Date.now(),
      };
      botEvents.subscribe(session.oid, res, snapshot, {
        topics: topicFilter,
        expiresAt: session.exp,
      });
    });
  }
  // Fixed one-minute windows, independent for writes and expensive Network renders.
  // ponytail: per-worker memory only; use shared admission if an aggregate quota is required.
  const ownerRateLimit = (bucket: string, limit: number): express.RequestHandler => {
    const counts = new Map<string, number>();
    let resetAt = 0;
    return (req, res, next) => {
      const now = Date.now();
      if (now >= resetAt) {
        counts.clear();
        resetAt = now + 60_000;
      }
      const session = (req as { session?: PortalSession }).session!;
      const count = counts.get(session.oid) ?? 0;
      // Do not evict active owners to admit new keys: that would reset their quota.
      if (count >= limit || (!counts.has(session.oid) && counts.size >= 10_000)) {
        const retryAfter = Math.max(1, Math.ceil((resetAt - now) / 1000));
        const message = `Too many Portal requests. Retry after ${retryAfter} seconds.`;
        log.warn('[portal] request rate limited', { bucket, ownerOid: session.oid, retryAfter });
        res.set({ 'Retry-After': String(retryAfter), 'Cache-Control': 'private, no-store' });
        if (req.accepts(['json', 'html']) === 'html') {
          res.status(429).send(renderErrorPage({ session, status: 429, message, ...errArgs(session) }));
        } else {
          res.status(429).json({ error: message });
        }
        return;
      }
      counts.set(session.oid, count + 1);
      next();
    };
  };
  const limitMutations = ownerRateLimit('mutation', 60);
  const limitNetwork = ownerRateLimit('network', 20);
  router.use((req, res, next) => {
    if (/^\/agent(?:\/|$)/i.test(req.path)) return next();
    if (!['GET', 'HEAD', 'OPTIONS'].includes(req.method)) return limitMutations(req, res, next);
    next();
  });
  router.use((req, _res, next) => {
    networkPhase(req, 'routing');
    next();
  });
  if (deps.identities) router.use('/admin/identity', (req, res, next) => {
    if (!isAdminNow((req as { session?: PortalSession }).session!)) {
      res.status(403).json({ error: 'Admin only' });
      return;
    }
    next();
  }, identityRouter(deps.identities, showNetwork));
  registerRoutingAdminRoutes(router, { store: routingStore, isAdmin: isAdminNow, showNetwork, instanceId, users, routePage: portalRouting.page });

  // Preset icon library used by the register form. Static files only; the
  // picker grid loads <slug>/color-thumb.png, and on submit the form sends just
  // the chosen slug — the server reads the pre-rendered <slug>/color-192.png and
  // <slug>/outline-32.png from disk (see teams-zip.ts).
  //
  // Files are committed under twin-relay/public/preset-icons/ and refreshed
  // by `node scripts/fetch-preset-icons.mjs` (full Fluent Emoji set, MIT).
  //
  // Path resolution goes through resolvePublicDir (bundle/tsc/dev layouts).
  const publicBase = resolvePublicDir(import.meta.url);
  const presetDir = join(publicBase, 'preset-icons');
  // Shared files contain no user data; override /portal's default no-store with explicit public caching
  // so express.static's skipped Cache-Control (already set by http.ts) does not leave thumbnails uncached.
  const staticCacheHeaders = (maxAgeSeconds: number) => (res: express.Response): void => {
    res.setHeader('Cache-Control', `public, max-age=${maxAgeSeconds}`);
  };
  const publicAssetHeaders = staticCacheHeaders(86_400);
  router.use('/preset-icons', presetIconRateLimit, express.static(presetDir, { maxAge: '1d', fallthrough: false, setHeaders: publicAssetHeaders }));

  // Static media (demo videos, screenshots) referenced from bot-detail pages.
  // Same dev/dist path resolution as preset-icons above. Files committed under
  // twin-relay/public/media/.
  const mediaDir = join(publicBase, 'media');
  router.use('/media', express.static(mediaDir, { maxAge: '1d', fallthrough: false, setHeaders: publicAssetHeaders }));
  const guidanceAssetsDir = join(publicBase, 'portal', 'guidance');
  router.use('/guidance-assets', express.static(guidanceAssetsDir, { maxAge: '1d', fallthrough: false, setHeaders: publicAssetHeaders }));

  // Load the preset manifest once at boot — render passes it to the form so
  // the SSR HTML can carry the thumbnail list (no extra round-trip).
  let presetManifest: Array<{ slug: string; label: string; emoji: string; featured?: boolean; group?: string }> = [];
  try {
    const manifestPath = join(presetDir, 'manifest.json');
    if (existsSync(manifestPath)) {
      presetManifest = JSON.parse(readFileSync(manifestPath, 'utf8'));
      log.info('[portal] preset icons loaded', { count: presetManifest.length, dir: presetDir });
    } else {
      log.warn('[portal] preset manifest missing', { manifestPath });
    }
  } catch (err) {
    log.warn('[portal] preset manifest read failed', { err: (err as Error).message });
  }

  const optInPaths = new Set(['/', '/register', '/peer/join', '/creators/join', '/preview/viewer']);
  router.use(async (req, res, next) => {
    if (!optInPaths.has(req.path)) { next(); return; }
    try {
      const current = await adminSettings.reload(req.method !== 'GET');
      res.locals.creatorOptIn = current.creatorSelfEnrollmentEnabled ?? cfg.creatorSelfEnrollmentEnabled ?? false;
      res.locals.peerOptIn = current.peerSelfEnrollmentEnabled ?? true;
      next();
    } catch (err) {
      log.warn('[portal] self-enrollment settings unavailable', { err: String(err) });
      res.status(503).send('Enrollment settings are temporarily unavailable. Please retry.');
    }
  });
  router.get('/creators/join', portalRouting.page, (req, res) => {
    if (!res.locals.creatorOptIn) { res.sendStatus(404); return; }
    res.set('Cache-Control', 'private, no-store').redirect(302, '/portal');
  });
  router.post('/creators/join', express.urlencoded({ extended: false }), async (req, res) => {
    if (!res.locals.creatorOptIn) { res.sendStatus(404); return; }
    const session = (req as { session?: PortalSession }).session!;
    res.set('Cache-Control', 'private, no-store');
    if (req.get('origin') !== new URL(cfg.publicBaseUrl).origin || !GUID_RE.test(session.oid)) {
      res.status(403).send('A signed-in, same-origin submission is required.');
      return;
    }
    if (req.body?.consent !== 'yes') {
      res.status(400).send('Confirm Creator access before continuing.');
      return;
    }
    if (!/^[^@\s*]+@[^@\s*]+$/.test(session.upn)) {
      res.status(400).send('A valid signed-in UPN is required.');
      return;
    }
    if (!sessionCanCreate(session)) await settings.addAllowedCreators([session.upn]);
    res.redirect(303, req.body?.from === 'register' ? '/portal/register' : req.body?.from === 'network' && peerEnabled ? '/portal/peer/join' : '/portal');
  });
  router.get('/peer/join', portalRouting.page, (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    if (!peerEnabled) {
      res.status(404).set('Cache-Control', 'private, no-store').send(renderErrorPage({
        session, status: 404, message: 'Twin Peer Network is not enabled on this Portal.', ...errArgs(session),
      }));
      return;
    }
    res.set('Cache-Control', 'private, no-store').send(renderPeerJoinPage({
      session, ...errArgs(session), eligible: networkEligible(session), canJoin: sessionCanCreate(session), creatorOptIn: res.locals.creatorOptIn, peerOptIn: res.locals.peerOptIn,
    }));
  });
  router.post('/peer/join', express.urlencoded({ extended: false }), async (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    res.set('Cache-Control', 'private, no-store');
    if (!peerEnabled) { res.sendStatus(404); return; }
    if (!res.locals.peerOptIn) { res.sendStatus(403); return; }
    if (req.get('origin') !== new URL(cfg.publicBaseUrl).origin) {
      res.status(403).send('A same-origin submission is required.');
      return;
    }
    if (!sessionCanCreate(session)) {
      res.status(403).send(renderPeerJoinPage({
        session, ...errArgs(session), eligible: networkEligible(session), canJoin: false, creatorOptIn: res.locals.creatorOptIn, peerOptIn: res.locals.peerOptIn,
        message: 'Creator access is required to join. No enrollment changes were made.',
      }));
      return;
    }
    if (req.body?.consent !== 'yes') {
      res.status(400).send(renderPeerJoinPage({
        session, ...errArgs(session), eligible: networkEligible(session), canJoin: true, message: 'Please acknowledge the effects before joining.',
      }));
      return;
    }
    try {
      await settings.addNetworkUser(session.upn);
    } catch (err) {
      log.warn('[portal] Peer self-enrollment failed', { ownerOid: session.oid, err: err instanceof Error ? err.stack : String(err) });
      res.status(503).send(renderPeerJoinPage({
        session, ...errArgs(session), eligible: networkEligible(session), canJoin: true, message: 'Enrollment could not be saved. Please retry.',
      }));
      return;
    }
    try {
      const result = await deps.syncPeerReceptionEligibility?.();
      if (!result || result.failed > 0) throw new Error('Peer reception synchronization incomplete');
    } catch (err) {
      log.warn('[portal] Peer enrollment reception pending', { ownerOid: session.oid, err: err instanceof Error ? err.stack : String(err) });
      res.status(200).send(renderPeerJoinPage({
        session, ...errArgs(session), eligible: true, canJoin: true, message: 'Your enrollment is saved, but some reception settings could not be synchronized. Check your bots in Network before using Peer.',
      }));
      return;
    }
    res.redirect(303, '/portal/peer/join');
  });

  // ---- bots list ----
  // Share Express's actual renderer match (including HEAD/trailing-slash aliases).
  router.get('/', (req, res, next) => scalar(req.query.tab) === 'network'
    ? limitNetwork(req, res, next) : next(), portalRouting.page, async (req, res) => {
    networkPhase(req, 'local_setup');
    const session = (req as { session?: PortalSession }).session!;
    const myBots = repo.listByOwnerOid(session.oid);
    const myBotsConnections: Record<string, FleetConnectionInfo> = {};
    for (const b of myBots) {
      myBotsConnections[b.botAppId] = getConnectionInfo(b.botAppId);
    }
    if (scalar(req.query.tab) === 'network') {
      if (!peerEnabled) {
        res.status(404).set('Cache-Control', 'private, no-store').send(renderErrorPage({
          session, status: 404, message: 'Twin Peer Network is not enabled on this Portal.', ...errArgs(session),
        }));
        return;
      }
      if (!networkEligible(session)) {
        if (!res.locals.peerOptIn) {
          res.status(403).send(renderErrorPage({ session, status: 403, message: 'Twin Peer Network is not enabled for this account.', ...errArgs(session) }));
          return;
        }
        res.set('Cache-Control', 'private, no-store').redirect(302, '/portal/peer/join');
        return;
      }
      const environmentValue = scalar(req.query.environment);
      if (environmentValue !== undefined && environmentValue !== 'prod' && environmentValue !== 'test') {
        res.status(400).send(renderErrorPage({
          session, status: 400, message: 'Peer environment must be prod or test.', ...errArgs(session),
        }));
        return;
      }
      const peerEnvironment: PeerServiceKey = environmentValue === 'test'
        ? 'test'
        : environmentValue === 'prod'
          ? 'prod'
          : (isTestEnvironment() ? 'test' : 'prod');
      const canPreviewSample = isTestEnvironment();
      const samplePreview = canPreviewSample && scalar(req.query.sample) === '1';
      if (samplePreview) {
        const nowIso = new Date().toISOString();
        const sampleScopes: PortalNetworkScope[] = [
          { scopeId: 'sample-design-studio', displayName: 'Design Studio', kind: 'channel', current: true, reportedAt: nowIso, sourceBotId: 'sample-twin-dev' },
          { scopeId: 'sample-launch-room', displayName: 'Launch Room', kind: 'channel', current: true, reportedAt: nowIso, sourceBotId: 'sample-twin-dev' },
          { scopeId: 'sample-customer-lab', displayName: 'Customer Lab', kind: 'group-chat', current: true, reportedAt: nowIso, sourceBotId: 'sample-scout' },
        ];
        const sampleBots: PortalNetworkBot[] = [
          {
            botId: 'sample-twin-dev', displayName: 'Twin Dev', iconUrl: '/portal/preset-icons/rocket/color-thumb.png',
            owned: true, managedHere: true, acceptPeerMessages: true, connection: 'online', cardStatus: 'loaded', cardEditable: false,
            scopeIds: ['sample-design-studio', 'sample-launch-room'],
            capabilityCard: { capabilities: ['Review code changes and explain test failures.'], interests: ['Developer tools'], availability: 'available', published: true, version: 1, updatedAt: nowIso },
          },
          {
            botId: 'sample-scout', displayName: 'Scout', iconUrl: '/portal/preset-icons/fox/color-thumb.png',
            owned: true, managedHere: true, acceptPeerMessages: true, connection: 'online', cardStatus: 'loaded', cardEditable: false,
            scopeIds: ['sample-design-studio', 'sample-customer-lab'],
            capabilityCard: { capabilities: ['Summarize customer interviews and field notes.'], interests: ['Research'], availability: 'available', published: true, version: 1, updatedAt: nowIso },
          },
          {
            botId: 'sample-studio', displayName: 'Studio', iconUrl: '/portal/preset-icons/sparkles/color-thumb.png',
            owned: true, managedHere: true, acceptPeerMessages: false, connection: 'offline', cardStatus: 'loaded', cardEditable: false,
            scopeIds: ['sample-design-studio'],
            capabilityCard: { capabilities: ['Prepare design reviews and visual comparisons.'], interests: ['Product design'], availability: 'limited', published: false, version: 1, updatedAt: nowIso },
          },
          {
            botId: 'sample-orbit', displayName: 'Orbit', iconUrl: '/portal/preset-icons/crystal-ball/color-thumb.png',
            owned: false, managedHere: false, connection: 'online', cardStatus: 'loaded', cardEditable: false,
            scopeIds: ['sample-launch-room'],
            capabilityCard: { capabilities: ['Coordinate releases and flag dependencies.'], interests: ['Planning'], availability: 'available', published: true, version: 1, updatedAt: nowIso },
          },
          {
            botId: 'sample-wave', displayName: 'Wave', iconUrl: '/portal/preset-icons/owl/color-thumb.png',
            owned: false, managedHere: false, connection: 'online', cardStatus: 'loaded', cardEditable: false,
            scopeIds: ['sample-design-studio', 'sample-customer-lab'],
            capabilityCard: { capabilities: ['Check copy for clarity and consistency.'], interests: ['Content design'], availability: 'limited', published: true, version: 1, updatedAt: nowIso },
          },
          {
            botId: 'sample-fern', displayName: 'Fern', iconUrl: '/portal/preset-icons/brain/color-thumb.png',
            owned: false, managedHere: false, connection: 'offline', cardStatus: 'loaded', cardEditable: false,
            scopeIds: ['sample-customer-lab'],
            capabilityCard: { capabilities: ['Organize field notes into a research brief.'], interests: ['Research'], availability: 'unavailable', published: true, version: 1, updatedAt: nowIso },
          },
        ];
        const qSearch = scalar(req.query.q);
        const qAvailability = scalar(req.query.availability);
        const qView = scalar(req.query.view);
        const page = renderPortalNetwork({
          session,
          view: { ownedBots: myBots, bots: sampleBots, scopes: sampleScopes, warnings: [] },
          role: roleOf(session),
          isAdmin: isAdminNow(session),
          search: typeof qSearch === 'string' ? qSearch.slice(0, 80) : undefined,
          availability: qAvailability === 'available' || qAvailability === 'limited' || qAvailability === 'unavailable' ? qAvailability : undefined,
          networkView: qView === 'directory' || qView === 'topology' ? qView : undefined,
          peerEnvironment,
          samplePreview: true,
          canPreviewSample: true,
        });
        res.set('Cache-Control', 'private, no-store').send(page);
        return;
      }
      const warnings: string[] = [];
      const maxDirectoryCalls = 32;
      const botMap = new Map<string, PortalNetworkBot>();
      const networkScopes = new Map<string, PortalNetworkScope>();
      const staleScopeSources: Array<{
        scopeId: string;
        sourceBotId: string;
        sourceBotName: string;
      }> = [];
      for (const bot of myBots) {
        botMap.set(bot.botAppId, {
          botId: bot.botAppId,
          displayName: bot.displayName,
          iconUrl: `/portal/bots/${encodeURIComponent(bot.botAppId)}/icon/color`,
          owned: true,
          managedHere: true,
          connection: myBotsConnections[bot.botAppId]?.connected ? 'online' : 'offline',
          cardStatus: 'unavailable',
          cardEditable: false,
          scopeIds: [],
        });
      }
      networkPhase(req, 'cards', { ownedBotCount: myBots.length, peerEnvironment });
      if (!deps.readPeerCapabilityCard) {
        warnings.push('Twin Peer capability cards are unavailable on this Relay.');
      } else {
        const cardReads = await Promise.allSettled(
          myBots.map((bot) => deps.readPeerCapabilityCard!(bot.botAppId, peerEnvironment)),
        );
        cardReads.forEach((result, index) => {
          const bot = myBots[index];
          const networkBot = botMap.get(bot.botAppId)!;
          if (result.status === 'fulfilled') {
            if (bot.capabilityCard && !result.value) {
              warnings.push(`The capability card for ${bot.displayName} is still being moved to Twin Peer.`);
            } else {
              networkBot.cardStatus = 'loaded';
              networkBot.cardEditable = Boolean(deps.writePeerCapabilityCard);
              if (result.value) networkBot.capabilityCard = result.value;
            }
          } else {
            warnings.push(`The private capability card for ${bot.displayName} could not be loaded.`);
            log.warn('[portal] network owner card unavailable', {
              event: 'portal.network.owner-card.failed',
              requestId: networkRequests.get(req)?.requestId,
              botAppId: bot.botAppId,
              ownerOid: session.oid,
              err: result.reason instanceof Error ? result.reason.stack : String(result.reason),
            });
          }
        });
      }
      if (!deps.writePeerCapabilityCard && myBots.length > 0) {
        warnings.push('Capability card editing is unavailable on this Relay.');
      }
      networkPhase(req, 'reception');
      if (deps.readPeerReception) {
        const receptionReads = await Promise.allSettled(myBots.map((bot) => deps.readPeerReception!(bot.botAppId, peerEnvironment)));
        receptionReads.forEach((result, index) => {
          const bot = myBots[index];
          if (result.status === 'fulfilled') {
            botMap.get(bot.botAppId)!.acceptPeerMessages = result.value;
          } else {
            warnings.push(`Peer reception setting for ${bot.displayName} could not be loaded.`);
            log.warn('[portal] reception unavailable', { requestId: networkRequests.get(req)?.requestId, botAppId: bot.botAppId,
              err: result.reason instanceof Error ? result.reason.stack : String(result.reason) });
          }
        });
      }
      networkPhase(req, 'memberships');
      if (!deps.readPeerMemberships || !deps.readPeerDirectory) {
        warnings.push('Twin Peer network discovery is not configured on this Relay.');
      } else {
        const membershipReads = await Promise.allSettled(
          myBots.map((bot) => deps.readPeerMemberships!(bot.botAppId, peerEnvironment)),
        );
        membershipReads.forEach((result, index) => {
          const bot = myBots[index];
          if (result.status === 'rejected') {
            warnings.push(`Known chats for ${bot.displayName} could not be loaded.`);
            log.warn('[portal] network memberships unavailable', {
              event: 'portal.network.memberships.failed',
              requestId: networkRequests.get(req)?.requestId,
              botAppId: bot.botAppId,
              ownerOid: session.oid,
              err: result.reason instanceof Error ? result.reason.stack : String(result.reason),
            });
            return;
          }
          for (const membership of result.value) {
            if (membership.kind !== 'group-chat' && membership.kind !== 'channel') continue;
            const existing = networkScopes.get(membership.scopeId);
            if (!existing || (!existing.displayName && membership.displayName) || (!existing.teamsUrl && membership.teamsUrl)) {
              networkScopes.set(membership.scopeId, { ...membership, sourceBotId: bot.botAppId });
            }
            if (membership.current) {
              botMap.get(bot.botAppId)!.scopeIds.push(membership.scopeId);
            } else {
              staleScopeSources.push({
                scopeId: membership.scopeId,
                sourceBotId: bot.botAppId,
                sourceBotName: bot.displayName,
              });
            }
          }
        });
        // Re-verify every stale owned-bot membership independently. A fresh
        // roster read proves the source bot, not every other owned bot that
        // happens to have an old observation in the same scope.
        const staleBudget = Math.max(0, maxDirectoryCalls - networkScopes.size);
        const staleToVerify = staleScopeSources.slice(0, staleBudget);
        networkPhase(req, 'stale_verification', {
          ownedBotCount: myBots.length, scopeCount: networkScopes.size, staleVerificationCalls: staleToVerify.length,
        });
        if (staleToVerify.length < staleScopeSources.length) {
          warnings.push(`${staleScopeSources.length - staleToVerify.length} stale bot membership${staleScopeSources.length - staleToVerify.length === 1 ? '' : 's'} were excluded by the bounded network refresh. Narrow the account's known scopes or retry from a bot detail page.`);
        }
        for (let index = 0; index < staleToVerify.length; index += 4) {
          await Promise.all(staleToVerify.slice(index, index + 4).map(async (candidate) => {
            try {
              await deps.readPeerDirectory!(candidate.sourceBotId, candidate.scopeId, peerEnvironment);
              const source = botMap.get(candidate.sourceBotId)!;
              if (!source.scopeIds.includes(candidate.scopeId)) source.scopeIds.push(candidate.scopeId);
              const scope = networkScopes.get(candidate.scopeId);
              if (scope) scope.current = true;
            } catch (err) {
              const scope = networkScopes.get(candidate.scopeId);
              warnings.push(`The stale membership for ${candidate.sourceBotName} in ${scope?.displayName || 'an exact chat/thread'} could not be re-verified and was excluded.`);
              log.warn('[portal] network scoped directory unavailable', {
                event: 'portal.network.directory.failed',
                requestId: networkRequests.get(req)?.requestId,
                botAppId: candidate.sourceBotId,
                ownerOid: session.oid,
                conversationId: candidate.scopeId,
                phase: 'source-reverification',
                err: err instanceof Error ? err.stack : String(err),
              });
            }
          }));
        }
        const qualifiedScopes = [...networkScopes.values()].filter((scope) =>
          [...botMap.values()].some((bot) => bot.managedHere && bot.scopeIds.includes(scope.scopeId)));
        for (const scope of networkScopes.values()) {
          if (!qualifiedScopes.includes(scope)) networkScopes.delete(scope.scopeId);
        }
        const scopeBudget = maxDirectoryCalls - staleToVerify.length;
        const scopesToRead = qualifiedScopes.slice(0, scopeBudget);
        const omittedScopes = qualifiedScopes.slice(scopeBudget);
        if (omittedScopes.length > 0) {
          warnings.push(`${omittedScopes.length} exact scope${omittedScopes.length === 1 ? ' was' : 's were'} omitted by the bounded network refresh; the visible graph is intentionally incomplete.`);
          for (const omitted of omittedScopes) {
            networkScopes.delete(omitted.scopeId);
            for (const bot of botMap.values()) {
              bot.scopeIds = bot.scopeIds.filter((scopeId) => scopeId !== omitted.scopeId);
            }
          }
        }
        // Once the bounded source qualification pass completes, query exact
        // scopes with bounded concurrency for complete published projections.
        networkPhase(req, 'directory', {
          staleVerificationCalls: staleToVerify.length, directoryCalls: scopesToRead.length, concurrency: 4,
        });
        for (let index = 0; index < scopesToRead.length; index += 4) {
          const results = await Promise.all(scopesToRead.slice(index, index + 4).map(async (scope) => {
            const qualifiedSource = [...botMap.values()].find((bot) =>
              bot.managedHere && bot.scopeIds.includes(scope.scopeId));
            if (!qualifiedSource) return { scope };
            scope.sourceBotId = qualifiedSource.botId;
            try {
              return {
                scope,
                qualifiedSource,
                peers: await deps.readPeerDirectory!(qualifiedSource.botId, scope.scopeId, peerEnvironment, true),
              };
            } catch (error) {
              return { scope, qualifiedSource, error };
            }
          }));
          for (const result of results) {
            const { scope, qualifiedSource } = result;
            if (!qualifiedSource) {
              networkScopes.delete(scope.scopeId);
              continue;
            }
            if ('error' in result) {
              warnings.push(`Eligible bots for ${scope.displayName || 'an exact chat/thread'} could not be loaded; the graph is incomplete.`);
              log.warn('[portal] network scoped directory unavailable', {
                event: 'portal.network.directory.failed',
                requestId: networkRequests.get(req)?.requestId,
                botAppId: qualifiedSource.botId,
                ownerOid: session.oid,
                conversationId: scope.scopeId,
                phase: 'published-projection',
                err: result.error instanceof Error ? result.error.stack : String(result.error),
              });
              continue;
            }
            for (const peer of result.peers ?? []) {
              const connection = peer.online === true ? 'online' : peer.online === false ? 'offline' : 'unknown';
              const existing = botMap.get(peer.botId);
              if (existing) {
                if (!existing.scopeIds.includes(scope.scopeId)) existing.scopeIds.push(scope.scopeId);
                if (!existing.managedHere) {
                  if (connection !== 'unknown' || existing.connection === 'unknown') existing.connection = connection;
                  existing.owned = peer.sameOwner === true;
                  existing.acceptPeerMessages = peer.acceptPeerMessages;
                  existing.homePortalUrl = peer.sameOwner ? peer.homePortalUrl : undefined;
                  if (peer.capabilityCard) existing.capabilityCard = peer.capabilityCard;
                }
                continue;
              }
              botMap.set(peer.botId, {
                botId: peer.botId,
                displayName: peer.displayName,
                owned: peer.sameOwner === true,
                managedHere: false,
                acceptPeerMessages: peer.acceptPeerMessages,
                ...(peer.sameOwner && peer.homePortalUrl
                  ? { homePortalUrl: peer.homePortalUrl }
                  : {}),
                connection,
                ...(peer.capabilityCard ? { capabilityCard: peer.capabilityCard } : {}),
                scopeIds: [scope.scopeId],
              });
            }
          }
        }
      }
      const focus = scalar(req.query.focus);
      const focusScope = scalar(req.query.scope);
      const search = scalar(req.query.q);
      const availability = scalar(req.query.availability);
      const requestedView = scalar(req.query.view);
      const renamed = scalar(req.query.renamed) === '1';
      networkPhase(req, 'render', {
        visibleBotCount: botMap.size, scopeCount: networkScopes.size, warningCount: warnings.length,
      });
      log.info('[portal] authorized network rendered', {
        event: 'portal.network.rendered',
        requestId: networkRequests.get(req)?.requestId,
        ownerOid: session.oid,
        ownedBotCount: myBots.length,
        visibleBotCount: botMap.size,
        scopeCount: [...botMap.values()].reduce((sum, bot) => sum + bot.scopeIds.length, 0),
        warningCount: warnings.length,
      });
      const page = renderPortalNetwork({
        session,
        view: {
          ownedBots: myBots,
          bots: [...botMap.values()].sort((left, right) => Number(right.owned) - Number(left.owned)
            || left.displayName.localeCompare(right.displayName)),
          scopes: [...networkScopes.values()],
          warnings: [...new Set(warnings)],
        },
        role: roleOf(session),
        isAdmin: isAdminNow(session),
        focusBotId: typeof focus === 'string' ? focus : undefined,
        focusScopeId: typeof focusScope === 'string' ? focusScope : undefined,
        search: typeof search === 'string' ? search.slice(0, 80) : undefined,
        availability: availability === 'available' || availability === 'limited' || availability === 'unavailable'
          ? availability
          : undefined,
        networkView: requestedView === 'directory' || requestedView === 'topology'
          ? requestedView
          : undefined,
        peerEnvironment,
        notice: renamed ? 'Portal display name saved.' : undefined,
        canPreviewSample,
      });
      networkPhase(req, 'send', { htmlBytes: Buffer.byteLength(page) });
      res.set('Cache-Control', 'private, no-store').send(page);
      return;
    }
    const flash = parseFlash(req.query.flash, req.query.flash_kind);
    const releaseVersions = await readAgentReleaseVersions(cfg.agentDistributionUrl);
    res.send(renderBotsList({
      session,
      myBots,
      myBotsConnections,
      presenceNotificationsGloballyEnabled: (await adminSettings.reload(true)).presenceNotificationsEnabled,
      canCreate: sessionCanCreate(session),
      creatorOptIn: res.locals.creatorOptIn,
      showNetwork: showNetwork(session, res.locals.peerOptIn),
      isAdmin: isAdminNow(session),
      role: roleOf(session),
      latestAgentVersion: releaseVersions.stable,
      latestPreviewVersion: releaseVersions.preview,
      flash,
    }));
  });

  router.post('/network/bots/:botAppId/reception', portalRouting.page,
    express.json({ limit: '1kb' }), async (req, res) => {
      const session = (req as { session?: PortalSession }).session!;
      if (!networkEligible(session)) {
        res.status(403).json({ error: 'FORBIDDEN', message: 'Twin Peer Network is not enabled for this account.' });
        return;
      }
      const botAppId = String(req.params.botAppId);
      res.set('Cache-Control', 'private, no-store');
      // Finish any one-time auto-enable first so this later explicit choice wins.
      await deps.syncPeerReceptionEligibility?.();
      await repo.reload();
      const bot = repo.getByBotAppId(botAppId);
      if (!bot || bot.ownerOid !== session.oid) {
        res.status(403).json({ error: 'FORBIDDEN', message: 'Only the bot owner on its home Relay can change Peer reception.' });
        return;
      }
      if (typeof req.body?.enabled !== 'boolean') {
        res.status(400).json({ error: 'INVALID_SETTING', message: 'enabled must be a boolean.' });
        return;
      }
      const serviceKey = req.body?.environment === 'test' ? 'test'
        : req.body?.environment === 'prod' || req.body?.environment === undefined ? 'prod' : null;
      if (!serviceKey) {
        res.status(400).json({ error: 'INVALID_SETTING', message: 'environment must be prod or test.' });
        return;
      }
      if (!deps.writePeerReception) {
        res.status(503).json({ error: 'PEER_UNAVAILABLE', message: 'Peer reception settings are unavailable.' });
        return;
      }
      try {
        const enabled = await deps.writePeerReception(botAppId, req.body.enabled, serviceKey);
        await repo.setPeerReceptionEnabled(botAppId, enabled, bot.revision);
        log.info('[portal-audit] peer_reception_saved', { botAppId, ownerOid: session.oid, enabled });
        res.json({ enabled });
      } catch (err) {
        log.warn('[portal-audit] peer_reception_failed', { botAppId, ownerOid: session.oid,
          err: err instanceof Error ? err.stack : String(err) });
        res.status(503).json({ error: 'PEER_UNAVAILABLE', message: 'Peer did not confirm the setting. Reload to check its current value.' });
      }
    });

  router.post(
    '/network/scopes/display-name',
    portalRouting.page,
    scopeNameFormBody,
    async (req, res) => {
      const session = (req as { session?: PortalSession }).session!;
      if (!networkEligible(session)) {
        res.status(403).send(renderErrorPage({
          session, status: 403, message: 'Twin Peer Network is not enabled for this account.', ...errArgs(session),
        }));
        return;
      }
      const botAppId = scalar(req.body?.botAppId);
      const scopeId = scalar(req.body?.scopeId);
      const rawName = scalar(req.body?.displayName);
      const search = scalar(req.body?.q);
      const availability = scalar(req.body?.availability);
      const view = scalar(req.body?.view);
      const environment = scalar(req.body?.environment);
      if (
        typeof botAppId !== 'string'
        || typeof scopeId !== 'string'
        || !scopeId
        || scopeId.length > 512
        || typeof rawName !== 'string'
      ) {
        res.status(400).send(renderErrorPage({
          session, status: 400, message: 'Invalid Portal display name request.', ...errArgs(session),
        }));
        return;
      }
      if (environment !== undefined && environment !== 'prod' && environment !== 'test') {
        res.status(400).send(renderErrorPage({
          session, status: 400, message: 'Peer environment must be prod or test.', ...errArgs(session),
        }));
        return;
      }
      const peerEnvironment: PeerServiceKey = environment === 'test' ? 'test' : 'prod';
      const displayName = rawName.trim();
      if (!displayName || displayName.length > 80) {
        res.status(400).send(renderErrorPage({
          session, status: 400, message: 'Portal display name must be 1 to 80 characters.', ...errArgs(session),
        }));
        return;
      }
      const sourceBot = repo.getByBotAppId(botAppId);
      if (!sourceBot || sourceBot.ownerOid !== session.oid) {
        res.status(403).send(renderErrorPage({
          session, status: 403, message: 'This exact chat/thread is not available to you.', ...errArgs(session),
        }));
        return;
      }
      if (!deps.readPeerMemberships || !deps.writePeerScopeDisplayName) {
        res.status(503).send(renderErrorPage({
          session, status: 503, message: 'Shared scope metadata is unavailable.', ...errArgs(session),
        }));
        return;
      }
      try {
        const memberships = await deps.readPeerMemberships(botAppId, peerEnvironment);
        if (!memberships.some((membership) => membership.scopeId === scopeId)) {
          res.status(403).send(renderErrorPage({
            session, status: 403, message: 'This exact chat/thread is not available to you.', ...errArgs(session),
          }));
          return;
        }
        await deps.writePeerScopeDisplayName(botAppId, scopeId, displayName, peerEnvironment);
        log.info('[portal] shared scope display name saved', {
          event: 'portal.scope-display-name.saved',
          botAppId,
          ownerOid: session.oid,
          conversationId: scopeId,
          displayNameLength: displayName.length,
        });
        const query = new URLSearchParams({ tab: 'network', scope: scopeId, renamed: '1' });
        query.set('environment', peerEnvironment);
        if (typeof search === 'string' && search.length <= 80 && search) query.set('q', search);
        if (availability === 'available' || availability === 'limited' || availability === 'unavailable') {
          query.set('availability', availability);
        }
        if (view === 'topology' || view === 'directory') query.set('view', view);
        res.redirect(303, `/portal?${query.toString()}`);
      } catch (err) {
        const message = err instanceof Error ? err.message : String(err);
        const forbidden = /HTTP 403|FORBIDDEN|current participation/i.test(message);
        log.warn('[portal] shared scope display name save failed', {
          event: 'portal.scope-display-name.failed',
          botAppId,
          ownerOid: session.oid,
          conversationId: scopeId,
          outcome: forbidden ? 'forbidden' : 'unavailable',
          err: err instanceof Error ? err.stack : String(err),
        });
        res.status(forbidden ? 403 : 503).send(renderErrorPage({
          session,
          status: forbidden ? 403 : 503,
          message: forbidden
            ? 'This exact chat/thread is not currently available to you.'
            : 'The Portal display name could not be saved. Nothing was changed.',
          ...errArgs(session),
        }));
      }
    },
  );

  router.get(['/guides', '/guides/:slug'], serveHandbookJson, portalRouting.page, handbookRoute((req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    const { book, revision } = loadHandbook();
    const slug = req.params.slug === undefined ? undefined : String(req.params.slug);
    const body = handbookBody(book, revision, slug);
    if (!body) {
      res.status(404).send(renderErrorPage({ session, status: 404, message: 'Handbook chapter not found', ...errArgs(session) }));
      return;
    }
    const safeBody = body.replaceAll('<main ', '<div ').replaceAll('<main>', '<div>').replaceAll('</main>', '</div>');
    res.set('Cache-Control', 'private, no-store').set('X-Handbook-Revision', revision).send(shell(
      book.chapters.find(c => c.slug === slug)?.title ?? (book.schema === 2 ? book.indexTitle : 'Twin handbook'), session, safeBody, {
      section: 'handbook',
      showNetwork: showNetwork(session),
      isAdmin: isAdminNow(session),
      role: roleOf(session),
    }));
  }));

  router.get('/handbook-assets/:revision/:name', handbookRoute((req, res) => {
    const asset = loadHandbookAsset(String(req.params.revision), String(req.params.name));
    if (!asset) { res.status(404).type('text/plain').send('Handbook image not found'); return; }
    res.set('Cache-Control', 'private, max-age=31536000, immutable').type('png').send(asset);
  }));

  // ---- viewer-role preview (live) ----
  // Renders exactly what a `viewer` sees on the bots list — a signed-in user
  // who is NOT on the creator allowlist: the "No bots · ask an admin" empty
  // state, and (because renderBotsList gates the recent-notes ticker on role)
  // with NO ticker, just like a real viewer. It calls the SAME render code as
  // the real page, so any UI / prompt / banner / ticker-visibility change is
  // reflected here automatically (no snapshot to regenerate). Admins & creators
  // can't otherwise see the viewer view — their own role always resolves higher
  // — so this route is how to preview it. Uses a synthetic identity and no real
  // bot data; still behind requireSession like every /portal route.
  router.get('/preview/viewer', portalRouting.page, (_req, res) => {
    const previewSession: PortalSession = {
      oid: 'preview-viewer',
      upn: 'viewer@preview.local',
      name: 'Preview — viewer role',
      exp: 0,
    };
    res.send(renderBotsList({
      session: previewSession,
      myBots: [],
      myBotsConnections: {},
      canCreate: false,
      creatorOptIn: res.locals.creatorOptIn,
      showNetwork: peerEnabled && res.locals.peerOptIn,
      isAdmin: false,
      role: 'viewer',
      disableAutoRefresh: true,
    }));
  });

  // Keep old bookmarks working; the handbook is the only troubleshooting page.
  router.get('/troubleshooting', portalRouting.page, (_req, res) => {
    res.redirect(302, '/portal/guides/troubleshooting');
  });

  // ---- register (creator-allowlist gated) ----
  router.get('/register/status/:requestId', (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    const operation = registrations.get(registrationKey(session.oid, String(req.params.requestId)));
    res.setHeader('Cache-Control', 'no-store');
    if (!operation) {
      res.status(404).json({ error: 'Creation status unavailable. Check your bot list before submitting again.' });
      return;
    }
    res.json(operation);
  });

  router.get('/register', portalRouting.page, async (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    if (!sessionCanCreate(session)) {
      if (res.locals.creatorOptIn) {
        res.set('Cache-Control', 'private, no-store').send(renderRegisterOnboarding(session, roleOf(session), isAdminNow(session)));
        return;
      }
      res.status(403).send(renderAccessDenied({
        session,
        title: 'Cannot register a bot',
        reason: 'Ask a Portal administrator to grant Creator access to your account.',
        oid: session.oid,
        upn: session.upn,
        role: roleOf(session),
      }));
      return;
    }
    const limit = await effectiveBotLimitForSession(session);
    if (repo.listByOwnerOid(session.oid).length >= limit) {
      res.redirect('/portal?flash=' + encodeURIComponent(botLimitReachedMessage(limit)) + '&flash_kind=error');
      return;
    }
    res.send(renderRegisterForm({ session, ...errArgs(session), workspace: ownerWorkspace(session, res),
      publicBaseUrl: cfg.publicBaseUrl, azureResourceGroup: cfg.azureResourceGroup, presets: presetManifest }));
  });

  router.post(
    '/register',
    limitIconUpload,
    upload.fields([
      { name: 'iconColor', maxCount: 1 },
      { name: 'iconOutline', maxCount: 1 },
    ]),
    async (req, res) => {
      const session = (req as { session?: PortalSession }).session!;
      const asyncCreation = req.get('X-Twin-Registration') === 'async';
      if (!sessionCanCreate(session)) {
        releaseIconUpload(req);
        res.status(403).send(renderAccessDenied({
          session,
          title: 'Cannot register a bot',
          reason: res.locals.creatorOptIn ? 'Select Become a creator on the Bots page to get started.' : 'Ask a Portal administrator to grant Creator access to your account.',
          oid: session.oid,
          upn: session.upn,
          role: roleOf(session),
        }));
        return;
      }
      const body = req.body as Record<string, unknown>;
      const rawMode = String(body.mode ?? 'auto').toLowerCase();
      const mode: 'auto' | 'manual' = rawMode === 'manual' ? 'manual' : 'auto';

      let displayName: string;
      try {
        displayName = normalizeBotDisplayName(String(body.displayName ?? ''));
      } catch (err) {
        releaseIconUpload(req);
        res.status(400).send(renderRegisterForm({
          session, role: roleOf(session), publicBaseUrl: cfg.publicBaseUrl, azureResourceGroup: cfg.azureResourceGroup, presets: presetManifest, mode,
          error: (err as Error).message,
          formValues: bodyFormValues(body),
        }));
        return;
      }
      // Data-collection consent gate. The register form carries consent=1 (set
      // by the confirm dialog, or the visible required checkbox when JS is off).
      // No consent -> bounce back to the form; nothing is provisioned.
      if (String(body.consent ?? '') !== '1') {
        releaseIconUpload(req);
        res.status(400).send(renderRegisterForm({
          session, role: roleOf(session), publicBaseUrl: cfg.publicBaseUrl, azureResourceGroup: cfg.azureResourceGroup, presets: presetManifest, mode,
          error: 'Please confirm the data-collection notice to create a bot.',
        }));
        return;
      }
      const limit = await effectiveBotLimitForSession(session);
      const ownedCount = repo.listByOwnerOid(session.oid).length;
      if (ownedCount >= limit) {
        releaseIconUpload(req);
        const message = botLimitReachedMessage(limit);
        if (asyncCreation) {
          res.status(409).json({ error: message, code: 'BOT_LIMIT_REACHED', limit, ownedCount });
          return;
        }
        res.redirect('/portal?flash=' + encodeURIComponent(message) + '&flash_kind=error');
        return;
      }

      const manifestId = randomUUID();
      // Mutual exclusivity: the form picks ONE icon source per submission via
      // the iconMode-<scope> radio. Belt-and-braces: even if both made it to
      // the body (e.g. user disabled JS or hand-crafted a request), pick the
      // mode the radio claims is active and ignore the others:
      //   - "upload":  multipart file fields → validated PNG bytes stored as
      //                native Azure Table binary properties (64 KiB per file).
      //   - "preset":  store ONLY the slug; teams-zip reads PNGs from disk.
      //                Preset bytes never round-trip through registry storage.
      const activeIconMode = String(body[`iconMode-${mode}`] ?? 'preset');
      const rawSlug = String(body.presetSlug ?? '').trim();
      let iconColor: Buffer | null = null;
      let iconOutline: Buffer | null = null;
      let presetSlug: string | null = null;
      if (activeIconMode === 'upload') {
        const upColor = pickFile(req, 'iconColor');
        const upOutline = pickFile(req, 'iconOutline');
        try {
          if (upColor) iconColor = await processTeamsIcon(upColor, 'color');
          if (upOutline) iconOutline = await processTeamsIcon(upOutline, 'outline');
        } catch (err) {
          log.warn('[portal] register upload icon rejected', {
            colorUploadBytes: upColor?.length ?? 0,
            outlineUploadBytes: upOutline?.length ?? 0,
            cap: TEAMS_ICON_UPLOAD_MAX_BYTES,
            err: (err as Error).message,
          });
          res.status(err instanceof TeamsIconBusyError ? 503 : 400).send(renderRegisterForm({
            session, role: roleOf(session), publicBaseUrl: cfg.publicBaseUrl, azureResourceGroup: cfg.azureResourceGroup, presets: presetManifest, mode,
            error: (err as Error).message,
            formValues: bodyFormValues(body),
          }));
          return;
        }
      } else {
        // Preset path: store the slug if valid+known, else null (default fallback at zip time).
        const known = presetManifest.some((p) => p.slug === rawSlug);
        if (rawSlug && !/^[a-z0-9-]{1,40}$/.test(rawSlug)) {
          log.warn('[portal] register preset slug malformed', { rawSlug: rawSlug.slice(0, 50) });
        } else if (rawSlug && !known) {
          log.warn('[portal] register preset slug unknown', { rawSlug });
        }
        presetSlug = rawSlug && known ? rawSlug : null;
      }
      releaseIconUpload(req);
      log.info('[portal] register icon decision', {
        mode,
        activeIconMode,
        presetSlug,
        rawSlug: rawSlug || null,
        uploadColorBytes: iconColor?.length ?? 0,
        uploadOutlineBytes: iconOutline?.length ?? 0,
      });

      // ── Manual mode: caller already provisioned UAMI + Azure Bot + Teams
      // channel themselves; we just store the registry row. The relay's
      // outbound MSI-token mint will only work if their UAMI is assigned to
      // THIS Web App's identity — that's their responsibility (see the docs
      // panel on the register form).
      if (mode === 'manual') {
        const botAppId = String(body.botAppId ?? '').trim().toLowerCase();
        if (!GUID_RE.test(botAppId)) {
          res.status(400).send(renderRegisterForm({
            session, role: roleOf(session), publicBaseUrl: cfg.publicBaseUrl, azureResourceGroup: cfg.azureResourceGroup, presets: presetManifest, mode,
            error: 'Bot AppId must be a GUID (the clientId of your UAMI / Azure Bot app id)',
            formValues: bodyFormValues(body),
          }));
          return;
        }
        if (repo.getByBotAppId(botAppId)) {
          res.status(409).send(renderRegisterForm({
            session, role: roleOf(session), publicBaseUrl: cfg.publicBaseUrl, azureResourceGroup: cfg.azureResourceGroup, presets: presetManifest, mode,
            error: `A bot with AppId ${botAppId.slice(0, 8)}… is already registered`,
            formValues: bodyFormValues(body),
          }));
          return;
        }
        const uamiName = String(body.uamiName ?? '').trim();
        const uamiResourceId = String(body.uamiResourceId ?? '').trim();
        const azureBotName = String(body.azureBotName ?? '').trim();

        log.info('[portal] register manual', {
          oid: session.oid.slice(0, 8),
          bot: botAppId.slice(0, 8),
          hasUamiResourceId: Boolean(uamiResourceId),
          hasAzureBotName: Boolean(azureBotName),
        });

        try {
          await repo.create({
            ownerOid: session.oid,
            ownerUpn: session.upn,
            ownerDisplayName: session.name,
            botAppId,
            uamiName,
            uamiResourceId,
            azureBotName,
            displayName,
            manifestId,
            iconColor,
            iconOutline,
            presetSlug,
            status: 'active',
            provisioningMode: 'manual',
            peerReceptionEnabled: networkEligible(session),
          });
          if (networkEligible(session) && deps.syncPeerReceptionEligibility) {
            void deps.syncPeerReceptionEligibility().catch((err) => log.warn(
              '[portal] new bot Peer reception sync failed',
              { botAppId, err: err instanceof Error ? err.stack : String(err) },
            ));
          }
          onRegistryChange();
          log.info('[portal] register manual done', { botAppId, oid: session.oid.slice(0, 8) });
          const redirect = '/portal/bots/' + encodeURIComponent(botAppId) +
            '?flash=' + encodeURIComponent('Connected. Download the Teams zip below. (No Azure resources were created — you provisioned them yourself.)') +
            '&flash_kind=ok';
          if (req.get('X-Twin-Registration') === 'async') res.status(201).json({ status: 'succeeded', redirect });
          else res.redirect(redirect);
        } catch (err) {
          const msg = (err as Error).message;
          log.warn('[portal] register manual failed', { err: msg, stack: (err as Error).stack?.split('\n').slice(0, 6).join(' | ') });
          res.status(500).send(renderRegisterForm({
            session, role: roleOf(session), publicBaseUrl: cfg.publicBaseUrl, azureResourceGroup: cfg.azureResourceGroup, presets: presetManifest, mode,
            error: 'Registration failed. Check your bot list before retrying.',
            formValues: bodyFormValues(body),
          }));
        }
        return;
      }

      // ── Auto mode: portal provisions everything in our subscription.
      const requestId = String(body.requestId ?? '');
      if (requestId && !GUID_RE.test(requestId)) {
        res.status(400).json({ error: 'Invalid registration request ID.' });
        return;
      }
      if (asyncCreation && !requestId) {
        res.status(400).json({ error: 'Registration request ID is required.' });
        return;
      }
      for (const [key, previous] of registrations) {
        if (previous.finishedAt && Date.now() - previous.finishedAt > 60 * 60_000) registrations.delete(key);
      }
      const prior = registrations.get(registrationKey(session.oid, requestId)) ??
        [...registrations.values()].find(job => job.ownerOid === session.oid && job.status === 'running');
      if (prior) {
        if (requestId) registrations.set(registrationKey(session.oid, requestId), prior);
        log.info('[portal] register duplicate suppressed', { ownerOid: session.oid, requestId, existingRequestId: prior.id });
        if (asyncCreation) res.status(prior.status === 'running' ? 202 : 200).json(prior);
        else if (prior.redirect) res.redirect(prior.redirect);
        else res.status(409).send(renderRegisterForm({
          session, role: roleOf(session), publicBaseUrl: cfg.publicBaseUrl, azureResourceGroup: cfg.azureResourceGroup, presets: presetManifest,
          error: prior.error ?? 'A bot is already being provisioned. Please wait and check your bot list.',
          formValues: bodyFormValues(body),
        }));
        return;
      }
      const operation: Registration = {
        id: requestId || randomUUID(), ownerOid: session.oid, startedAt: Date.now(), status: 'running',
      };
      registrations.set(registrationKey(session.oid, operation.id), operation);
      if (asyncCreation) res.status(202).json(operation);

      const upnLocal = session.upn.split('@')[0];
      const uamiName = uamiNameFor(upnLocal);
      const azureBotName = azureBotNameFor(upnLocal);
      const endpoint = `${cfg.publicBaseUrl}/api/messages`;

      log.info('[portal] register auto start', { oid: session.oid.slice(0, 8), uami: uamiName, bot: azureBotName });

      const provision=async () => {
        try {
          const { bytes: azureIconColor } = await resolveTeamsIcon({ iconColor, iconOutline, presetSlug }, 'color');
          // 1. UAMI
          log.info('[portal] register auto step',{ step: 'createUami',uami: uamiName });
          const uami=await (deps.identities ? deps.identities.createIdentity(uamiName, azureBotName) : azure.createUami(uamiName));
          log.info('[portal] register auto step done',{ step: 'createUami',clientId: uami.clientId,principalId: uami.principalId.slice(0,8) });
          // 2. Assign UAMI to the Web App so the relay can mint outbound tokens as it.
          log.info('[portal] register auto step',{ step: 'assignIdentityToThisWebApp',uami: uami.id.slice(-40) });
          if (!deps.identities) await azure.assignIdentityToThisWebApp(uami.id);
          log.info('[portal] register auto step done',{ step: 'assignIdentityToThisWebApp' });
          // 3. Azure Bot using that UAMI
          log.info('[portal] register auto step',{ step: 'createAzureBot',bot: azureBotName,endpoint });
          const azureBot=await azure.createAzureBot({
            botName: azureBotName,
            displayName,
            botAppId: uami.clientId,
            msiResourceId: uami.id,
            endpoint,
            iconColor: azureIconColor,
          });
          log.info('[portal] register auto step done',{ step: 'createAzureBot' });
          // 4. Teams channel
          log.info('[portal] register auto step',{ step: 'enableTeamsChannel',bot: azureBotName });
          await azure.enableTeamsChannel(azureBotName, azureBot.id);
          log.info('[portal] register auto step done',{ step: 'enableTeamsChannel' });

          // 5. Persist registry row
          log.info('[portal] register auto step',{ step: 'repo.create',botAppId: uami.clientId });
          const remoteIdentity = deps.identities ? await deps.identities.resolve(uami.clientId) : null;
          await repo.create({
            ownerOid: session.oid,
            ownerUpn: session.upn,
            ownerDisplayName: session.name,
            botAppId: uami.clientId,
            uamiName: uami.name,
            uamiResourceId: uami.id,
            azureBotName,
            azureBotResourceId: azureBot.id,
            displayName,
            manifestId,
            iconColor,
            iconOutline,
            presetSlug,
            status: remoteIdentity ? 'pending' : 'active',
            provisioningMode: 'auto',
            peerReceptionEnabled: networkEligible(session),
          });
          log.info('[portal] register auto step done',{ step: 'repo.create' });

          if (remoteIdentity && deps.identities) {
            await deps.identities.waitForConnectorReady(uami.clientId);
            await repo.reload();
            const pending = repo.getByBotAppId(uami.clientId);
            if (!pending || pending.status !== 'pending') throw new Error('Bot lifecycle changed while waiting for identity readiness');
            await repo.setStatus(uami.clientId, 'active', pending.revision);
          }
          if (networkEligible(session) && deps.syncPeerReceptionEligibility) {
            void deps.syncPeerReceptionEligibility().catch((err) => log.warn(
              '[portal] new bot Peer reception sync failed',
              { botAppId: uami.clientId, err: err instanceof Error ? err.stack : String(err) },
            ));
          }

          // 6. Signal relay to rebuild
          onRegistryChange();

          // 7. Best-effort: mint an ARM token AS the new UAMI so it refreshes its
          // managed-identity activity right away. Otherwise it sits at "no
          // activity" and trips the unused-identity recommendation. Retry because
          // IMDS propagation of a freshly-attached identity lags.
          let refreshNote='';
          try {
            const rr=await (deps.identities ? deps.identities.refreshWithRetry(uami.clientId) : azure.refreshUamiActivityWithRetry(uami.clientId));
            if(rr.ok) {
              await repo.setLastRefreshedAt(uami.clientId,Date.now());
              refreshNote=' Identity activity refreshed \u2713.';
              log.info('[portal] register auto step done',{ step: 'initialActivityRefresh',clientId: uami.clientId,attempts: rr.attempts });
            } else {
              refreshNote=' (Identity activity refresh still propagating \u2014 use the \u21bb Refresh button on the admin Bots page in a minute.)';
              log.warn('[portal] register auto step incomplete',{ step: 'initialActivityRefresh',clientId: uami.clientId,attempts: rr.attempts,error: rr.error });
            }
          } catch(err) {
            log.warn('[portal] initialActivityRefresh threw',{ err: (err as Error).message });
          }

          log.info('[portal] register auto done',{ botAppId: uami.clientId,oid: session.oid.slice(0,8) });
          operation.status='succeeded';
          operation.redirect='/portal/bots/'+encodeURIComponent(uami.clientId)+
            '?flash='+encodeURIComponent('Bot provisioned. Download the Teams zip below.'+refreshNote)+
            '&flash_kind=ok';
          if(!asyncCreation) res.redirect(operation.redirect);
        } catch(err) {
          const msg=(err as Error).message;
          operation.status='failed';
          operation.error='Provisioning failed. Check your bot list before retrying.';
          log.warn('[portal] register auto failed',{ err: msg,stack: (err as Error).stack?.split('\n').slice(0,6).join(' | ') });
          if(!asyncCreation) res.status(500).send(renderRegisterForm({
            session,role: roleOf(session),publicBaseUrl: cfg.publicBaseUrl,azureResourceGroup: cfg.azureResourceGroup,presets: presetManifest,mode: 'auto',
            error: operation.error,
            formValues: bodyFormValues(body),
          }));
        } finally {
          operation.finishedAt=Date.now();
        }
      };
      if (asyncCreation) {
        void provision().catch(err => log.warn('[portal] register background failure', { requestId: operation.id, err: String(err) }));
      } else {
        await provision();
      }
    },
  );

  // ---- bot icons (color + outline) ----
  // Thumbnails are served through the existing owner/admin gate, rather
  // than exposing registry-uploaded icon bytes as public static files.
  const serveBotIcon = (kind: 'color' | 'outline'): import('express').RequestHandler => async (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    const bot = repo.getByBotAppId(String(req.params.botAppId));
    if (!bot) {
      res.status(404).send('unknown bot');
      return;
    }
    if (!canManage(session, bot, cfg, dbAdminsNow())) {
      res.status(403).send('forbidden');
      return;
    }
    try {
      const icon = await resolveTeamsIcon(bot, kind, {
        fallbackOnly: String(req.query.fallback ?? '') === '1',
      });
      res.setHeader('Cache-Control', 'private, no-store');
      res.type('png').send(icon.bytes);
    } catch (err) {
      log.warn('[portal] bot icon failed', {
        botAppId: bot.botAppId,
        kind,
        err: (err as Error).message,
      });
      res.status(500).send('icon unavailable');
    }
  };
  router.get('/bots/:botAppId/icon/color', serveBotIcon('color'));
  router.get('/bots/:botAppId/icon/outline', serveBotIcon('outline'));

  // ---- edit bot display name & icons ----
  router.get('/bots/:botAppId/appearance', async (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    await repo.reload();
    const bot = repo.getByBotAppId(String(req.params.botAppId));
    if (!bot) {
      res.status(404).json({ error: 'No such bot' });
      return;
    }
    if (!canManage(session, bot, cfg, dbAdminsNow())) {
      res.status(403).json({ error: 'Not your bot' });
      return;
    }
    if (bot.status !== 'active' && bot.status !== 'disabled') {
      res.status(409).json({ error: `This bot cannot be edited while ${bot.status}.` });
      return;
    }
    res.json({
      botAppId: bot.botAppId,
      displayName: bot.displayName,
      revision: bot.revision,
      presetSlug: bot.presetSlug ?? null,
      hasCustomColorIcon: Boolean(bot.iconColor),
      hasCustomOutlineIcon: Boolean(bot.iconOutline),
      maxDisplayNameLength: BOT_DISPLAY_NAME_MAX_LENGTH,
      presets: presetManifest,
    });
  });

  router.get('/bots/:botAppId/edit', portalRouting.page, async (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    await repo.reload();
    const bot = repo.getByBotAppId(String(req.params.botAppId));
    if (!bot) {
      res.status(404).send(renderErrorPage({ session, status: 404, message: 'No such bot', ...errArgs(session) }));
      return;
    }
    if (!canManage(session, bot, cfg, dbAdminsNow())) {
      res.status(403).send(renderErrorPage({ session, status: 403, message: 'Not your bot', ...errArgs(session) }));
      return;
    }
    if (bot.status !== 'active' && bot.status !== 'disabled') {
      res.status(409).send(renderErrorPage({
        session, status: 409,
        message: `This bot cannot be edited while ${bot.status}.`,
        ...errArgs(session),
      }));
      return;
    }
    res.send(renderBotEditForm({
      session,
      bot,
      workspace: ownerWorkspace(session, res),
      role: roleOf(session),
      isAdmin: isAdminNow(session),
      presets: presetManifest,
    }));
  });

  router.post(
    '/bots/:botAppId/edit',
    async (req, res, next) => {
      try {
        const session = (req as { session?: PortalSession }).session!;
        const wantsJson = (req.get('accept') || '').includes('application/json');
        await repo.reload();
        const bot = repo.getByBotAppId(String(req.params.botAppId));
        if (!bot) {
          if (wantsJson) { res.status(404).json({ error: 'No such bot' }); return; }
          res.status(404).send(renderErrorPage({ session, status: 404, message: 'No such bot', ...errArgs(session) }));
          return;
        }
        if (!canManage(session, bot, cfg, dbAdminsNow())) {
          if (wantsJson) { res.status(403).json({ error: 'Not your bot' }); return; }
          res.status(403).send(renderErrorPage({ session, status: 403, message: 'Not your bot', ...errArgs(session) }));
          return;
        }
        if (bot.status !== 'active' && bot.status !== 'disabled') {
          const message = `This bot cannot be edited while ${bot.status}.`;
          if (wantsJson) { res.status(409).json({ error: message }); return; }
          res.status(409).send(renderErrorPage({ session, status: 409, message, ...errArgs(session) }));
          return;
        }
        next();
      } catch (err) {
        next(err);
      }
    },
    limitIconUpload,
    upload.fields([
      { name: 'iconColor', maxCount: 1 },
      { name: 'iconOutline', maxCount: 1 },
    ]),
    async (req, res) => {
      const session = (req as { session?: PortalSession }).session!;
      const wantsJson = (req.get('accept') || '').includes('application/json');
      const botAppId = String(req.params.botAppId);
      try {
        const body = req.body as Record<string, unknown>;
        const rawIconMode = String(body['iconMode-edit'] ?? 'keep').trim();
        const formIconMode = (rawIconMode === 'keep' || rawIconMode === 'preset' || rawIconMode === 'upload')
          ? rawIconMode
          : 'keep';
        const rawSlug = String(body.presetSlug ?? '').trim();

        const sendSuccess = (redirect: string, extra?: Record<string, unknown>): void => {
          if (wantsJson) res.status(200).json({ status: 'succeeded', redirect, ...(extra ?? {}) });
          else res.redirect(redirect);
        };
        const renderEditError = (statusCode: number, message: string, latestBot: BotRecord | null): void => {
          if (wantsJson) {
            res.status(statusCode).json({
              error: message,
              ...(latestBot?.revision ? { revision: latestBot.revision } : {}),
            });
            return;
          }
          if (!latestBot) {
            res.status(statusCode).send(renderErrorPage({ session, status: statusCode, message, ...errArgs(session) }));
            return;
          }
          res.status(statusCode).send(renderBotEditForm({
            session,
            bot: latestBot,
            role: roleOf(session),
            isAdmin: isAdminNow(session),
            presets: presetManifest,
            error: message,
            formValues: {
              displayName: String(body.displayName ?? latestBot.displayName),
              iconMode: formIconMode,
              presetSlug: rawSlug || latestBot.presetSlug || '',
            },
          }));
        };

        const initialBot = repo.getByBotAppId(botAppId);
        if (!initialBot) { renderEditError(404, 'No such bot', null); return; }
        if (!canManage(session, initialBot, cfg, dbAdminsNow())) { renderEditError(403, 'Not your bot', null); return; }

        let displayName: string;
        try {
          displayName = normalizeBotDisplayName(String(body.displayName ?? ''));
        } catch (err) {
          renderEditError(400, (err as Error).message, initialBot);
          return;
        }

        const expectedRevision = String(body.revision ?? '').trim();
        if (!expectedRevision || expectedRevision !== initialBot.revision) {
          renderEditError(409, 'This bot was updated elsewhere. Review the current values and try again.', initialBot);
          return;
        }

        if (rawIconMode !== 'keep' && rawIconMode !== 'preset' && rawIconMode !== 'upload') {
          renderEditError(400, 'Choose a valid icon option.', initialBot);
          return;
        }

        const preserveExistingOutline = async (bot: BotRecord): Promise<Buffer | null> => {
          if (bot.iconOutline) return bot.iconOutline;
          if (!bot.presetSlug) return null;
          const existing = await resolveTeamsIcon(bot, 'outline');
          return existing.source === 'preset' ? processTeamsIcon(existing.bytes, 'outline') : null;
        };

        let nextPresetSlug: string | null = initialBot.presetSlug;
        let nextIconColor: Buffer | null = initialBot.iconColor;
        let nextIconOutline: Buffer | null = initialBot.iconOutline;
        let appearancePatch: {
          displayName: string;
          iconColor?: Buffer | null;
          iconOutline?: Buffer | null;
          presetSlug?: string | null;
        } = { displayName };

        if (rawIconMode === 'preset') {
          const known = presetManifest.some((p) => p.slug === rawSlug);
          if (!rawSlug || !/^[a-z0-9-]{1,40}$/.test(rawSlug) || !known) {
            renderEditError(400, 'Choose a valid preset icon, or select Keep current icons.', initialBot);
            return;
          }
          nextPresetSlug = rawSlug;
          nextIconColor = null;
          nextIconOutline = null;
          appearancePatch = { displayName, presetSlug: rawSlug, iconColor: null, iconOutline: null };
        } else if (rawIconMode === 'upload') {
          const upColor = pickFile(req, 'iconColor');
          const upOutline = pickFile(req, 'iconOutline');
          if (!upColor && !upOutline) {
            renderEditError(400, 'Upload a color icon, an outline icon, or choose Keep current icons.', initialBot);
            return;
          }
          try {
            let processedColor: Buffer | null;
            if (upColor) {
              processedColor = await processTeamsIcon(upColor, 'color');
            } else if (initialBot.iconColor) {
              processedColor = initialBot.iconColor;
            } else if (initialBot.presetSlug) {
              const existing = await resolveTeamsIcon(initialBot, 'color');
              processedColor = existing.source === 'preset' ? await processTeamsIcon(existing.bytes, 'color') : null;
            } else {
              processedColor = null;
            }
            const processedOutline = upOutline
              ? await processTeamsIcon(upOutline, 'outline')
              : await preserveExistingOutline(initialBot);
            nextPresetSlug = null;
            nextIconColor = processedColor;
            nextIconOutline = processedOutline;
            appearancePatch = {
              displayName,
              presetSlug: null,
              iconColor: upColor ? processedColor : (initialBot.iconColor ? undefined : processedColor),
              iconOutline: upOutline ? processedOutline : (initialBot.iconOutline ? undefined : processedOutline),
            };
          } catch (err) {
            log.warn('[portal] edit upload icon rejected', {
              botAppId: initialBot.botAppId,
              colorUploadBytes: upColor?.length ?? 0,
              outlineUploadBytes: upOutline?.length ?? 0,
              err: (err as Error).message,
            });
            renderEditError(err instanceof TeamsIconBusyError ? 503 : 400, (err as Error).message, initialBot);
            return;
          }
        }

        // Release upload concurrency slot before slow Azure ARM / Table writes.
        releaseIconUpload(req);

        await serializeAppearanceEdit(botAppId, async () => {
          await repo.reload();
          const bot = repo.getByBotAppId(botAppId);
          if (!bot) { renderEditError(404, 'No such bot', null); return; }
          if (!canManage(session, bot, cfg, dbAdminsNow())) { renderEditError(403, 'Not your bot', null); return; }
          if (bot.status !== 'active' && bot.status !== 'disabled') {
            renderEditError(409, `This bot cannot be edited while ${bot.status}.`, bot);
            return;
          }
          if (bot.revision !== expectedRevision) {
            renderEditError(409, 'This bot was updated elsewhere. Review the current values and try again.', bot);
            return;
          }

          const sameBuf = (a: Buffer | null, b: Buffer | null): boolean =>
            (a === null && b === null) || (a !== null && b !== null && a.equals(b));
          const hasChanges = displayName !== bot.displayName
            || nextPresetSlug !== bot.presetSlug
            || !sameBuf(nextIconColor, bot.iconColor)
            || !sameBuf(nextIconOutline, bot.iconOutline);

          if (!hasChanges) {
            sendSuccess('/portal/bots/' + encodeURIComponent(bot.botAppId)
              + '?flash=' + encodeURIComponent('No changes to save.')
              + '&flash_kind=ok', {
              changed: false,
              bot: {
                displayName: bot.displayName,
                revision: bot.revision,
                presetSlug: bot.presetSlug ?? null,
                manifestRevision: bot.manifestRevision ?? 0,
                updatedAt: bot.updatedAt,
              },
            });
            return;
          }

          // Update the Azure Bot resource first for auto-provisioned bots so a
          // cloud failure never leaves the registry ahead of Azure.
          let azurePrevious: { previousDisplayName: string; previousIconUrl?: string } | null = null;
          const shouldUpdateAzure = bot.provisioningMode === 'auto'
            && Boolean(bot.azureBotName)
            && typeof azure.updateAzureBot === 'function';
          let oldAzureIcon: Buffer | null = null;
          let nextAzureIcon: Buffer | null = null;
          if (shouldUpdateAzure) {
            try {
              oldAzureIcon = (await resolveTeamsIcon(bot, 'color')).bytes;
              nextAzureIcon = (await resolveTeamsIcon({
                presetSlug: nextPresetSlug,
                iconColor: nextIconColor,
                iconOutline: nextIconOutline,
              }, 'color')).bytes;
              azurePrevious = await azure.updateAzureBot!({
                botName: bot.azureBotName,
                resourceId: bot.azureBotResourceId,
                displayName,
                iconColor: nextAzureIcon,
              });
            } catch (err) {
              log.warn('[portal] edit azure bot update failed', {
                botAppId: bot.botAppId,
                azureBotName: bot.azureBotName,
                err: (err as Error).message,
              });
              renderEditError(502, 'Could not update the Azure Bot resource. No changes were saved; please try again.', bot);
              return;
            }
          }

          let saved: BotRecord;
          try {
            const result = await repo.updateAppearance(bot.botAppId, appearancePatch, expectedRevision);
            saved = result.bot;
          } catch (err) {
            const isConflict = err instanceof BotRevisionConflictError;
            let fresh: BotRecord | null = bot;
            if (isConflict) {
              try {
                await repo.reload();
                fresh = repo.getByBotAppId(bot.botAppId) ?? bot;
              } catch (reloadErr) {
                log.warn('[portal] edit conflict reload failed', {
                  botAppId: bot.botAppId,
                  err: (reloadErr as Error).message,
                });
              }
            }
            let rollbackFailed = false;
            if (azurePrevious && shouldUpdateAzure && oldAzureIcon) {
              try {
                if (isConflict && fresh && fresh.revision !== expectedRevision) {
                  // Reconcile Azure to the freshly reloaded authoritative row so a
                  // stale writer never clobbers another worker's committed edit.
                  const authoritativeIcon = (await resolveTeamsIcon(fresh, 'color')).bytes;
                  await azure.updateAzureBot!({
                    botName: bot.azureBotName,
                    resourceId: bot.azureBotResourceId,
                    displayName: fresh.displayName,
                    iconColor: authoritativeIcon,
                  });
                } else {
                  await azure.updateAzureBot!({
                    botName: bot.azureBotName,
                    resourceId: bot.azureBotResourceId,
                    displayName: azurePrevious.previousDisplayName,
                    iconColor: oldAzureIcon,
                    iconUrlOverride: azurePrevious.previousIconUrl,
                  });
                }
                log.info('[portal] edit azure bot rolled back after registry failure', {
                  botAppId: bot.botAppId,
                  azureBotName: bot.azureBotName,
                  reconciledConflict: isConflict,
                });
              } catch (rollbackErr) {
                rollbackFailed = true;
                log.error('[portal] edit azure bot rollback failed', {
                  botAppId: bot.botAppId,
                  azureBotName: bot.azureBotName,
                  err: (rollbackErr as Error).message,
                });
              }
            }
            if (isConflict) {
              renderEditError(
                409,
                rollbackFailed
                  ? 'This bot changed elsewhere and rolling back the Azure Bot resource failed. Reload and retry to resynchronize.'
                  : 'This bot was updated elsewhere. Review the current values and try again.',
                fresh,
              );
              return;
            }
            log.warn('[portal] edit registry update failed', {
              botAppId: bot.botAppId,
              rollbackFailed,
              err: (err as Error).message,
            });
            renderEditError(
              500,
              rollbackFailed
                ? 'Could not save bot settings and rolling back the Azure Bot resource failed. Retry to resynchronize.'
                : 'Could not save bot settings. No changes were kept; please try again.',
              bot,
            );
            return;
          }

          onRegistryChange();

          let nextTeamsAppVersion: string | undefined;
          let versionNote = '';
          try {
            const templateRaw = await adminSettings.readTeamsManifestTemplate();
            const parsed = JSON.parse(templateRaw) as { version?: unknown };
            if (typeof parsed.version === 'string') {
              nextTeamsAppVersion = bumpManifestVersion(parsed.version, saved.manifestRevision);
              versionNote = ` (Teams package v${nextTeamsAppVersion})`;
            }
          } catch {
            // Best-effort version resolution; download route computes authoritative version.
          }

          // Push updated display name, color icon & Teams package version to any live connected agent.
          if (deps.pushBotProfile) {
            try {
              const resolvedColor = nextAzureIcon ?? (await resolveTeamsIcon(saved, 'color')).bytes;
              deps.pushBotProfile(saved.botAppId, {
                displayName: saved.displayName,
                iconColorBase64: resolvedColor.toString('base64'),
                ...(nextTeamsAppVersion ? { teamsAppVersion: nextTeamsAppVersion, teamsAppUpdateReason: 'branding' as const } : {}),
                updatedAt: saved.updatedAt,
              });
            } catch (err) {
              log.warn('[portal] edit live agent profile push failed', {
                botAppId: saved.botAppId,
                err: (err as Error).message,
              });
            }
          }

          log.info('[portal-audit] bot appearance updated', {
            botAppId: saved.botAppId,
            actorOid: session.oid,
            displayName: saved.displayName,
            iconMode: rawIconMode,
            manifestRevision: saved.manifestRevision,
          });
          sendSuccess('/portal/bots/' + encodeURIComponent(saved.botAppId)
            + '?updated=1&flash=' + encodeURIComponent(
              `Updated "${saved.displayName}"${versionNote}. Download the updated Teams package below and upload or update it in Teams for Teams-visible branding to change.`,
            )
            + '&flash_kind=ok', {
            changed: true,
            bot: {
              displayName: saved.displayName,
              revision: saved.revision,
              presetSlug: saved.presetSlug ?? null,
              manifestRevision: saved.manifestRevision ?? 0,
              teamsAppVersion: nextTeamsAppVersion ?? null,
              updatedAt: saved.updatedAt,
            },
          });
        });
      } finally {
        releaseIconUpload(req);
      }
    },
  );

  router.get('/bots/:botAppId/presence-events', async (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    await repo.reload();
    const bot = repo.getByBotAppId(String(req.params.botAppId));
    if (!bot) {
      res.status(404).json({ error: 'BOT_NOT_FOUND' });
      return;
    }
    if (bot.ownerOid !== session.oid && !isAdminNow(session)) {
      res.status(403).json({ error: 'OWNER_OR_ADMIN_ONLY' });
      return;
    }
    const rawLimit = req.query.limit;
    const limit = rawLimit === undefined ? 25
      : typeof rawLimit === 'string' && /^[1-9]\d*$/.test(rawLimit) ? Number(rawLimit) : NaN;
    const cursor = req.query.cursor;
    if (!Number.isInteger(limit) || limit < 1 || limit > 100
      || (cursor !== undefined && (typeof cursor !== 'string' || !cursor))) {
      res.status(400).json({ error: 'INVALID_REQUEST', message: 'Limit must be an integer from 1 to 100; cursor must be a nonempty string.' });
      return;
    }
    if (!deps.presenceHistory) {
      res.status(503).json({ error: 'HISTORY_UNAVAILABLE' });
      return;
    }
    try {
      res.json(await deps.presenceHistory.list(bot.botAppId, {
        limit, ...(typeof cursor === 'string' ? { cursor } : {}),
      }));
    } catch (err) {
      if (!(err instanceof PresenceHistoryCursorError)) throw err;
      res.status(400).json({ error: 'INVALID_CURSOR', message: err.message });
    }
  });

  // ---- bot detail ----
  router.get('/bots/:botAppId', portalRouting.page, async (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    const bot = repo.getByBotAppId(String(req.params.botAppId));
    if (!bot) {
      res.status(404).send(renderErrorPage({ session, status: 404, message: 'No such bot', role: roleOf(session), isAdmin: isAdminNow(session) }));
      return;
    }
    if (!canManage(session, bot, cfg, dbAdminsNow())) {
      res.status(403).send(renderErrorPage({ session, status: 403, message: 'Not your bot', role: roleOf(session), isAdmin: isAdminNow(session) }));
      return;
    }
    const flash = parseFlash(req.query.flash, req.query.flash_kind);
    const admin = isAdminNow(session);
    const isOwner = bot.ownerOid === session.oid;
    const releaseVersions = await readAgentReleaseVersions(cfg.agentDistributionUrl);
    res.send(renderBotDetail({
      session,
      bot,
      workspace: ownerWorkspace(session, res),
      isOwner,
      presenceNotificationsGloballyEnabled: (await adminSettings.reload(true)).presenceNotificationsEnabled,
      canDeprovision: true,
      isAdmin: admin,
      role: roleOf(session),
      connection: getConnectionInfo(bot.botAppId),
      publicBaseUrl: cfg.publicBaseUrl,
      azureResourceGroup: cfg.azureResourceGroup,
      latestAgentVersion: releaseVersions.stable,
      latestPreviewVersion: releaseVersions.preview,
      appearanceUpdated: String(req.query.updated ?? '') === '1',
      flash,
    }));
  });

  router.post(
    '/network/bots/:botAppId/capability-card',
    portalRouting.page,
    express.json({ limit: '4kb' }),
    async (req, res) => {
      const session = (req as { session?: PortalSession }).session!;
      if (!networkEligible(session)) {
        res.status(403).json({ error: 'FORBIDDEN', message: 'Twin Peer Network is not enabled for this account.' });
        return;
      }
      const botAppId = String(req.params.botAppId);
      res.set('Cache-Control', 'private, no-store');
      const serviceKey = req.body?.environment === 'test' ? 'test'
        : req.body?.environment === 'prod' || req.body?.environment === undefined ? 'prod' : null;
      if (!serviceKey) {
        res.status(400).json({ error: 'INVALID_SETTING', message: 'environment must be prod or test.' });
        return;
      }
      await repo.reload();
      const bot = repo.getByBotAppId(botAppId);
      if (!bot) {
        res.status(404).json({ error: 'NOT_FOUND', message: 'No such bot.' });
        return;
      }
      if (bot.ownerOid !== session.oid) {
        res.status(403).json({ error: 'FORBIDDEN', message: 'Only the bot owner can change its capability card.' });
        return;
      }
      const expectedVersion = req.body?.expectedVersion;
      if (!Number.isInteger(expectedVersion) || expectedVersion < 0) {
        res.status(400).json({ error: 'INVALID_CARD', message: 'Missing or invalid capability card version.' });
        return;
      }
      if (!deps.writePeerCapabilityCard) {
        res.status(503).json({ error: 'PEER_UNAVAILABLE', message: 'Twin Peer capability card storage is unavailable.' });
        return;
      }
      let normalized: ReturnType<typeof normalizeCapabilityCard>;
      try {
        normalized = normalizeCapabilityCard({
          capabilities: req.body?.capabilities,
          interests: req.body?.interests,
          availability: req.body?.availability,
          published: req.body?.published,
        });
      } catch (err) {
        res.status(400).json({
          error: 'INVALID_CARD',
          message: err instanceof Error ? err.message : 'Invalid capability card.',
        });
        return;
      }
      try {
        if (bot.capabilityCard) {
          const migrated = deps.readPeerCapabilityCard
            ? await deps.readPeerCapabilityCard(botAppId)
            : undefined;
          if (!migrated) {
            throw new Error('Legacy capability card migration is not yet confirmed by Twin Peer');
          }
        }
        const saved = await deps.writePeerCapabilityCard(botAppId, {
          expectedVersion,
          capabilities: normalized.capabilities,
          interests: normalized.interests,
          availability: normalized.availability,
          published: normalized.published,
        }, serviceKey);
        log.info('[portal-audit] capability_card_saved', {
          botAppId,
          ownerOid: session.oid,
          published: saved.published,
          version: saved.version,
          storageAuthority: 'peer-service',
          outcome: 'succeeded',
        });
        res.json({ capabilityCard: saved });
      } catch (err) {
        const conflict = err instanceof Error && /HTTP 409|version conflict/i.test(err.message);
        const validation = err instanceof Error && /HTTP 400/.test(err.message);
        const status = conflict ? 409 : validation ? 400 : 503;
        log.warn('[portal-audit] capability_card_saved', {
          botAppId,
          ownerOid: session.oid,
          outcome: 'rejected',
          storageAuthority: 'peer-service',
          err: err instanceof Error ? err.stack : String(err),
        });
        res.status(status).json({
          error: conflict ? 'VERSION_CONFLICT' : validation ? 'INVALID_CARD' : 'PEER_UNAVAILABLE',
          message: conflict
            ? 'Capability card changed elsewhere. Reload and try again.'
            : validation
              ? err.message
              : 'Twin Peer did not save the capability card. No Relay copy was created.',
        });
      }
    },
  );

  // ---- owner bot availability (OWNER ONLY) ----
  const setOwnerStatus = (status: 'active' | 'disabled') =>
    async (req: import('express').Request, res: import('express').Response): Promise<void> => {
      const session = (req as { session?: PortalSession }).session!;
      await repo.reload();
      const bot = repo.getByBotAppId(String(req.params.botAppId));
      if (!bot) {
        res.status(404).send(renderErrorPage({ session, status: 404, message: 'No such bot', ...errArgs(session) }));
        return;
      }
      if (bot.ownerOid !== session.oid) {
        res.status(403).send(renderErrorPage({ session, status: 403, message: 'Owner only', ...errArgs(session) }));
        return;
      }
      const revision = scalar((req.body as { revision?: unknown }).revision);
      if (typeof revision !== 'string' || !revision) {
        res.status(400).send(renderErrorPage({ session, status: 400, message: 'Missing bot revision', ...errArgs(session) }));
        return;
      }
      try {
        const saved = await repo.setStatus(bot.botAppId, status, revision);
        if (!saved) throw new Error('bot disappeared');
        const effectiveEnabled = effectiveBotEnabled(saved);
        if (!effectiveEnabled) kickBot(saved.botAppId, 'BOT_DISABLED');
        log.info('[portal-audit] bot_enabled', {
          botAppId: saved.botAppId,
          actorType: 'owner',
          reason: 'owner_request',
          effectiveEnabled,
          outcome: 'succeeded',
        });
        res.redirect('/portal/bots/' + encodeURIComponent(saved.botAppId)
          + '?flash=' + encodeURIComponent('Availability saved.') + '&flash_kind=ok');
      } catch (err) {
        const conflict = err instanceof BotRevisionConflictError;
        log.info('[portal-audit] bot_enabled', {
          botAppId: bot.botAppId,
          actorType: 'owner',
          reason: conflict ? 'revision_conflict' : 'write_failed',
          effectiveEnabled: effectiveBotEnabled(bot),
          outcome: 'rejected',
        });
        res.status(conflict ? 409 : 500).send(renderErrorPage({
          session,
          status: conflict ? 409 : 500,
          message: conflict ? 'Bot settings changed elsewhere. Reload and try again.' : 'Bot settings could not be saved.',
          ...errArgs(session),
        }));
      }
    };
  router.post('/bots/:botAppId/disable', express.urlencoded({ extended: false }), setOwnerStatus('disabled'));
  router.post('/bots/:botAppId/enable', express.urlencoded({ extended: false }), setOwnerStatus('active'));

  const presencePreference: import('express').RequestHandler = async (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    const botAppId = String(req.params.botAppId);
    const json = req.method === 'GET' || Boolean(req.get('accept')?.includes('application/json'));
    res.setHeader('Cache-Control', 'no-store');
    let snapshot: { enabled: boolean; adminEnabled: boolean; revision: string } | undefined;
    const readSnapshot = async () => {
      snapshot = undefined;
      await repo.reload();
      const bot = repo.getByBotAppId(botAppId);
      if (!bot) return 404;
      if (bot.ownerOid !== session.oid) return 403;
      const adminEnabled = await adminSettings.readPresenceNotificationsEnabled();
      snapshot = { enabled: bot.presenceNotificationsEnabled, adminEnabled, revision: bot.revision };
      return 200;
    };
    const reject = (status: number, error: string, message: string) => {
      if (json) res.status(status).json({ ok: false, error, message, ...snapshot });
      else res.status(status).send(renderErrorPage({ session, status, message, ...errArgs(session) }));
    };
    try {
      const status = await readSnapshot();
      if (status !== 200) {
        reject(status, status === 403 ? 'OWNER_ONLY' : 'BOT_NOT_FOUND', status === 403 ? 'Owner only' : 'No such bot');
        return;
      }
      if (req.method === 'GET') {
        res.json(snapshot);
        return;
      }
      const enabled = presenceEnabledValue(req.body?.enabled);
      const revision = scalar(req.body?.revision);
      if (enabled === null || typeof revision !== 'string' || !revision) {
        reject(400, 'INVALID_REQUEST', 'Choose a presence preference and supply the bot revision.');
        return;
      }
      // No asynchronous work between this durable gate read and the conditional write.
      snapshot!.adminEnabled = await adminSettings.readPresenceNotificationsEnabled();
      if (!snapshot!.adminEnabled) {
        reject(403, 'FEATURE_DISABLED', 'Presence notifications are disabled by the administrator. Your preference is unchanged.');
        return;
      }
      await repo.setPresenceNotificationsEnabled(botAppId, enabled, revision);
      deps.onPresenceSettingsChanged?.(botAppId);
      // A gate flip during persistence cannot undo the write. Report the durable
      // preference and current gate rather than claiming it was rejected.
      const savedStatus = await readSnapshot();
      if (savedStatus !== 200) {
        reject(savedStatus, savedStatus === 403 ? 'OWNER_ONLY' : 'BOT_NOT_FOUND', savedStatus === 403 ? 'Owner only' : 'No such bot');
        return;
      }
      if (json) res.json({ ok: true, ...snapshot });
      else res.redirect('/portal/bots/' + encodeURIComponent(botAppId)
        + '?flash=' + encodeURIComponent('Presence preference saved.') + '&flash_kind=ok');
    } catch (err) {
      const status = err instanceof BotRevisionConflictError ? 409 : 503;
      log.warn('[portal] presence preference save failed', {
        botAppId, status, err: err instanceof Error ? err.stack : String(err),
      });
      try { await readSnapshot(); } catch { /* No reliable snapshot while storage is unavailable. */ }
      reject(status, status === 409 ? 'REVISION_CONFLICT' : 'PRESENCE_UNAVAILABLE',
        status === 409 ? 'Bot settings changed elsewhere. Reload and try again.'
          : 'Presence preference could not be confirmed. Reload to check the current setting.');
    }
  };
  router.get('/bots/:botAppId/presence-notifications', presencePreference);
  router.post('/bots/:botAppId/presence-notifications', express.json(), express.urlencoded({ extended: false }), presencePreference);

  // ---- combined Teams sideload + local-agent bundle ----
  // Same zip is dropped on Teams (uses manifest.json + icons) and on
  // twin-main's /onboard (uses twin-config.json). See teams-zip.ts.
  router.get('/bots/:botAppId/teams-zip', async (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    const bot = repo.getByBotAppId(req.params.botAppId);
    if (!bot) {
      res.status(404).send(renderErrorPage({ session, status: 404, message: 'No such bot', ...errArgs(session) }));
      return;
    }
    if (!canManage(session, bot, cfg, dbAdminsNow())) {
      res.status(403).send(renderErrorPage({ session, status: 403, message: 'Not your bot', ...errArgs(session) }));
      return;
    }
    // Risk-warning gate (the bot is internal-use only). Without an explicit
    // confirmation, show the interstitial page instead of the bytes. The JS
    // <dialog> navigates here with confirmed=1; a no-JS user clicks through the
    // page. Prompts every time — no "don't show again" state is kept.
    if (String(req.query.confirmed ?? '') !== '1') {
      res.send(renderZipConfirmPage({ session, botAppId: bot.botAppId, displayName: bot.displayName, ...errArgs(session) }));
      return;
    }
    try {
      const host = new URL(cfg.publicBaseUrl).hostname;
      const { buffer, appVersion } = await buildTeamsZip({
        bot,
        botHostname: host,
        cfg,
        issuedToOid: session.oid,
        teamsManifestTemplate: await adminSettings.readTeamsManifestTemplate(),
      });
      res.setHeader('Content-Type', 'application/zip');
      res.setHeader('Content-Disposition', zipContentDisposition(bot.displayName, appVersion));
      res.send(buffer);
      log.info('[portal] bot zip downloaded', {
        botAppId: bot.botAppId,
        by: session.oid.slice(0, 8),
      });
    } catch (err) {
      log.warn('[portal] bot zip failed', { err: (err as Error).message });
      res.status(500).send(renderErrorPage({ session, status: 500, message: 'The Teams package could not be generated. Please retry.', ...errArgs(session) }));
    }
  });

  // ---- update (OWNER ONLY) ----
  // Remote "Update" button on the bot list. Pushes an update+restart command
  // down the bot's WS to the owner's machine. Strictly owner-gated: this runs
  // `twin update` + restart on someone's personal machine, so an admin must NOT
  // be able to trigger it on another user's bot. Also re-checks the agent's
  // advertised `update` capability server-side (the UI already hides the button
  // for agents that lack it, but never trust the client).
  router.post('/bots/:botAppId/update', async (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    // The bot-list button posts with Accept: application/json (async in-place
    // flow); the plain no-JS form posts without it and gets the 302 + flash.
    const wantsJson = (req.get('accept') || '').includes('application/json');
    const bot = repo.getByBotAppId(req.params.botAppId);
    if (!bot) {
      if (wantsJson) { res.status(404).json({ ok: false, error: 'No such bot' }); return; }
      res.status(404).send(renderErrorPage({ session, status: 404, message: 'No such bot', ...errArgs(session) }));
      return;
    }
    if (bot.ownerOid !== session.oid) {
      if (wantsJson) { res.status(403).json({ ok: false, error: 'Owner only — you can only update your own bot' }); return; }
      res.status(403).send(renderErrorPage({ session, status: 403, message: 'Owner only — you can only update your own bot', ...errArgs(session) }));
      return;
    }
    const redirectBack = (msg: string, kind: 'ok' | 'error'): void => {
      res.redirect('/portal?flash=' + encodeURIComponent(msg) + '&flash_kind=' + kind);
    };
    const conn = getConnectionInfo(bot.botAppId);
    if (!conn.connected) {
      if (wantsJson) { res.status(409).json({ ok: false, error: 'Machine is offline — start the local agent, then try Update again.' }); return; }
      redirectBack('Machine is offline — start the local agent, then try Update again.', 'error');
      return;
    }
    const supportsUpdate = Array.isArray(conn.caps) && conn.caps.includes('update');
    if (!supportsUpdate) {
      if (wantsJson) { res.status(409).json({ ok: false, error: "This agent's version doesn't support remote update." }); return; }
      redirectBack("This agent's version doesn't support remote update. Update it on the machine (run `twin update`) first.", 'error');
      return;
    }
    const { stable } = await readAgentReleaseVersions(cfg.agentDistributionUrl);
    const running = conn.agentVersion ?? null;
    if (running && stable && compareAgentVersions(running, stable) === 1) {
      const msg = `This bot is running v${running}, which is newer than Stable v${stable}. Portal remote update targets Stable; update Preview from the local Console.`;
      if (wantsJson) { res.status(409).json({ ok: false, error: msg }); return; }
      redirectBack(msg, 'error');
      return;
    }
    const delivered = sendCommand(bot.botAppId, 'update');
    log.info('[portal] update command', { botAppId: bot.botAppId, by: session.oid.slice(0, 8), delivered });
    if (delivered) {
      if (wantsJson) { res.status(202).json({ ok: true, delivered: true, current: conn.agentVersion ?? null, message: 'Update triggered' }); return; }
      redirectBack('Update triggered — the machine will run `twin update` + restart, briefly go offline, then reconnect on the new version.', 'ok');
    } else {
      if (wantsJson) { res.status(502).json({ ok: false, delivered: false, error: 'Could not reach the machine — it may have just disconnected.' }); return; }
      redirectBack('Could not reach the machine — it may have just disconnected. Try again in a moment.', 'error');
    }
  });

  // ---- reported version (OWNER ONLY, JSON) ----
  // Lightweight polling endpoint for the bot list's async Update button. Returns
  // the agent's currently-reported version (from the live WS handshake) plus the
  // latest promoted version, so the client can detect when an update has landed:
  // the agent restarts, reconnects on a NEW version, and this value flips.
  // Owner-gated exactly like the update route — never leaks other owners' bots.
  router.get('/bots/:botAppId/version', async (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    const bot = repo.getByBotAppId(req.params.botAppId);
    if (!bot) { res.status(404).json({ ok: false, error: 'No such bot' }); return; }
    if (bot.ownerOid !== session.oid) { res.status(403).json({ ok: false, error: 'Owner only' }); return; }
    const conn = getConnectionInfo(bot.botAppId);
    const { stable: latest, preview: previewLatest } = await readAgentReleaseVersions(cfg.agentDistributionUrl);
    const version = conn.connected ? (conn.agentVersion ?? null) : null;
    const supportsUpdate = Array.isArray(conn.caps) && conn.caps.includes('update');
    const versionStatus = classifyAgentVersion(version, latest, previewLatest);
    res.json({
      ok: true,
      connected: !!conn.connected,
      version,
      latest,
      previewLatest,
      updateAvailable: versionStatus.kind === 'update_available',
      supportsUpdate,
    });
  });

  // ---- guided deprovision (owner OR admin; only the owner may override incomplete checks) ----
  const retireBot: express.RequestHandler = async (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    res.set('Cache-Control', 'private, no-store');
    const id = String(req.params.botAppId);
    await repo.reload();
    const receipt = req.method === 'POST' ? null : repo.getRetirement(id);
    const bot = receipt?.bot ?? repo.getByBotAppId(id);
    if (!bot) {
      res.status(404).send(renderErrorPage({ session, status: 404, message: 'No such bot', ...errArgs(session) }));
      return;
    }
    if (!canManage(session, bot, cfg, dbAdminsNow())) {
      res.status(403).send(renderErrorPage({ session, status: 403, message: 'Not your bot', ...errArgs(session) }));
      return;
    }
    const show = (body: string, status = 200) => {
      res.status(status).send(shell(receipt ? 'Retirement summary' : 'Retire bot', session, body, { ...errArgs(session), showNetwork: showNetwork(session) }));
    };
    if (req.method !== 'POST') {
      show(receipt ? retirementSummary(bot, receipt.summary, session) : retirementForm(bot, session, 'check'));
      return;
    }
    const body = req.body ?? {};
    const checks = readChecklist(body);
    if (!checks || body.botAppId !== id || !bot.revision || body.revision !== bot.revision) {
      show(retirementForm(bot, session, 'check', undefined, 'Missing or outdated checks. Review the current bot and try again.'), 409);
      return;
    }
    if (body.step === 'edit' || body.step === 'review') {
      show(retirementForm(bot, session, body.step === 'edit' ? 'check' : 'confirm', checks));
      return;
    }
    const owner = bot.ownerOid === session.oid;
    if (needsFollowUp(checks) && (!owner || body.override !== 'accept')) {
      show(retirementForm(bot, session, 'confirm', checks, 'Resolve the remaining items or obtain an explicit owner override.'), owner ? 400 : 403);
      return;
    }
    if (body.step !== 'retire' || body.confirmName !== bot.displayName || !bot.displayName) {
      show(retirementForm(bot, session, 'confirm', checks, 'Enter the exact bot name to confirm removal.'), 400);
      return;
    }
    try {
      // Persist the checklist before disconnect, including when Azure cleanup only partially succeeds.
      const summary = JSON.stringify({ ...checks, reporter: owner ? 'Owner' : 'Admin' });
      const started = await repo.setStatus(id, 'deprovisioning', bot.revision, summary);
      if (!started) throw new Error('Bot disappeared before retirement');
      kickBot(id, 'DEPROVISIONED');
      onRegistryChange();

      if (bot.provisioningMode !== 'manual') {
        const removeResources = async () => {
          await azure.deleteAzureBot(bot.azureBotName, bot.azureBotResourceId);
          await azure.deleteUami(bot.uamiName, bot.uamiResourceId);
        };
        if (deps.identities) await deps.identities.deprovision(bot, removeResources);
        else {
          await azure.unassignIdentityFromThisWebApp(bot.uamiResourceId);
          await removeResources();
        }
      }
      if (!await repo.setStatus(id, 'deprovisioned', started.revision)) throw new Error('Bot disappeared during retirement');
      log.info('[portal] deprovisioned', { botAppId: id, by: session.oid.slice(0, 8), override: needsFollowUp(checks) });
      res.redirect(303, `/portal/bots/${encodeURIComponent(id)}/retire`);
    } catch (err) {
      log.warn('[portal] deprovision failed', { botAppId: id, errorType: err instanceof Error ? err.constructor.name : 'unknown' });
      const conflict = err instanceof BotRevisionConflictError;
      const message = err instanceof IdentityBindingAccessError
        ? 'Removal stopped because Azure could not access a managed identity (04606). Ask your Relay administrator to check identity bindings and permissions before retrying.'
        : 'Removal could not be confirmed. Check the current resource and bot status before retrying.';
      show(`<p class="flash error" role="alert">${message}</p>
        <a href="/portal/bots/${encodeURIComponent(id)}/retire">Check retirement status</a>`, conflict ? 409 : 500);
    }
  };
  // Older Relays treat any POST to /deprovision as destructive, even a checklist review.
  router.get('/bots/:botAppId/retire', portalRouting.page, retireBot);
  router.post('/bots/:botAppId/retire', express.urlencoded({ extended: false }), retireBot);

  // ---- admin: force-disconnect laptop ----
  router.post('/bots/:botAppId/kick', (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    if (!isAdminNow(session)) {
      res.status(403).send(renderErrorPage({ session, status: 403, message: 'Admin only', ...errArgs(session) }));
      return;
    }
    const bot = repo.getByBotAppId(req.params.botAppId);
    if (!bot) {
      res.status(404).send(renderErrorPage({ session, status: 404, message: 'No such bot', ...errArgs(session) }));
      return;
    }
    const kicked = kickBot(bot.botAppId, 'ADMIN_KICK');
    log.info('[portal] kick', { botAppId: bot.botAppId, by: session.oid.slice(0, 8), kicked });
    const msg = kicked
      ? 'Machine WS connection terminated. It will likely reconnect automatically.'
      : 'No active WS connection for this owner — nothing to kick.';
    const kind = kicked ? 'ok' : 'error';
    res.redirect('/portal/bots/' + encodeURIComponent(bot.botAppId) +
      '?flash=' + encodeURIComponent(msg) + '&flash_kind=' + kind);
  });

  // ---- admin: creator allowlist ----
  router.get('/admin/creators', portalRouting.page, (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    if (!isAdminNow(session)) {
      res.status(403).send(renderErrorPage({ session, status: 403, message: 'Admin only', ...errArgs(session) }));
      return;
    }
    const flash = parseFlash(req.query.flash, req.query.flash_kind);
    res.send(renderAdminCreators({
      session,
      showNetwork: showNetwork(session),
      peerEnabled,
      allowedCreators: settings.get().allowedCreators,
      networkUsers: settings.get().networkUsers ?? [],
      flash,
    }));
  });

  router.post('/admin/creators', express.urlencoded({ extended: false }), async (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    if (!isAdminNow(session)) {
      res.status(403).send(renderErrorPage({ session, status: 403, message: 'Admin only', ...errArgs(session) }));
      return;
    }
    const body = req.body as { allowedCreators?: unknown; networkUsers?: unknown };
    const saveCreators = Object.hasOwn(body, 'allowedCreators');
    const saveNetwork = Object.hasOwn(body, 'networkUsers');
    if ((!saveCreators && !saveNetwork)
      || (saveCreators && typeof body.allowedCreators !== 'string')
      || (saveNetwork && typeof body.networkUsers !== 'string')) {
      res.status(400).send(renderErrorPage({
        session, status: 400, message: 'Submit a text allowlist to save. An empty text value clears only that list.', ...errArgs(session),
      }));
      return;
    }
    const parseLines = (raw: unknown): string[] =>
      String(raw ?? '')
        .split(/\r?\n/)
        .map((line) => line.trim())
        .filter((line) => line.length > 0);
    const creators = parseLines(body.allowedCreators);
    const networkUsers = parseLines(body.networkUsers);
    if (saveCreators) await settings.setAllowedCreators(creators);
    if (saveNetwork) await settings.setNetworkUsers(networkUsers);
    let receptionFlash = '';
    let receptionFlashKind: 'ok' | 'error' = 'ok';
    if (saveNetwork && deps.syncPeerReceptionEligibility) {
      try {
        const result = await deps.syncPeerReceptionEligibility();
        if (result.enabled > 0) receptionFlash = ` Peer reception enabled for ${result.enabled} existing bot(s).`;
        if (result.failed > 0) {
          receptionFlash += ` ${result.failed} bot(s) could not be enabled and will retry on the next save or restart.`;
          receptionFlashKind = 'error';
        }
      } catch (err) {
        receptionFlash = ' Existing bot reception could not be synchronized and will retry on the next save or restart.';
        receptionFlashKind = 'error';
        log.warn('[portal] Network eligibility reception sync failed', {
          err: err instanceof Error ? err.stack : String(err),
        });
      }
    }
    log.info('[portal] creators updated', {
      by: session.oid.slice(0, 8),
      ...(saveCreators ? { count: creators.length } : {}),
      ...(saveNetwork ? { networkUsers: networkUsers.length } : {}),
    });
    const savedLabel = saveCreators && saveNetwork ? 'Allowlists saved.'
      : saveCreators ? 'Creator allowlist saved.' : 'Network allowlist saved.';
    res.redirect('/portal/admin/creators?flash=' + encodeURIComponent(`${savedLabel}${receptionFlash}`)
      + '&flash_kind=' + receptionFlashKind);
  });

  // Append one or more creators to the allowlist WITHOUT replacing it. The
  // textarea POST above overwrites the whole list; this one merges + dedupes,
  // which makes it safe for scripted/programmatic callers (e.g. automation
  // scripts hitting it with an AAD Bearer token). Accepts
  // either a urlencoded form field (the quick-add box) or a JSON body; in both
  // cases `creators` may be a single delimited string or an array of strings.
  // Content-negotiates: JSON callers get a JSON summary, form callers get the
  // usual flash redirect. Admin-gated like every other /admin route.
  router.post('/admin/creators/add', express.json(), express.urlencoded({ extended: false }), async (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    const accept = String(req.headers.accept ?? '');
    const contentType = String(req.headers['content-type'] ?? '');
    const wantsJson =
      req.query.format === 'json' ||
      accept.includes('application/json') ||
      contentType.includes('application/json');

    if (!isAdminNow(session)) {
      if (wantsJson) {
        res.status(403).json({ error: 'admin only' });
        return;
      }
      res.status(403).send(renderErrorPage({ session, status: 403, message: 'Admin only', ...errArgs(session) }));
      return;
    }

    const body = req.body as { creators?: unknown };
    const raw = Array.isArray(body.creators)
      ? body.creators.map((x) => String(x))
      : String(body.creators ?? '').split(/[\s,]+/);
    const candidates = raw.map((s) => s.trim()).filter((s) => s.length > 0);
    const valid = candidates.filter((c) => isValidCreatorEntry(c));
    const invalid = candidates.filter((c) => !isValidCreatorEntry(c));

    if (valid.length === 0) {
      const msg = candidates.length === 0
        ? 'No creators supplied.'
        : `No valid creators (rejected: ${invalid.join(', ')}).`;
      if (wantsJson) {
        res.status(400).json({ error: msg, added: [], alreadyPresent: [], invalid });
        return;
      }
      res.redirect('/portal/admin/creators?flash=' + encodeURIComponent(msg) + '&flash_kind=error');
      return;
    }

    const { added, alreadyPresent } = await settings.addAllowedCreators(valid);
    log.info('[portal] creators appended', {
      by: session.oid.slice(0, 8),
      added: added.length,
      alreadyPresent: alreadyPresent.length,
      invalid: invalid.length,
    });

    if (wantsJson) {
      res.json({ ok: true, added, alreadyPresent, invalid, total: settings.get().allowedCreators.length });
      return;
    }

    const parts: string[] = [];
    if (added.length) parts.push(`Added ${added.length}: ${added.join(', ')}`);
    if (alreadyPresent.length) parts.push(`Already present: ${alreadyPresent.join(', ')}`);
    if (invalid.length) parts.push(`Rejected: ${invalid.join(', ')}`);
    res.redirect(
      '/portal/admin/creators?flash=' +
        encodeURIComponent(parts.join(' · ') || 'Nothing to add.') +
        '&flash_kind=' + (added.length > 0 ? 'ok' : 'error'),
    );
  });

  router.get('/admin/peer-routing', async (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    if (!isAdminNow(session)) {
      res.status(403).json({ error: 'admin only' });
      return;
    }
    if (!deps.peerRouting) {
      res.status(503).json({ error: 'Peer routing is not enabled' });
      return;
    }
    res.json(await deps.peerRouting.read());
  });

  router.put('/admin/peer-routing', express.json(), async (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    if (!isAdminNow(session)) {
      res.status(403).json({ error: 'admin only' });
      return;
    }
    if (!deps.peerRouting) {
      res.status(503).json({ error: 'Peer routing is not enabled' });
      return;
    }
    try {
      const body = req.body as PeerRoutingConfig;
      const saved = await deps.peerRouting.update(body, body.revision);
      log.info('[portal] Peer routing updated', {
        by: session.oid.slice(0, 8),
        revision: saved.revision,
        services: Object.keys(saved.services),
        conversationRouteCount: Object.keys(saved.conversationRoutes).length,
      });
      res.json(saved);
    } catch (error) {
      if (error instanceof PeerRoutingValidationError) {
        res.status(400).json({ error: error.message });
        return;
      }
      if (error instanceof PeerRoutingConflictError) {
        res.status(409).json({ error: error.message });
        return;
      }
      throw error;
    }
  });

  // ---- admin: DB-admin allowlist ----
  router.get('/admin/admins', portalRouting.page, (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    if (!isAdminNow(session)) {
      res.status(403).send(renderErrorPage({ session, status: 403, message: 'Admin only', ...errArgs(session) }));
      return;
    }
    const flash = parseFlash(req.query.flash, req.query.flash_kind);
    res.send(renderAdminAdmins({
      session,
      showNetwork: showNetwork(session),
      dbAdmins: settings.get().dbAdmins,
      envAdmins: cfg.admins,
      flash,
    }));
  });

  router.post('/admin/admins', express.urlencoded({ extended: false }), async (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    if (!isAdminNow(session)) {
      res.status(403).send(renderErrorPage({ session, status: 403, message: 'Admin only', ...errArgs(session) }));
      return;
    }
    const body = req.body as { dbAdmins?: unknown };
    const parseLines = (raw: unknown): string[] =>
      String(raw ?? '')
        .split(/\r?\n/)
        .map((line) => line.trim())
        .filter((line) => line.length > 0);
    const dbAdmins = parseLines(body.dbAdmins);
    await settings.setDbAdmins(dbAdmins);
    log.info('[portal] dbAdmins updated', {
      by: session.oid.slice(0, 8),
      count: dbAdmins.length,
    });
    res.redirect('/portal/admin/admins?flash=' + encodeURIComponent('Saved.') + '&flash_kind=ok');
  });

  // ---- admin: durable relay settings ----
  registerManifestEditor(router, adminSettings, {
    isAdmin: isAdminNow,
    showNetwork,
    publicDir: publicBase,
    origin: () => new URL(cfg.publicBaseUrl).origin,
    onActivated: (templateVersion) => {
      if (!deps.pushBotProfile || !deps.listConnectedBotIds) return;
      for (const botAppId of deps.listConnectedBotIds()) {
        const bot = repo.getByBotAppId(botAppId);
        if (!bot) continue;
        try {
          deps.pushBotProfile(botAppId, {
            displayName: bot.displayName,
            teamsAppVersion: bumpManifestVersion(templateVersion, bot.manifestRevision),
            teamsAppUpdateReason: 'manifest',
            // Keep bot.updatedAt unchanged so manifest broadcasts never advance
            // twin-main's profile watermark past what WS reconnect will later emit.
            updatedAt: bot.updatedAt,
          });
        } catch (err) {
          log.warn('[manifest-editor] failed to push teamsAppVersion to connected bot', {
            botAppId, err: err instanceof Error ? err.message : String(err),
          });
        }
      }
    },
  });
  const settingsWantsJson = (req: import('express').Request): boolean =>
    req.query.format === 'json'
    || String(req.headers.accept ?? '').includes('application/json')
    || String(req.headers['content-type'] ?? '').includes('application/json');
  const revisionValue = (raw: unknown): string | null => {
    const value = scalar(raw);
    return typeof value === 'string' && value.length > 0 ? value : null;
  };
  const renderSettings = (
    session: PortalSession,
    snapshot: AdminSettings,
    flash?: { type: 'ok' | 'error'; msg: string },
  ): string => renderAdminSettings({
    session,
    ...snapshot,
    showNetwork: showNetwork(session, snapshot.peerSelfEnrollmentEnabled ?? true),
    peerEnabled,
    creatorSelfEnrollmentEnabled: snapshot.creatorSelfEnrollmentEnabled ?? cfg.creatorSelfEnrollmentEnabled ?? false,
    peerSelfEnrollmentEnabled: snapshot.peerSelfEnrollmentEnabled ?? true,
    maxOfflineReplyLength: BOT_OFFLINE_AUTO_REPLY_MAX_LENGTH,
    flash,
  });
  const sendSettingsError = (
    req: import('express').Request,
    res: import('express').Response,
    session: PortalSession,
    code: 'INVALID_REQUEST' | 'SETTINGS_READ_FAILED' | 'SETTINGS_WRITE_FAILED' | 'SETTINGS_CONFLICT',
    message: string,
    status: number,
    snapshot: AdminSettings,
  ): void => {
    if (settingsWantsJson(req)) {
      res.status(status).json({
        ok: false,
        error: code,
        message,
        revision: snapshot.revision,
      });
      return;
    }
    res.status(status).send(renderSettings(session, snapshot, { type: 'error', msg: message }));
  };
  const auditRejectedInput = (
    requestId: string,
    reason: string,
  ): void => {
    log.info('[portal-audit] admin_settings', {
      settings: ['botOfflineAutoReply', 'presenceNotificationsEnabled', 'peerMessagesEnabled', 'peerTeamsMessageIdEnabled', 'creatorSelfEnrollmentEnabled', 'peerSelfEnrollmentEnabled', 'peerMessageRateLimitEnabled', 'peerMessageRateLimitPerHour', 'connectorFallbackEnabled', 'strongCspMode', 'cspReportUri', 'presenceRetention'],
      requestId,
      instancePid: process.pid,
      source: 'settings',
      outcome: 'rejected',
      revision: 'unavailable',
      reason,
    });
  };
  type SettingsCommitResult =
    | { ok: true; settings: AdminSettings; disconnected: number }
    | {
      ok: false;
      code: 'INVALID_REQUEST' | 'SETTINGS_READ_FAILED' | 'SETTINGS_WRITE_FAILED' | 'SETTINGS_CONFLICT';
      message: string;
      status: number;
    };
  const commitSettings = async (
    input: AdminSettingsInput,
    expectedRevision: string,
    current: AdminSettings,
    requestId: string,
    settingNames: readonly string[],
  ): Promise<SettingsCommitResult> => {
    const audit = (
      outcome: 'attempted' | 'rejected' | 'failed' | 'succeeded',
      extra: Record<string, unknown> = {},
    ): void => {
      log.info('[portal-audit] admin_settings', {
        settings: settingNames,
        requestId,
        instancePid: process.pid,
        source: 'settings',
        outcome,
        revision: expectedRevision || 'missing',
        ...extra,
      });
    };
    audit('attempted');

    let next: AdminSettingsInput;
    try {
      next = {
        teamsManifestTemplate: input.teamsManifestTemplate === undefined
          ? undefined : normalizeTeamsManifestTemplate(input.teamsManifestTemplate),
        botOfflineAutoReply: normalizeBotOfflineAutoReply(input.botOfflineAutoReply),
        presenceNotificationsEnabled: input.presenceNotificationsEnabled,
        peerMessagesEnabled: input.peerMessagesEnabled,
        peerTeamsMessageIdEnabled: input.peerTeamsMessageIdEnabled,
        creatorSelfEnrollmentEnabled: input.creatorSelfEnrollmentEnabled,
        peerSelfEnrollmentEnabled: input.peerSelfEnrollmentEnabled,
        peerMessageRateLimitEnabled: input.peerMessageRateLimitEnabled,
        peerMessageRateLimitPerHour: input.peerMessageRateLimitPerHour === undefined
          ? undefined : normalizePeerMessageRateLimitPerHour(input.peerMessageRateLimitPerHour),
        connectorFallbackEnabled: input.connectorFallbackEnabled,
        strongCspMode: input.strongCspMode === undefined
          ? undefined : normalizeStrongCspMode(input.strongCspMode),
        cspReportUri: input.cspReportUri === undefined
          ? undefined : normalizeCspReportUri(input.cspReportUri),
        presenceRetention: input.presenceRetention === undefined
          ? undefined : normalizePresenceRetention(input.presenceRetention, current.presenceRetention),
      };
    } catch (err) {
      const message = err instanceof AdminSettingsValidationError || err instanceof ManifestTemplateValidationError
        ? err.message
        : 'Check the admin settings and try again.';
      audit('rejected', { reason: 'invalid_request' });
      return { ok: false, code: 'INVALID_REQUEST', message, status: 400 };
    }

    let saved: AdminSettings;
    try {
      saved = await adminSettings.update(next, expectedRevision);
    } catch (err) {
      if (err instanceof AdminSettingsConflictError) {
        audit('rejected', { reason: 'settings_conflict' });
        return {
          ok: false,
          code: 'SETTINGS_CONFLICT',
          message: 'Settings changed elsewhere. Reload and try again.',
          status: 412,
        };
      }
      audit('failed', { reason: 'settings_write_failed' });
      return {
        ok: false,
        code: 'SETTINGS_WRITE_FAILED',
        message: 'The settings were not saved. Try again.',
        status: 500,
      };
    }

    const disconnected = 0;
    if (saved.presenceNotificationsEnabled !== current.presenceNotificationsEnabled) {
      deps.onPresenceSettingsChanged?.();
    }
    if (saved.presenceRetention.retentionDays !== current.presenceRetention.retentionDays
      || saved.presenceRetention.maxRecordsPerBot !== current.presenceRetention.maxRecordsPerBot) {
      deps.onPresenceRetentionChanged?.();
    }
    audit('succeeded', {
      previousRevision: current.revision,
      revision: saved.revision,
      disconnected,
      peerMessageRateLimitEnabled: saved.peerMessageRateLimitEnabled,
      peerMessageRateLimitPerHour: saved.peerMessageRateLimitPerHour,
      connectorFallbackEnabled: saved.connectorFallbackEnabled,
      strongCspMode: saved.strongCspMode,
      cspReportUriConfigured: Boolean(saved.cspReportUri),
    });
    return { ok: true, settings: saved, disconnected };
  };

  router.get('/admin/settings', (req, res, next) => settingsWantsJson(req) ? next() : portalRouting.page(req, res, next), async (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    if (!isAdminNow(session)) {
      if (settingsWantsJson(req)) {
        res.status(403).json({ ok: false, error: 'ADMIN_ONLY' });
        return;
      }
      res.status(403).send(renderErrorPage({ session, status: 403, message: 'Admin only', ...errArgs(session) }));
      return;
    }
    let snapshot: AdminSettings;
    try {
      snapshot = await adminSettings.reload(true);
    } catch {
      snapshot = adminSettings.getCached();
      sendSettingsError(
        req,
        res,
        session,
        'SETTINGS_READ_FAILED',
        'Settings are temporarily unavailable. Try again.',
        503,
        snapshot,
      );
      return;
    }
    if (settingsWantsJson(req)) {
      res.json({ ok: true, ...snapshot,
        creatorSelfEnrollmentEnabled: snapshot.creatorSelfEnrollmentEnabled ?? cfg.creatorSelfEnrollmentEnabled ?? false,
        peerSelfEnrollmentEnabled: snapshot.peerSelfEnrollmentEnabled ?? true });
      return;
    }
    res.send(renderSettings(session, snapshot, parseFlash(req.query.flash, req.query.flash_kind)));
  });

  router.post('/admin/settings', express.json(), express.urlencoded({ extended: false }), async (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    if (!isAdminNow(session)) {
      if (settingsWantsJson(req)) {
        res.status(403).json({ ok: false, error: 'ADMIN_ONLY' });
        return;
      }
      res.status(403).send(renderErrorPage({ session, status: 403, message: 'Admin only', ...errArgs(session) }));
      return;
    }

    const body = req.body as {
      botOfflineAutoReply?: unknown;
      teamsManifestTemplate?: unknown;
      presenceNotificationsEnabled?: unknown;
      peerMessagesEnabled?: unknown;
      peerTeamsMessageIdEnabled?: unknown;
      creatorSelfEnrollmentEnabled?: unknown;
      peerSelfEnrollmentEnabled?: unknown;
      peerMessageRateLimitEnabled?: unknown;
      peerMessageRateLimitPerHour?: unknown;
      connectorFallbackEnabled?: unknown;
      strongCspMode?: unknown;
      cspReportUri?: unknown;
      presenceRetention?: unknown;
      presenceRetentionDays?: unknown;
      presenceMaxRecordsPerBot?: unknown;
      revision?: unknown;
    };
    const requestId = randomUUID();
    const expectedRevision = revisionValue(body.revision);
    let current: AdminSettings;
    try {
      current = await adminSettings.reload(true);
    } catch {
      const cached = adminSettings.getCached();
      auditRejectedInput(requestId, 'settings_read_failed');
      sendSettingsError(req, res, session, 'SETTINGS_READ_FAILED', 'Settings are temporarily unavailable. Try again.', 503, cached);
      return;
    }
    const presenceEnabled = body.presenceNotificationsEnabled === undefined
      ? current.presenceNotificationsEnabled : presenceEnabledValue(body.presenceNotificationsEnabled);
    const peerMessagesEnabled = body.peerMessagesEnabled === undefined
      ? current.peerMessagesEnabled : presenceEnabledValue(body.peerMessagesEnabled);
    const peerTeamsMessageIdEnabled = body.peerTeamsMessageIdEnabled === undefined
      ? current.peerTeamsMessageIdEnabled : presenceEnabledValue(body.peerTeamsMessageIdEnabled);
    const creatorSelfEnrollmentEnabled = body.creatorSelfEnrollmentEnabled === undefined
      ? current.creatorSelfEnrollmentEnabled ?? cfg.creatorSelfEnrollmentEnabled ?? false
      : presenceEnabledValue(body.creatorSelfEnrollmentEnabled);
    const peerSelfEnrollmentEnabled = body.peerSelfEnrollmentEnabled === undefined
      ? current.peerSelfEnrollmentEnabled ?? true : presenceEnabledValue(body.peerSelfEnrollmentEnabled);
    const peerMessageRateLimitEnabled = body.peerMessageRateLimitEnabled === undefined
      ? current.peerMessageRateLimitEnabled : presenceEnabledValue(body.peerMessageRateLimitEnabled);
    const peerMessageRateLimitPerHour = body.peerMessageRateLimitPerHour === undefined
      ? current.peerMessageRateLimitPerHour
      : typeof body.peerMessageRateLimitPerHour === 'number' ? body.peerMessageRateLimitPerHour
        : req.is('application/x-www-form-urlencoded') && typeof body.peerMessageRateLimitPerHour === 'string'
          && /^\d+$/.test(body.peerMessageRateLimitPerHour) ? Number(body.peerMessageRateLimitPerHour) : NaN;
    const connectorFallbackEnabled = body.connectorFallbackEnabled === undefined
      ? current.connectorFallbackEnabled : presenceEnabledValue(body.connectorFallbackEnabled);
    if (body.teamsManifestTemplate !== undefined && body.teamsManifestTemplate !== current.teamsManifestTemplate) {
      sendSettingsError(req, res, session, 'INVALID_REQUEST',
        'Use Manifest templates to save and enable revisions independently.', 400, current);
      return;
    }
    if (!expectedRevision || presenceEnabled === null || peerMessagesEnabled === null
      || peerTeamsMessageIdEnabled === null
      || creatorSelfEnrollmentEnabled === null || peerSelfEnrollmentEnabled === null
      || peerMessageRateLimitEnabled === null || connectorFallbackEnabled === null) {
      auditRejectedInput(requestId, 'invalid_request');
      sendSettingsError(req, res, session, 'INVALID_REQUEST', 'Check the admin settings and try again.', 400, current);
      return;
    }

    const result = await commitSettings({
      botOfflineAutoReply: scalar(body.botOfflineAutoReply) as string,
      presenceNotificationsEnabled: presenceEnabled,
      peerMessagesEnabled,
      peerTeamsMessageIdEnabled,
      creatorSelfEnrollmentEnabled,
      peerSelfEnrollmentEnabled,
      peerMessageRateLimitEnabled,
      peerMessageRateLimitPerHour,
      connectorFallbackEnabled,
      strongCspMode: 'enforce-all',
      cspReportUri: '',
      presenceRetention: (req.is('application/x-www-form-urlencoded')
        && (body.presenceRetentionDays !== undefined || body.presenceMaxRecordsPerBot !== undefined)
        ? {
          ...(body.presenceRetentionDays === undefined ? {} : {
            retentionDays: typeof body.presenceRetentionDays === 'string' && /^\d+$/.test(body.presenceRetentionDays) ? Number(body.presenceRetentionDays) : NaN,
          }),
          ...(body.presenceMaxRecordsPerBot === undefined ? {} : {
            maxRecordsPerBot: typeof body.presenceMaxRecordsPerBot === 'string' && /^\d+$/.test(body.presenceMaxRecordsPerBot) ? Number(body.presenceMaxRecordsPerBot) : NaN,
          }),
        } : body.presenceRetention) as AdminSettingsInput['presenceRetention'],
    }, expectedRevision, current, requestId, ['botOfflineAutoReply', 'teamsManifestTemplate', 'presenceNotificationsEnabled', 'peerMessagesEnabled', 'peerTeamsMessageIdEnabled', 'creatorSelfEnrollmentEnabled', 'peerSelfEnrollmentEnabled', 'peerMessageRateLimitEnabled', 'peerMessageRateLimitPerHour', 'connectorFallbackEnabled', 'presenceRetention']);
    if (!result.ok) {
      const snapshot = result.code === 'SETTINGS_CONFLICT'
        ? await adminSettings.reload(true).catch(() => current)
        : current;
      sendSettingsError(req, res, session, result.code, result.message, result.status, snapshot);
      return;
    }

    if (settingsWantsJson(req)) {
      res.json({
        ok: true,
        ...result.settings,
        disconnectedSockets: result.disconnected,
      });
      return;
    }
    res.redirect('/portal/admin/settings?flash=' + encodeURIComponent('Saved.') + '&flash_kind=ok');
  });

  // The old page is gone; bookmarked views land on the consolidated settings.
  router.get('/admin/agent-auth', (req, res) => {
    res.redirect(302, '/portal/admin/settings' + (req.query.forceRouting === 'true' ? '?forceRouting=true' : ''));
  });

  // ---- admin: full bot fleet table ----
  router.get('/admin/bots', portalRouting.page, async (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    if (!isAdminNow(session)) {
      res.status(403).send(renderErrorPage({ session, status: 403, message: 'Admin only', ...errArgs(session) }));
      return;
    }
    await repo.reload();
    const allBots = repo.listAll();
    const fleetConnections: Record<string, FleetConnectionInfo> = {};
    for (const b of allBots) {
      fleetConnections[b.botAppId] = getConnectionInfo(b.botAppId);
    }
    const botProviders: Record<string, string | null> = Object.fromEntries(
      (deps.identities ? await deps.identities.store.bindings() : []).map(b => [b.botAppId, b.providerId]),
    );
    const { rows: bots, list } = queryAdminBots(allBots, fleetConnections, req.query, botProviders);
    const flash = parseFlash(req.query.flash, req.query.flash_kind);
    const releaseVersions = await readAgentReleaseVersions(cfg.agentDistributionUrl);
    res.send(renderAdminBots({
      session,
      showNetwork: showNetwork(session),
      peerEnabled,
      bots,
      fleetConnections,
      botProviders,
      list,
      latestAgentVersion: releaseVersions.stable,
      latestPreviewVersion: releaseVersions.preview,
      flash,
    }));
  });

  router.post('/admin/bots/:botAppId/enabled', express.urlencoded({ extended: false }), async (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    if (!isAdminNow(session)) {
      res.status(403).send(renderErrorPage({ session, status: 403, message: 'Admin only', ...errArgs(session) }));
      return;
    }
    await repo.reload();
    const bot = repo.getByBotAppId(req.params.botAppId);
    if (!bot) {
      res.status(404).send(renderErrorPage({ session, status: 404, message: 'No such bot', ...errArgs(session) }));
      return;
    }
    const rawOverride = scalar((req.body as { override?: unknown }).override);
    const revision = scalar((req.body as { revision?: unknown }).revision);
    if (!['inherit', 'enabled', 'disabled'].includes(String(rawOverride)) || typeof revision !== 'string' || !revision) {
      res.status(400).send(renderErrorPage({ session, status: 400, message: 'Invalid bot availability setting', ...errArgs(session) }));
      return;
    }
    const adminEnabled = rawOverride === 'inherit' ? null : rawOverride === 'enabled';
    try {
      const saved = await repo.setAdminEnabled(bot.botAppId, adminEnabled, revision);
      const effectiveEnabled = effectiveBotEnabled(saved);
      if (!effectiveEnabled) kickBot(saved.botAppId, 'BOT_DISABLED');
      log.info('[portal-audit] bot_enabled', {
        botAppId: saved.botAppId,
        actorType: 'admin',
        reason: adminEnabled === null ? 'override_cleared' : 'override_set',
        effectiveEnabled,
        outcome: 'succeeded',
      });
      res.redirect('/portal/admin/bots?flash=' + encodeURIComponent('Availability saved.') + '&flash_kind=ok');
    } catch (err) {
      const conflict = err instanceof BotRevisionConflictError;
      log.info('[portal-audit] bot_enabled', {
        botAppId: bot.botAppId,
        actorType: 'admin',
        reason: conflict ? 'revision_conflict' : 'write_failed',
        effectiveEnabled: effectiveBotEnabled(bot),
        outcome: 'rejected',
      });
      res.status(conflict ? 409 : 500).send(renderErrorPage({
        session,
        status: conflict ? 409 : 500,
        message: conflict ? 'Bot settings changed elsewhere. Reload and try again.' : 'Bot settings could not be saved.',
        ...errArgs(session),
      }));
    }
  });

  router.post('/admin/bots/:botAppId/peer/:direction', express.urlencoded({ extended: false }), async (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    const { botAppId, direction } = req.params;
    const audit = { event: 'peer.admin-policy.changed', botAppId, direction, actorOid: session.oid };
    if (!isAdminNow(session)) {
      log.warn('[portal-audit] bot_peer_policy', { ...audit, outcome: 'rejected', reason: 'admin_only' });
      res.status(403).send(renderErrorPage({ session, status: 403, message: 'Admin only', ...errArgs(session) }));
      return;
    }
    const enabled = presenceEnabledValue(req.body?.enabled);
    const revision = scalar(req.body?.revision);
    if ((direction !== 'send' && direction !== 'receive') || enabled === null || typeof revision !== 'string' || !revision) {
      log.warn('[portal-audit] bot_peer_policy', { ...audit, outcome: 'rejected', reason: 'invalid_setting' });
      res.status(400).send(renderErrorPage({ session, status: 400, message: 'Invalid Peer setting', ...errArgs(session) }));
      return;
    }
    try {
      await repo.reload();
      const bot = repo.getByBotAppId(botAppId);
      if (!bot) {
        log.warn('[portal-audit] bot_peer_policy', { ...audit, outcome: 'rejected', reason: 'bot_not_found' });
        res.status(404).send(renderErrorPage({ session, status: 404, message: 'No such bot', ...errArgs(session) }));
        return;
      }
      const previousEnabled = direction === 'send' ? bot.adminPeerSendEnabled : bot.adminPeerReceiveEnabled;
      await repo.setAdminPeerEnabled(botAppId, direction, enabled, revision);
      log.info('[portal-audit] bot_peer_policy', {
        ...audit, outcome: 'succeeded', enabled,
        previousEnabled,
      });
      res.redirect('/portal/admin/bots?flash=' + encodeURIComponent('Peer policy saved.') + '&flash_kind=ok');
    } catch (err) {
      const conflict = err instanceof BotRevisionConflictError;
      log.error('[portal-audit] bot_peer_policy', {
        ...audit, outcome: 'failed', reason: conflict ? 'revision_conflict' : 'storage_failed',
        error: err instanceof Error ? err.stack : String(err),
      });
      res.status(conflict ? 409 : 503).send(renderErrorPage({
        session, status: conflict ? 409 : 503,
        message: conflict ? 'Bot settings changed elsewhere. Reload and try again.' : 'Peer policy could not be saved.',
        ...errArgs(session),
      }));
    }
  });

  // ---- admin: refresh a bot's managed-identity activity on demand ----
  // Mints an ARM token AS the bot's UAMI (botAppId == UAMI clientId) so Entra
  // refreshes its managed-identity activity, clearing the "unused identity" alert.
  router.post('/admin/bots/:botAppId/refresh-activity', async (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    if (!isAdminNow(session)) {
      res.status(403).send(renderErrorPage({ session, status: 403, message: 'Admin only', ...errArgs(session) }));
      return;
    }
    const bot = repo.getByBotAppId(req.params.botAppId);
    if (!bot) {
      res.redirect('/portal/admin/bots?flash=' + encodeURIComponent('No such bot.') + '&flash_kind=error');
      return;
    }
    const rr = await (deps.identities ? deps.identities.refresh(bot.botAppId) : azure.refreshUamiActivity(bot.botAppId));
    if (rr.ok) await repo.setLastRefreshedAt(bot.botAppId, Date.now());
    log.info('[portal] admin refresh-activity', { by: session.oid.slice(0, 8), botAppId: bot.botAppId, ok: rr.ok, error: rr.error });
    const msg = rr.ok
      ? `Identity activity refreshed for \u201c${bot.displayName}\u201d.`
      : `Refresh failed for \u201c${bot.displayName}\u201d: ${rr.error}`;
    res.redirect('/portal/admin/bots?flash=' + encodeURIComponent(msg) + '&flash_kind=' + (rr.ok ? 'ok' : 'error'));
  });

  // ---- admin: full user list & per-user bot limit overrides ----
  const renderAdminUsersPage = async (
    session: PortalSession,
    query: Record<string, unknown>,
    flash?: { type: 'ok' | 'error'; msg: string },
  ): Promise<string> => {
    const built = buildUserList(
      repo.listAll(),
      users.listAll(),
      cfg.admins,
      settings.get().dbAdmins,
      settings.get().allowedCreators,
    );
    const { rows, list } = queryAdminUsers(built.rows, query);
    const botLimitOverrides: UserBotLimitRow[] = deps.userBotLimits
      ? await deps.userBotLimits.list()
      : [];
    return renderUsersList({
      session,
      showNetwork: showNetwork(session),
      rows,
      patterns: built.patterns,
      list,
      flash,
      botLimitOverrides,
      defaultBotLimit: registrationBotLimit(),
      botLimitsConfigurable: Boolean(deps.userBotLimits),
    });
  };

  router.get('/admin/users', portalRouting.page, async (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    if (!isAdminNow(session)) {
      res.status(403).send(renderErrorPage({ session, status: 403, message: 'Admin only', ...errArgs(session) }));
      return;
    }
    const flash = parseFlash(req.query.flash, req.query.flash_kind);
    res.send(await renderAdminUsersPage(session, req.query as Record<string, unknown>, flash));
  });

  router.get('/admin/users/bot-limits', async (req, res) => {
    const session = (req as { session?: PortalSession }).session!;
    if (!isAdminNow(session)) {
      res.status(403).json({ ok: false, error: 'Admin only' });
      return;
    }
    if (!deps.userBotLimits) {
      res.status(503).json({ ok: false, error: 'Per-user bot limits are not configured on this Relay.' });
      return;
    }
    const overrides = await deps.userBotLimits.list();
    res.set('Cache-Control', 'private, no-store').json({
      ok: true,
      defaultLimit: registrationBotLimit(),
      min: USER_BOT_LIMIT_MIN,
      max: USER_BOT_LIMIT_MAX,
      overrides,
    });
  });

  router.post(
    '/admin/users/bot-limit',
    express.json({ limit: '8kb' }),
    express.urlencoded({ extended: false, limit: '8kb' }),
    async (req, res) => {
      const session = (req as { session?: PortalSession }).session!;
      const accept = String(req.headers.accept ?? '');
      const contentType = String(req.headers['content-type'] ?? '');
      const wantsJson =
        req.query.format === 'json' ||
        accept.includes('application/json') ||
        contentType.includes('application/json');

      if (!isAdminNow(session)) {
        if (wantsJson) {
          res.status(403).json({ ok: false, error: 'Admin only' });
          return;
        }
        res.status(403).send(renderErrorPage({ session, status: 403, message: 'Admin only', ...errArgs(session) }));
        return;
      }

      if (!deps.userBotLimits) {
        const msg = 'Per-user bot limits are not configured on this Relay.';
        if (wantsJson) {
          res.status(503).json({ ok: false, error: msg });
          return;
        }
        res.status(503).send(await renderAdminUsersPage(session, {}, { type: 'error', msg }));
        return;
      }

      const body = (req.body && typeof req.body === 'object' ? req.body : {}) as Record<string, unknown>;
      const rawAction = String(scalar(body.action) ?? 'set').trim().toLowerCase();
      const oidOwnsUpn = (oid: string, upn: string): boolean => {
        const target = upn.toLowerCase();
        const userRow = users.get(oid);
        if (userRow?.upn && userRow.upn.trim().toLowerCase() === target) return true;
        return repo.listByOwnerOid(oid).some((b) => b.ownerUpn.trim().toLowerCase() === target);
      };
      const sendError = async (status: number, msg: string): Promise<void> => {
        if (wantsJson) {
          res.status(status).json({ ok: false, error: msg });
          return;
        }
        res.status(status).send(await renderAdminUsersPage(session, {}, { type: 'error', msg }));
      };

      if (rawAction !== 'set' && rawAction !== 'clear') {
        await sendError(400, 'Action must be "set" or "clear".');
        return;
      }

      try {
        const normalizedKey = normalizeUserBotLimitKey(scalar(body.key));
        if (rawAction === 'clear') {
          const rawAlsoClearUpn = scalar(body.alsoClearUpn);
          const alsoClearAlias = normalizedKey.kind === 'oid' && typeof rawAlsoClearUpn === 'string' && rawAlsoClearUpn.trim()
            ? normalizeUserBotLimitKey(rawAlsoClearUpn)
            : null;
          if (alsoClearAlias && alsoClearAlias.kind !== 'upn') {
            throw new UserBotLimitValidationError('Alias key must be a valid email address.');
          }
          const removedPrimary = await deps.userBotLimits.remove(normalizedKey.key);
          let removedAlias = false;
          if (alsoClearAlias && oidOwnsUpn(normalizedKey.key, alsoClearAlias.key)) {
            removedAlias = await deps.userBotLimits.remove(alsoClearAlias.key);
          }
          const removed = removedPrimary || removedAlias;
          log.info('[portal] user bot limit cleared', {
            by: session.oid.slice(0, 8),
            targetKind: normalizedKey.kind,
            target: normalizedKey.kind === 'oid' ? normalizedKey.key.slice(0, 8) : normalizedKey.key,
            removed,
          });
          if (wantsJson) {
            res.json({ ok: true, removed, key: normalizedKey.key, kind: normalizedKey.kind });
            return;
          }
          const msg = removed
            ? `Cleared custom bot limit for ${normalizedKey.key} (reverted to default ${registrationBotLimit()}).`
            : `No custom bot limit was set for ${normalizedKey.key}.`;
          res.redirect('/portal/admin/users?flash=' + encodeURIComponent(msg) + '&flash_kind=ok');
          return;
        }

        const limit = normalizeUserBotLimitValue(scalar(body.limit));
        const rawSupersedeUpn = scalar(body.supersedeUpn);
        const supersedeAlias = normalizedKey.kind === 'oid' && typeof rawSupersedeUpn === 'string' && rawSupersedeUpn.trim()
          ? normalizeUserBotLimitKey(rawSupersedeUpn)
          : null;
        if (supersedeAlias && supersedeAlias.kind !== 'upn') {
          throw new UserBotLimitValidationError('Superseded alias key must be a valid email address.');
        }
        const saved = await deps.userBotLimits.set({
          key: normalizedKey.key,
          limit,
          updatedBy: session.upn || session.oid,
        });
        if (supersedeAlias && oidOwnsUpn(saved.key, supersedeAlias.key)) {
          await deps.userBotLimits.remove(supersedeAlias.key);
        }
        log.info('[portal] user bot limit updated', {
          by: session.oid.slice(0, 8),
          targetKind: saved.kind,
          target: saved.kind === 'oid' ? saved.key.slice(0, 8) : saved.key,
          limit: saved.limit,
        });
        if (wantsJson) {
          res.json({ ok: true, override: saved });
          return;
        }
        const msg = `Saved bot limit ${saved.limit} for ${saved.key}.`;
        res.redirect('/portal/admin/users?flash=' + encodeURIComponent(msg) + '&flash_kind=ok');
      } catch (err) {
        if (err instanceof UserBotLimitValidationError) {
          await sendError(400, err.message);
          return;
        }
        throw err;
      }
    },
  );

  // Catch-all error handler. Logs the route, params, session identity, and
  // full error stack so future 500s identify themselves in one log line
  // without needing a redeploy with extra instrumentation.
  // Per AGENTS.md "Add logs when you're not sure — don't guess".
  router.use((err: unknown, req: import('express').Request, res: import('express').Response, _next: import('express').NextFunction) => {
    releaseIconUpload(req);
    if (!res.headersSent) res.set('Cache-Control', 'private, no-store');
    const e = err as Error & { code?: string };
    const session = (req as { session?: PortalSession }).session;
    if (session && (req.path === '/register' || /^\/bots\/[^/]+\/edit$/.test(req.path)) && e.code?.startsWith('LIMIT_')) {
      const body = (req.body ?? {}) as Record<string, unknown>;
      const message = e.code === 'LIMIT_FILE_SIZE'
        ? `Each source image must be no larger than 8 MiB (${TEAMS_ICON_UPLOAD_MAX_BYTES.toLocaleString('en-US')} bytes).`
        : 'The icon upload contains too many files or form fields.';
      const editMatch = /^\/bots\/([^/]+)\/edit$/.exec(req.path);
      if (editMatch) {
        const bot = repo.getByBotAppId(decodeURIComponent(editMatch[1]));
        log.warn('[portal] edit multipart rejected', {
          code: e.code,
          botAppId: bot?.botAppId ?? decodeURIComponent(editMatch[1]),
          sessionOid: session.oid.slice(0, 8),
        });
        if ((req.get('accept') || '').includes('application/json')) {
          res.status(400).json({ error: message });
          return;
        }
        if (bot && canManage(session, bot, cfg, dbAdminsNow())) {
          res.status(400).send(renderBotEditForm({
            session,
            bot,
            role: roleOf(session),
            isAdmin: isAdminNow(session),
            presets: presetManifest,
            error: message,
            formValues: {
              displayName: String(body.displayName ?? bot.displayName),
              iconMode: 'upload',
            },
          }));
          return;
        }
        res.status(400).send(renderErrorPage({ session, status: 400, message, ...errArgs(session) }));
        return;
      }
      const mode = String(body.mode ?? 'auto') === 'manual' ? 'manual' : 'auto';
      log.warn('[portal] register multipart rejected', {
        code: e.code,
        mode,
        sessionOid: session.oid.slice(0, 8),
      });
      res.status(400).send(renderRegisterForm({
        session,
        role: roleOf(session),
        publicBaseUrl: cfg.publicBaseUrl,
        azureResourceGroup: cfg.azureResourceGroup,
        presets: presetManifest,
        mode,
        error: message,
        formValues: bodyFormValues(body),
      }));
      return;
    }
    log.error('[portal] route threw', {
      method: req.method,
      path: req.path,
      params: req.params,
      sessionOid: session?.oid?.slice(0, 8),
      err: e.message,
      code: e.code,
      stack: e.stack,
    });
    if (res.headersSent) return;
    res.status(500).type('text/html').send(
      `<!doctype html><meta charset="utf-8"><link rel="icon" type="image/png" href="/portal/preset-icons/high-voltage/color-thumb.png"><title>Twin portal — error</title>` +
      `<style>body{font-family:system-ui,sans-serif;padding:32px;max-width:780px;margin:0 auto;color:#222}</style>` +
      `<h1>Server error</h1>` +
      `<p>Something went wrong rendering this page. The error has been logged.</p>` +
      `<p><a href="/portal">Back to bots list</a></p>`
    );
  });

  return router;
}

/**
 * Union all known-user sources into a sorted, deduplicated list for the admin
 * Users page.
 *
 * Sources:
 *   - `bots`        — real users with known oid + upn + display name
 *   - `signedInUsers` — UsersRepo records, the only evidence of portal sign-in
 *   - `adminList`   — TWIN_ADMINS entries (may be emails, oids, or *@domain)
 *   - `creatorList` — portal-settings allowedCreators
 *
 * Output:
 *   - `rows`     — one row per concrete identity (bot owner OR concrete
 *                  allowlist entry that hasn't signed in yet). Roles are
 *                  inferred by re-running the same matcher used at auth time.
 *   - `patterns` — one row per `*@domain` entry, with which roles it grants.
 *
 * Keys identities by OID when known, falling back to lowercased UPN, falling
 * back to the entry literal.
 */
export function buildUserList(
  bots: BotRecord[],
  signedInUsers: readonly { oid: string; upn: string; name: string; lastSeen: number; signInCount: number }[],
  envAdminList: readonly string[],
  dbAdminList: readonly string[],
  creatorList: readonly string[],
): { rows: UserListRow[]; patterns: UserPatternRow[] } {
  const byKey = new Map<string, UserListRow>();
  const aliases = new Map<UserListRow, Set<string>>();
  const addAlias = (row: UserListRow, upn: string): void => {
    if (!upn) return;
    try {
      const normalized = normalizeRoutingUpn(upn);
      if (!aliases.has(row)) aliases.set(row, new Set());
      aliases.get(row)!.add(normalized);
    } catch {
      // Legacy rows may not have a usable email; never join those as aliases.
    }
  };
  const keyForOid = (oid: string): string => `oid:${canonicalUserOid(oid)}`;
  const keyForEntry = (e: string): string => {
    const lower = e.trim().toLowerCase();
    if (lower.includes('@')) return `upn:${lower}`;
    return keyForOid(lower);
  };

  // Seed from bot owners — most authoritative.
  for (const b of bots) {
    const key = keyForOid(b.ownerOid);
    const existing = byKey.get(key);
    if (existing) {
      existing.botCount += 1;
      addAlias(existing, b.ownerUpn);
      continue;
    }
    const row: UserListRow = {
      oid: canonicalUserOid(b.ownerOid),
      upn: b.ownerUpn,
      displayName: b.ownerDisplayName,
      entryLiteral: null,
      roles: ['owner'],
      bot: b,
      botCount: 1,
    };
    byKey.set(key, row);
    addAlias(row, b.ownerUpn);
  }

  // Seed from signed-in users — every AAD principal who ever logged in. May
  // overlap with bot owners (in which case we annotate the existing row) or
  // be brand new (no bot, no allowlist match → viewer-only row).
  for (const u of signedInUsers) {
    const key = keyForOid(u.oid);
    const existing = byKey.get(key);
    if (existing) {
      // Bot owner who has signed in — just stamp the sign-in metadata.
      existing.lastSeen = u.lastSeen;
      existing.signInCount = u.signInCount;
      existing.hasSignIn = true;
      if (!existing.upn && u.upn) existing.upn = u.upn;
      if (!existing.displayName && u.name) existing.displayName = u.name;
      addAlias(existing, u.upn);
    } else {
      const row: UserListRow = {
        oid: canonicalUserOid(u.oid),
        upn: u.upn,
        displayName: u.name,
        entryLiteral: null,
        roles: ['viewer'],
        bot: null,
        botCount: 0,
        lastSeen: u.lastSeen,
        signInCount: u.signInCount,
        hasSignIn: true,
      };
      byKey.set(key, row);
      addAlias(row, u.upn);
    }
  }

  const patterns: UserPatternRow[] = [];
  const patternKey = new Map<string, UserPatternRow>();
  const matchesRow = (entry: string, row: UserListRow): boolean =>
    matchesCreatorEntry(entry, row.upn ?? '', row.oid ?? '') ||
    [...(aliases.get(row) ?? [])].some((upn) => matchesCreatorEntry(entry, upn, row.oid ?? ''));

  const applyEntries = (entries: readonly string[], role: 'admin' | 'creator'): void => {
    for (const raw of entries) {
      const entry = raw.trim();
      if (!entry) continue;
      const lower = entry.toLowerCase();
      if (lower.startsWith('*@')) {
        let row = patternKey.get(lower);
        if (!row) {
          row = { pattern: lower, grants: [] };
          patternKey.set(lower, row);
          patterns.push(row);
        }
        if (!row.grants.includes(role)) row.grants.push(role);
        for (const r of byKey.values()) {
          if (matchesRow(lower, r)) {
            if (!r.roles.includes(role)) r.roles.push(role);
            // Promote viewer→admin/creator by dropping the placeholder viewer label.
            r.roles = r.roles.filter((x) => x !== 'viewer' || r.roles.length === 1);
          }
        }
        continue;
      }
      let attached = false;
      for (const r of byKey.values()) {
        if (matchesRow(lower, r)) {
          if (!r.roles.includes(role)) r.roles.push(role);
          r.roles = r.roles.filter((x) => x !== 'viewer' || r.roles.length === 1);
          attached = true;
          break;
        }
      }
      if (!attached) {
        const key = keyForEntry(entry);
        let row = byKey.get(key);
        if (!row) {
          row = {
            oid: lower.includes('@') ? null : entry,
            upn: lower.includes('@') ? entry : null,
            displayName: null,
            entryLiteral: entry,
            roles: [],
            bot: null,
            botCount: 0,
          };
          byKey.set(key, row);
        }
        if (!row.roles.includes(role)) row.roles.push(role);
      }
    }
  };

  // Env admins and DB admins both grant 'admin'. Order matters only for the
  // patterns section — both lists contribute pattern rows.
  applyEntries(envAdminList, 'admin');
  applyEntries(dbAdminList, 'admin');
  applyEntries(creatorList, 'creator');

  // Sort: bot owners first, then admin, then creator-only, then viewer-only,
  // then concrete entries with no role.
  const rolePri = (r: UserListRow): number => {
    if (r.bot) return 0;
    if (r.roles.includes('admin')) return 1;
    if (r.roles.includes('creator')) return 2;
    if (r.roles.includes('viewer')) return 3;
    return 4;
  };
  const rows = Array.from(byKey.values()).sort((a, b) => {
    const pa = rolePri(a);
    const pb = rolePri(b);
    if (pa !== pb) return pa - pb;
    // Within each bucket, most-recently-seen first.
    const at = finiteNumber(a.lastSeen);
    const bt = finiteNumber(b.lastSeen);
    if (at !== bt) return bt - at;
    const an = (a.displayName ?? a.upn ?? a.oid ?? '').toLowerCase();
    const bn = (b.displayName ?? b.upn ?? b.oid ?? '').toLowerCase();
    return an.localeCompare(bn);
  });

  patterns.sort((a, b) => a.pattern.localeCompare(b.pattern));

  return { rows, patterns };
}

type AdminQuery = Omit<AdminListView, 'total' | 'sortOptions'>;

const BOT_SORT_OPTIONS = [
  { value: 'name', label: 'Name' },
  { value: 'owner', label: 'Owner' },
  { value: 'status', label: 'Status' },
  { value: 'agent', label: 'Agent' },
  { value: 'provider', label: 'Provider' },
  { value: 'created', label: 'Created' },
  { value: 'refreshed', label: 'Identity refresh' },
] as const;

const USER_SORT_OPTIONS = [
  { value: 'name', label: 'Name' },
  { value: 'email', label: 'Email' },
  { value: 'role', label: 'Role' },
  { value: 'bots', label: 'Owned bots' },
  { value: 'lastSeen', label: 'Last sign-in' },
  { value: 'signIns', label: 'Sign-ins' },
] as const;

function queryString(raw: Record<string, unknown>, key: string): string {
  const value = raw[key];
  if (typeof value === 'string') return value;
  if (Array.isArray(value) && typeof value[0] === 'string') return value[0];
  return '';
}

function parseAdminQuery(
  raw: Record<string, unknown>,
  options: readonly { value: string }[],
  defaultSort: string,
  defaultOrder: 'asc' | 'desc',
): AdminQuery {
  const requestedSort = queryString(raw, 'sort');
  const sort = options.some((o) => o.value === requestedSort) ? requestedSort : defaultSort;
  const order = queryString(raw, 'order') === 'asc'
    ? 'asc'
    : queryString(raw, 'order') === 'desc' ? 'desc' : defaultOrder;
  const requestedPageSize = Number(queryString(raw, 'pageSize'));
  const pageSize = [10, 25, 50].includes(requestedPageSize) ? requestedPageSize : 25;
  const requestedPage = Number(queryString(raw, 'page'));
  const page = Number.isInteger(requestedPage) && requestedPage > 0 ? requestedPage : 1;
  return {
    q: queryString(raw, 'q').trim().slice(0, 100),
    sort,
    order,
    page,
    pageSize,
  };
}

function pageAdminRows<T>(
  rows: T[],
  query: AdminQuery,
  sortOptions: readonly { value: string; label: string }[],
): { rows: T[]; list: AdminListView } {
  const total = rows.length;
  const totalPages = Math.max(1, Math.ceil(total / query.pageSize));
  const page = Math.min(query.page, totalPages);
  const start = (page - 1) * query.pageSize;
  return {
    rows: rows.slice(start, start + query.pageSize),
    list: { ...query, page, total, sortOptions },
  };
}

function compareText(a: unknown, b: unknown): number {
  return String(a ?? '').localeCompare(String(b ?? ''), undefined, { sensitivity: 'base' });
}

function finiteNumber(value: number | undefined): number {
  return typeof value === 'number' && Number.isFinite(value) ? value : 0;
}

function canonicalUserOid(oid: string): string {
  try {
    return normalizeRoutingUserOid(oid);
  } catch {
    // Keep fixture/legacy identities distinct without a directory lookup.
    return oid.trim().toLowerCase();
  }
}

const INVALID_FACET = '[invalid filter]';

function selectedFacetValues(raw: Record<string, unknown>, key: string): string[] {
  const input = raw[key];
  if (input === undefined) return [];
  const values = Array.isArray(input) ? input : [input];
  // Reject the whole column rather than silently broadening an oversized or
  // malformed request. The retained option lets the user clear it normally.
  if (values.length > 100 || values.some((v) => typeof v !== 'string' || v.length > 128)) {
    return [INVALID_FACET];
  }
  return [...new Set((values as string[]).map((v) => key === 'version' ? v.trim() : v.trim().toLowerCase()).filter(Boolean))].sort(compareText);
}

function matchesFacet(selected: readonly string[], values: readonly string[]): boolean {
  return selected.length === 0 || (!selected.includes(INVALID_FACET) && values.some((v) => selected.includes(v)));
}

function columnFacet(
  key: string,
  label: string,
  selected: readonly string[],
  available: readonly { value: string; label: string }[],
  labels: readonly { value: string; label: string }[] = available,
): AdminColumnFacet {
  const options = new Map(available.map((o) => [o.value, o]));
  const knownLabels = new Map(labels.map((o) => [o.value, o.label]));
  for (const value of selected) {
    if (!options.has(value)) options.set(value, { value, label: knownLabels.get(value) ?? value });
  }
  return {
    key, label, selected,
    options: [...options.values()].sort((a, b) =>
      (key === 'version' ? a.label.localeCompare(b.label, undefined, { numeric: true }) : compareText(a.label, b.label)) ||
      compareText(a.value, b.value)),
  };
}

export function queryAdminBots(
  bots: BotRecord[],
  fleetConnections: Record<string, FleetConnectionInfo>,
  raw: Record<string, unknown>,
  botProviders: Record<string, string | null> = {},
): { rows: BotRecord[]; list: AdminListView } {
  const query = parseAdminQuery(raw, BOT_SORT_OPTIONS, 'created', 'desc');
  const status = selectedFacetValues(raw, 'status');
  const connection = selectedFacetValues(raw, 'connection');
  const version = selectedFacetValues(raw, 'version');
  const provider = selectedFacetValues(raw, 'provider');
  const providerOf = (b: BotRecord): string => botProviders[b.botAppId] ?? '__local__';
  const providerLabel = (b: BotRecord): string => providerOf(b) === '__local__' ? 'Local' : providerOf(b);
  const connectionOf = (b: BotRecord): string => fleetConnections[b.botAppId]?.connected ? 'online' : 'offline';
  const versionOf = (b: BotRecord): string => fleetConnections[b.botAppId]?.agentVersion?.trim() || '__unknown__';
  const matchesStatus = (b: BotRecord): boolean => matchesFacet(status, [b.status]);
  const matchesConnection = (b: BotRecord): boolean => matchesFacet(connection, [connectionOf(b)]);
  const matchesVersion = (b: BotRecord): boolean => matchesFacet(version, [versionOf(b)]);
  const matchesProvider = (b: BotRecord): boolean => matchesFacet(provider, [providerOf(b)]);
  const needle = query.q.toLocaleLowerCase();
  const searched = bots.filter((b) => {
    if (!needle) return true;
    const agent = fleetConnections[b.botAppId]?.connected ? 'online' : 'offline';
    return [
      b.displayName, b.ownerDisplayName, b.ownerUpn, b.ownerOid,
      b.botAppId, b.status, agent, providerLabel(b),
    ].join(' ').toLocaleLowerCase().includes(needle);
  });
  const valueOption = (value: string): { value: string; label: string } => ({ value, label: value });
  query.facets = [
    columnFacet('status', 'Registry status', status,
      searched.filter((b) => matchesConnection(b) && matchesVersion(b) && matchesProvider(b)).map((b) => valueOption(b.status))),
    columnFacet('connection', 'Connection', connection,
      searched.filter((b) => matchesStatus(b) && matchesVersion(b) && matchesProvider(b)).map((b) => valueOption(connectionOf(b)))),
    columnFacet('version', 'Version', version,
      searched.filter((b) => matchesStatus(b) && matchesConnection(b) && matchesProvider(b)).map((b) => ({
        value: versionOf(b), label: versionOf(b) === '__unknown__' ? 'Unknown' : versionOf(b),
      })), [{ value: '__unknown__', label: 'Unknown' }]),
    columnFacet('provider', 'Provider', provider,
      searched.filter(b => matchesStatus(b) && matchesConnection(b) && matchesVersion(b))
       .map(b => ({ value: providerOf(b), label: providerLabel(b) })),
      [{ value: '__local__', label: 'Local' }]),
  ];
  const rows = searched.filter((b) => matchesStatus(b) && matchesConnection(b) && matchesVersion(b) && matchesProvider(b));
  const direction = query.order === 'asc' ? 1 : -1;
  rows.sort((a, b) => {
    let cmp: number;
    if (query.sort === 'name') cmp = compareText(a.displayName, b.displayName);
    else if (query.sort === 'owner') cmp = compareText(`${a.ownerDisplayName} ${a.ownerUpn}`, `${b.ownerDisplayName} ${b.ownerUpn}`);
    else if (query.sort === 'status') cmp = compareText(a.status, b.status);
    else if (query.sort === 'agent') cmp = Number(Boolean(fleetConnections[a.botAppId]?.connected)) - Number(Boolean(fleetConnections[b.botAppId]?.connected));
    else if (query.sort === 'provider') cmp = compareText(providerLabel(a), providerLabel(b));
    else if (query.sort === 'refreshed') cmp = (a.lastRefreshedAt ?? 0) - (b.lastRefreshedAt ?? 0);
    else cmp = (a.createdAt ?? 0) - (b.createdAt ?? 0);
    return cmp === 0 ? compareText(a.botAppId, b.botAppId) : cmp * direction;
  });
  return pageAdminRows(rows, query, BOT_SORT_OPTIONS);
}

export function queryAdminUsers(
  users: UserListRow[],
  raw: Record<string, unknown>,
): { rows: UserListRow[]; list: AdminListView } {
  const query = parseAdminQuery(raw, USER_SORT_OPTIONS, 'lastSeen', 'desc');
  const signedIn = Array.isArray(raw.signedIn) ? raw.signedIn.at(-1) : raw.signedIn;
  query.signedInOnly = signedIn !== '0';
  const role = selectedFacetValues(raw, 'role');
  const matchesRole = (u: UserListRow): boolean => matchesFacet(role, u.roles);
  const needle = query.q.toLocaleLowerCase();
  const searched = users.filter((u) => {
    if (query.signedInOnly && u.hasSignIn !== true) return false;
    if (!needle) return true;
    return [
      u.displayName, u.upn, u.oid, u.entryLiteral,
      u.roles.join(' '), String(u.botCount),
    ].join(' ').toLocaleLowerCase().includes(needle);
  });
  query.facets = [
    columnFacet('role', 'Role', role,
      searched.flatMap((u) => u.roles.map((value) => ({ value, label: value })))),
  ];
  const rows = searched.filter(matchesRole);
  const direction = query.order === 'asc' ? 1 : -1;
  rows.sort((a, b) => {
    let cmp: number;
    if (query.sort === 'name') cmp = compareText(a.displayName ?? a.upn ?? a.oid, b.displayName ?? b.upn ?? b.oid);
    else if (query.sort === 'email') cmp = compareText(a.upn, b.upn);
    else if (query.sort === 'role') cmp = compareText(a.roles.join(' '), b.roles.join(' '));
    else if (query.sort === 'bots') cmp = a.botCount - b.botCount;
    else if (query.sort === 'signIns') cmp = finiteNumber(a.signInCount) - finiteNumber(b.signInCount);
    else cmp = finiteNumber(a.lastSeen) - finiteNumber(b.lastSeen);
    return cmp === 0 ? compareText(a.oid ?? a.upn ?? a.entryLiteral, b.oid ?? b.upn ?? b.entryLiteral) : cmp * direction;
  });
  return pageAdminRows(rows, query, USER_SORT_OPTIONS);
}

function canManage(
  session: PortalSession,
  bot: BotRecord,
  cfg: AppConfig,
  dbAdmins: readonly string[],
): boolean {
  if (bot.ownerOid === session.oid) return true;
  return isAdmin(session, cfg, dbAdmins);
}

function pickFile(req: import('express').Request, field: string): Buffer | null {
  const files = (req as { files?: Record<string, Express.Multer.File[]> }).files ?? {};
  const f = files[field]?.[0];
  return f ? f.buffer : null;
}

/** Lowercase canonical GUID match — accepts both with-dashes and without. */
const GUID_RE = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;

/**
 * Pluck only the user-editable string fields off the POST body so we can
 * sticky-fill the form on validation errors. Skips file uploads (those don't
 * round-trip cleanly through multipart on a re-render).
 */
function bodyFormValues(body: Record<string, unknown>): {
  displayName?: string;
  botAppId?: string;
  uamiName?: string;
  uamiResourceId?: string;
  azureBotName?: string;
} {
  const str = (v: unknown): string | undefined => (typeof v === 'string' && v.length > 0 ? v : undefined);
  return {
    displayName: str(body.displayName),
    botAppId: str(body.botAppId),
    uamiName: str(body.uamiName),
    uamiResourceId: str(body.uamiResourceId),
    azureBotName: str(body.azureBotName),
  };
}

function parseFlash(msg: unknown, kind: unknown): { type: 'ok' | 'error'; msg: string } | undefined {
  if (typeof msg !== 'string' || !msg) return undefined;
  const type = (kind === 'error' || kind === 'ok') ? kind : 'ok';
  return { type, msg };
}
