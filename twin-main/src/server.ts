// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Local agent's HTTP server bound to 127.0.0.1.
//
// Two route groups on ONE Express app + ONE listening port:
//
//   Portal (onboarding):
//     GET  /portal | /portal/    → portal HTML (always available)
//     GET  /                     → portal HTML (when no cfg) | next() (when wired)
//     POST /api/onboard          → upload twin-bundle.zip → write config.json
//     POST /api/reconnect        → force a relay reconnect
//     POST /api/reset            → forget local bot binding + restart client
//     GET  /api/status           → JSON status (UI auto-refresh, E2E)
//     GET  /api/healthz          → readiness probe
//
//   Twin UI + agent API — registered lazily by `connectIfReady()` once the
//   orchestrator + repos are up. Adds /api/twin/*, /agents/*, /stream/*,
//   /terminus/*, plus express.static serving the SPA at /, /app.js, etc.
//
// Loopback bind is the authorization layer.
//
// Auth: defaults to native Microsoft Entra MSAL sign-in (Windows WAM /
// cross-platform loopback PKCE with OS-encrypted persistent token cache and
// silent auto-renewal). End users do not need Azure CLI (`az login`).

import './env/copilot-launcher.js';
import express, { type Express, type Request, type Response, type NextFunction } from 'express';
import { rateLimit } from 'express-rate-limit';
import multer from 'multer';
import { promises as fs, readFileSync, existsSync, statSync } from 'node:fs';
import { resolve as resolvePath, join as joinPath, basename, dirname } from 'node:path';
import { resolveLocalPath, resolveSafeChild } from './safe-path.js';
import type { Server } from 'node:http';
import { renderPortal, renderRestarting, type PortalState, type TeamsAppUpdateStatus } from './portal.js';
import { discoverBots, downloadBundle, BOOTSTRAP_ENV } from './cloud-onboard.js';
import { createBotShortcuts, shortcutStatus, syncBotShortcutsIfPresent, isWindows } from './desktop-shortcut.js';
import {
  readAutoStart,
  patchLocalOverridesAutoStart,
  readAutoUpdate,
  readAutoUpdateChannel,
  patchLocalOverridesAutoUpdate,
  compareTeamsAppVersions,
  isValidTeamsAppVersion,
  patchTeamsAppVersion,
  readShortcutsBootstrapped,
  markShortcutsBootstrapped,
  validateSandboxOverride,
  resolveSandboxPolicy,
  type ResolvedSandboxPolicy,
} from './config.js';
import {
  configureRepoDataDir,
  resolveConfigPaths,
  type AgentConfig,
  type ConfigPaths,
  readBundle,
  readConfig,
  syncBotProfileOnDisk,
  writeBundle,
  writeConfig,
  readLocalOverrides,
  resolveLocalHistoryEnabled,
  resolveMainAgentTrackerEnabled,
  resolveProgressVisibility,
  patchLocalOverridesMessageChecks,
  patchLocalOverridesGuardrailSetupPrompt,
  resolveGuardrailSetupPromptEnabled,
  patchLocalOverridesRiskProtection,
  patchLocalOverridesWorkingHours,
  resolveCopilotSubagentTrackerMode,
  type CopilotSubagentTrackerMode,
  resolveGlobalMessageProcessingMode,
  type GlobalMessageProcessingMode,
  resolvePersonalThreadsEnabled,
  resolveMonologueFilterMode,
  type MonologueFilterMode,
  resolveReactionAckMode,
  resolveReactionAckEmoji,
  DEFAULT_REACTION_ACK_MODE,
  DEFAULT_REACTION_ACK_EMOJI,
  type ReactionAckMode,
  resolveRiskProtectionConfig,
  resolveWorkingHoursConfig,
  resolveSuggestedActionsMode,
  type MentionComposeOverride,
  readTwinPeerNetworkConfig,
  resolveTwinPeerNetworkEnabled,
  initializeTwinPeerNetwork,
} from './config.js';
import { AzCliTokenSource, formatAuthFailure, InteractiveSignInRequired, type TokenSource } from './auth/az-cli-source.js';
import { ChainedTokenSource, BrokerTokenSource } from './auth/interactive-source.js';
import { copilotCliState, findPackageRoot, resolveCopilotCliPath } from './agent/sdk-manager.js';
import { checkEnvReadiness } from './env/readiness.js';
import { getCopilotQuota } from './env/copilot-quota.js';
import { registerBotIconRoute } from './bot-icon-route.js';
import { registerBotIdentityRoutes } from './bot-identity-routes.js';
import {
  attachBotToDaemon,
  ensureDaemonRunning,
  type DaemonBotSession,
  type DaemonClient,
} from './daemon/client.js';
import { openDb, openDbReadonly, migrate as migrateDb } from './db.js';
import { ConversationsRepo, personalMessageThreadConversationId } from './repo/conversations.js';
import { InactiveConversations } from './inactive-conversations.js';
import { SessionsRepo } from './repo/sessions.js';
import { EventsRepo } from './repo/events.js';
import { ActivityReceipts } from './repo/activity-receipts.js';
import { LocalHistoryRepo } from './repo/local-history.js';
import { MessageChecks } from './agent/message-checks.js';
import { RaiDailyDigestScheduler } from './agent/rai-history.js';
import { ReplyResultsRepo } from './repo/reply-results.js';
import { ChannelMetadataService } from './channel-metadata.js';
import { isMainAgentStopCardAction } from './agent/native-subagent-card.js';
import { isNativePermissionCardAction } from './agent/native-permissions.js';
import { isNativeElicitationCardAction } from './agent/native-elicitations.js';
import { isGuardrailSetupCardAction } from './agent/guardrail-setup-card.js';
import { isOwnerPersonalSetupCardAction } from './agent/owner-personal-setup-card.js';
import { PendingEventsRepo } from './repo/pending-events.js';
import { BotMessagesRepo } from './repo/bot-messages.js';
import { ProviderDeliveriesRepo } from './repo/provider-deliveries.js';
import { PeerInvitationsRepo } from './repo/peer-invitations.js';
import { ConversationMembersRepo } from './repo/conversation-members.js';
import { TestChatsRepo } from './repo/test-chats.js';
import { TestChatEventsRepo } from './repo/test-chat-events.js';
import { MainAgentOverridesRepo } from './repo/main-agent-overrides.js';
import { AAD_OBJECT_ID_PATTERN, GlobalUsersRepo } from './repo/global-users.js';
import { SchedulesRepo } from './schedule/repo.js';
import { ScheduleScanner } from './schedule/scanner.js';
import { SystemWakeDetector } from './system-wake.js';
import { WorkingHoursQueueRepo } from './repo/working-hours-queue.js';
import { WorkingHoursScanner } from './working-hours-scanner.js';
import { TestChatRegistry } from './test-chats/registry.js';
import { loadToolProviders } from './agent/tool-providers.js';
import { Orchestrator } from './agent/orchestrator.js';
import { ExternalToolPolicy } from './agent/external-tool-gate.js';
import { disposeCopilotClient, getCopilotCliStatus, getOrCreateCopilotClient, getOwnedCopilotCliPids, invalidateCopilotAuthCache } from './agent/copilot-client.js';
import {
  CopilotAuthHealthController,
  OwnerAuthAlertCoordinator,
  type CopilotAuthProbeInput,
  type CopilotAuthProbeStatus,
} from './copilot-auth-health.js';
import { restartCopilotRuntime, type CopilotRestartResult } from './agent/restart-copilot.js';
import { conversationSessionConfigDirectory } from './agent/peer-v2.js';
import { migrateBotIsolatedSessions } from './agent/session-store-migration.js';
import { loadEffectiveMainAgent } from './agent-files/index.js';
import { ensureSqlite } from './native-sqlite.js';
import {
  maybeAckInboundMessage,
  inboundReactionTargetFromActivity,
  defaultReactionLimiter,
  type ReactionSender,
} from './agent/reaction-ack.js';
import { listInuseLocks, reclaimDeadSdkLocks, summarizeLocks, toLogShape } from './agent/sdk-session-locks.js';
import { SseBroker } from './web/sse-broker.js';
import { SDK_EVENT_LOG_LIMITS, SdkEventLog } from './web/sdk-event-log.js';
import type { TeamsCommandReply } from '../../protocol/relay.js';
import type { ReactionOutput } from './message-output.js';
import { createRelayClient, type ActivityPayload, type BotProfileEvent, type RelayClient as TwinRelayClient } from './relay-client.js';
import { triggerSelfRestart, triggerOnboardNewBot } from './self-update.js';
import { AutoUpdater, fetchUpdateCandidate, fetchUpdateVersions, newerVersion, type AutoUpdateDependencies, type UpdateMetadata, type UpdatePhase } from './auto-update.js';
import { UpdateActivity, trackUpdateActivity } from './update-activity.js';
import { appendUpdateEvent, readUpdateEvents } from './update-journal.js';
import { agentCapabilities, hasCapability, isSelfUpdateDisabled, SELF_UPDATE_DISABLED_REASON } from './capabilities.js';
import type { RelayClient as InnerRelayClient } from './relay/client.js';
import { registerWebRoutes, mountStaticUi } from './web/server.js';
import { ConsoleSettings } from './console-settings.js';
import { SecurityModeService } from './security-mode-service.js';
import {
  RECOMMENDED_LIMITED_TOOLS,
  SANDBOX_MODE_OVERRIDE,
  SecurityModeIdSchema,
  type SecurityModeId,
} from './security-mode.js';
import {
  patchLocalOverridesSandbox,
  patchLocalOverridesWorkiqDefault,
} from './config.js';
import { incomingTeamsTeamId } from './conversation-context.js';
import { TeamsCommands, parseTeamsCommand } from './teams-commands.js';
import {
  COMMAND_CARDS_RELAY_CAP,
  COMMAND_SUGGESTED_ACTIONS_RELAY_CAP,
  buildCancelledCommandCard,
  buildCommandTextChunkCards,
  isCommandCardAction,
  parseCommandCardAction,
} from './agent/command-cards.js';
import { getLogger, configureLogDir, flushLogs } from './log.js';
import { readTwinPeerV2Enabled } from './config.js';
import { appendImagePlaceholders, parseInboundMessage, type ParsedInbound } from './teams-inbound.js';
import { inboundCredential } from './diagnostic-redaction.js';
import { pruneInboundPayloads, recordInboundPayload } from './inbound-payload-log.js';
import { personalChatIdentity, restorePersonalChatScopes } from './personal-chat-scopes.js';
import { isTeamsChatId, parseTeamsThreadConversationId, teamsThreadConversationId } from './teams-links.js';
import { ConversationRoster } from './conversation-roster.js';
import { ChannelMetadataHydrator } from './connector-channel-metadata.js';
import { downloadInboundImages } from './teams-attachments.js';
import {
  listenWithFallback,
  acquireBotLock,
  recordBoundPort,
  clearRuntime,
  getLiveOwner,
  probePortOwner,
  resolveDataRoot,
  scanBots,
  BotLockError,
  type BotEntry,
} from './bots.js';

const blog = getLogger('boot');

export function isAllowedLoopbackHost(hostHeader: string | undefined): boolean {
  const raw = (hostHeader ?? '').trim().toLowerCase();
  if (!raw) return false;
  if (raw.startsWith('[')) {
    const end = raw.indexOf(']');
    if (end < 0) return false;
    const rest = raw.slice(end + 1);
    if (rest && !/^:\d+$/.test(rest)) return false;
    return raw.slice(0, end + 1) === '[::1]';
  }
  const colon = raw.indexOf(':');
  const host = colon >= 0 ? raw.slice(0, colon) : raw;
  const port = colon >= 0 ? raw.slice(colon + 1) : '';
  if (colon >= 0 && !/^\d+$/.test(port)) return false;
  return host === '127.0.0.1' || host === 'localhost';
}

export interface ServerHandle {
  close: (options?: { closeMainTui?: boolean }) => Promise<void>;
  port: number;
}

interface OrchestratorBundle {
  activityReceipts: ActivityReceipts;
  inactiveConversations: InactiveConversations;
  commands: TeamsCommands;
  securityMode: SecurityModeService;
  db: ReturnType<typeof openDb>;
  conversations: ConversationsRepo;
  sessions: SessionsRepo;
  events: EventsRepo;
  replyResults: ReplyResultsRepo;
  pendingEvents: PendingEventsRepo;
  botMessages: BotMessagesRepo;
  members: ConversationMembersRepo;
  roster: ConversationRoster;
  connectorMetadata: ChannelMetadataHydrator;
  schedules: SchedulesRepo;
  testChats: TestChatsRepo;
  testChatEvents: TestChatEventsRepo;
  mainOverrides: MainAgentOverridesRepo;
  users: GlobalUsersRepo;
  sseBroker: SseBroker;
  sdkEventLog: SdkEventLog;
  orchestrator: Orchestrator;
  testChatRegistry: TestChatRegistry;
  restartCopilot: () => Promise<CopilotRestartResult>;
  scheduleScanner: ScheduleScanner;
  workingHoursQueue: WorkingHoursQueueRepo;
  workingHoursScanner: WorkingHoursScanner;
  raiDailyDigest: RaiDailyDigestScheduler;
  resolveSandbox: (conversationId: string) => ResolvedSandboxPolicy | undefined;
}

interface RuntimeState {
  inboundPayloadTimer?: NodeJS.Timeout;
  inboundActivities: number;
  autoUpdater?: AutoUpdater;
  cfg: AgentConfig | null;
  botIconPath: string;
  pkce: TokenSource | null;
  channelMetadata: ChannelMetadataService | null;
  innerRelay: InnerRelayClient | null;
  relay: TwinRelayClient | null;
  bundle: OrchestratorBundle | null;
  signedInAs: string | null;
  relayConnected: boolean;
  relayConnecting?: boolean;
  relayStarting?: boolean;
  relayEverConnected?: boolean;
  uiMounted: boolean;
  lastConnectError: string | null;
  latestTeamsAppVersion?: string | null;
  acknowledgedTeamsAppVersion?: string | null;
  dismissedTeamsAppVersion?: string | null;
  teamsAppUpdateReason?: 'branding' | 'manifest' | null;
  connectAttempt?: number;
  /** Pending bounded backoff timer for transient boot auto-connect failures. */
  bootConnectRetryTimer?: NodeJS.Timeout | null;
  /** True once closeRuntime() has started tearing down this server instance. */
  closing?: boolean;
  /** Per-dataRoot twin-daemon client and active bot registration session. */
  daemonClient?: DaemonClient | null;
  daemonSession?: DaemonBotSession | null;
  /** Copilot CLI auth health & deduplicated Owner 1:1 alert controller. */
  copilotAuthController?: CopilotAuthHealthController;
  /** Lightweight sleep/hibernation wake detector for Relay + ScheduleScanner recovery. */
  wakeDetector?: SystemWakeDetector;
}

export interface ServerOptions {
  /** Preferred port; the server floats upward on EADDRINUSE and updates this
   *  field to the ACTUAL bound port before any consumer (tunnel) reads it. */
  port: number;
  /** Mutable: re-pointed to `<root>/<botAppId>` when onboarding re-homes. */
  paths: ConfigPaths;
  /** True when booted with no config — the UI offers onboarding/import. */
  onboarding?: boolean;
  /** Data root (`<root>/<botAppId>/`), required to re-home on onboard/import. */
  rootDir?: string;
  /** Known botAppId when a configured bot was selected at boot. */
  botAppId?: string;
  /** Pass-through of `--force` for lock stealing during re-home. */
  force?: boolean;
  /** In-process dependency injection for loopback integration hosts, never exposed by the CLI. */
  tokenSourceFactory?: (config: AgentConfig) => TokenSource;
  /** Test-only injection for the Relay client adapter. */
  relayClientFactory?: typeof createRelayClient;
  /** Test-only injection for the per-dataRoot daemon client (bypasses auto-spawn). */
  daemonClient?: DaemonClient | null;
  /** Optional bounded backoff schedule for transient boot auto-connect failures. */
  bootConnectRetry?: {
    delaysMs?: number[];
    jitterRatio?: number;
  };
  /** Test-only injection for new-bot onboarding launch. */
  launchOnboardNewBot?: (opts: { dataRoot: string }) => Promise<{ pid: number | null }>;
  /** Test-only override for Copilot CLI prewarm and auth probing. */
  copilotAuth?: {
    prewarm?: (onReady?: () => Promise<void>) => Promise<void>;
    probe?: () => Promise<CopilotAuthProbeInput>;
  };
  /** Local integration hosts own process replacement and isolated installation. */
  automaticUpdate?: Pick<AutoUpdateDependencies, 'install' | 'restart'>;
  /** Local integration hosts preserve their transport when replacing this client. */
  requestRestart?: () => Promise<void>;
  /** In-process observer for the loopback integration host; no Main HTTP/CLI exposure. */
  onLocalOrchestratorReady?: (orchestrator: Orchestrator) => void;
}

function requireLoopbackRelay(config: AgentConfig): void {
  const target = new URL(config.relayUrl);
  if (!['127.0.0.1', 'localhost', '[::1]'].includes(target.hostname)
    || !['http:', 'ws:', 'https:', 'wss:'].includes(target.protocol)
    || target.username || target.password) {
    throw new Error('Injected token sources require a loopback Relay.');
  }
}

/** Cached twin-main package version (from package.json). Exposed in /api/healthz
 *  so callers (e.g. the DevAgent installer) can tell whether a RUNNING instance
 *  is on the latest bundle without parsing logs. */
let _pkgVersion: string | null = null;
function pkgVersion(): string {
  if (_pkgVersion === null) {
    try {
      _pkgVersion = (JSON.parse(readFileSync(resolvePath(findPackageRoot(), 'package.json'), 'utf8')) as { version?: string }).version ?? '0.0.0';
    } catch {
      _pkgVersion = '0.0.0';
    }
  }
  return _pkgVersion;
}

/**
 * Cached fetch of the relay's currently-PROMOTED bundle version (the file the
 * relay serves at `<relay>/agent/version.json` — the same one `twin update`
 * installs). Drives the web-UI "Update available?" check. Cached ~60s; returns
 * the last good value (or null) on any failure so a flaky relay never breaks
 * the status endpoint. `relayUrl` may be ws(s):// — normalized to http(s)://.
 */
let _promotedVer: { value: string | null; at: number } = { value: null, at: 0 };
const PROMOTED_VER_TTL_MS = 60_000;
async function fetchPromotedVersion(relayUrl: string): Promise<string | null> {
  const now = Date.now();
  if (now - _promotedVer.at < PROMOTED_VER_TTL_MS) return _promotedVer.value;
  const httpsBase = relayUrl.replace(/^wss:/i, 'https:').replace(/^ws:/i, 'http:').replace(/\/+$/, '');
  try {
    const res = await fetch(`${httpsBase}/agent/version.json`, { signal: AbortSignal.timeout(5000) });
    if (!res.ok) {
      _promotedVer = { value: _promotedVer.value, at: now };
      return _promotedVer.value;
    }
    const body = (await res.json()) as { version?: unknown };
    const value = typeof body?.version === 'string' && body.version.length > 0 ? body.version : null;
    _promotedVer = { value, at: now };
    return value;
  } catch {
    _promotedVer = { value: _promotedVer.value, at: now };
    return _promotedVer.value;
  }
}

/**
 * Consolidated start-check log (point 5). One structured block at boot covering
 * the things that actually break Twin on a fresh machine: Node floor, native
 * sqlite, the lazy-installed Copilot CLI, data dir, and the build/version
 * marker (per AGENTS.md "log version on every boot"). Hard-fails on Node < 24
 * with the exact remediation, since nothing downstream can work without it.
 */
async function runPreflight(opts: ServerOptions): Promise<void> {
  const nodeMajor = parseInt(process.versions.node.split('.')[0] ?? '0', 10);

  let pkgRoot = '(unknown)';
  let version = '0.0.0';
  try {
    pkgRoot = findPackageRoot();
    const pj = JSON.parse(readFileSync(resolvePath(pkgRoot, 'package.json'), 'utf8')) as {
      version?: string;
    };
    version = pj.version ?? '0.0.0';
  } catch {
    /* best-effort */
  }

  let sqliteOk = false;
  let sqliteErr: string | undefined;
  try {
    ensureSqlite(pkgRoot);
    sqliteOk = true;
  } catch (err) {
    sqliteErr = (err as Error).message;
    blog.warn('[preflight] better-sqlite3 failed to load', { err: sqliteErr });
  }

  const cli = copilotCliState();

  blog.info('[preflight] twin-main boot check', {
    version,
    node: process.versions.node,
    nodeOk: nodeMajor >= 24,
    nodeAbi: process.versions.modules,
    platform: `${process.platform}-${process.arch}`,
    sqlite: sqliteOk ? 'ok' : 'FAILED',
    copilotCli: cli.installed ? 'installed' : 'will lazy-install on first session',
    copilotCliPath: cli.installed ? resolveCopilotCliPath() : null,
    copilotCliVersion: cli.version,
    dataDir: opts.paths.dataDir,
    port: opts.port,
    pkgRoot,
  });

  if (nodeMajor < 24) {
    const msg =
      `Node.js 24+ is required (found ${process.versions.node}). ` +
      'Install Node 26 LTS from https://nodejs.org; Node 24 remains supported.';
    blog.error('[preflight] FATAL: Node too old', { node: process.versions.node });
    throw new Error(msg);
  }

  if (!sqliteOk) {
    const msg =
      `better-sqlite3 native module failed to load (Node ${process.versions.node}, ` +
      `ABI ${process.versions.modules}, package ${pkgRoot}). ${sqliteErr}`;
    blog.error('[preflight] FATAL: better-sqlite3 failed to load', {
      node: process.versions.node,
      nodeAbi: process.versions.modules,
      err: sqliteErr,
    });
    throw new Error(msg);
  }
}

export async function startServer(opts: ServerOptions): Promise<ServerHandle> {
  if ((opts.requestRestart || opts.onLocalOrchestratorReady) && !opts.tokenSourceFactory)
    throw new Error('Local integration hooks require an injected loopback token source');
  configureRepoDataDir(opts.paths.dataDir);
  if (opts.tokenSourceFactory) {
    const config = await readConfig(opts.paths);
    if (!config) throw new Error('Injected token sources require a configured loopback Relay.');
    requireLoopbackRelay(config);
  }
  await runPreflight(opts);

  const state: RuntimeState = {
    cfg: null,
    botIconPath: opts.paths.botIconPath,
    pkce: null,
    channelMetadata: null,
    innerRelay: null,
    relay: null,
    bundle: null,
    signedInAs: null,
    inboundActivities: 0,
    relayConnected: false,
    relayConnecting: false,
    relayStarting: false,
    relayEverConnected: false,
    uiMounted: false,
    lastConnectError: null,
    latestTeamsAppVersion: null,
    acknowledgedTeamsAppVersion: null,
    dismissedTeamsAppVersion: null,
    teamsAppUpdateReason: null,
  };

  const app: Express = express();
  if (opts.automaticUpdate && !opts.tokenSourceFactory) throw new Error('Automatic-update lifecycle injection requires a loopback integration host');
  let autoRestarting = false;
  const updateActivity = new UpdateActivity();
  let idleReason = 'Waiting for runtime readiness';
  let journalError: string | null = null;
  const resolveAuthStateDataDir = (): string | null => (state.cfg ? opts.paths.dataDir : null);
  const ownerAuthAlerts = new OwnerAuthAlertCoordinator({
    dataDir: resolveAuthStateDataDir,
    resolveOwnerPersonal: () => state.bundle?.orchestrator.resolveVerifiedOwnerPersonal(),
    getRelay: () => state.relay,
    isRelayConnected: () => currentRelayConnected(state),
    lastUserActor: (conversationId) => state.bundle?.events.lastUserActor(conversationId),
  });
  const copilotAuthController = new CopilotAuthHealthController({
    dataDir: resolveAuthStateDataDir,
    usesCustomProvider: () => false,
    invalidateAuthCache: invalidateCopilotAuthCache,
    probeAuth: opts.copilotAuth?.probe ?? (async () => {
      const cliStatus = await getCopilotCliStatus();
      const status: CopilotAuthProbeStatus =
        cliStatus.state === 'connected' && cliStatus.auth
          ? (cliStatus.auth.isAuthenticated ? 'authenticated' : 'unauthenticated')
          : 'unknown';
      return { status, statusMessage: cliStatus.auth?.statusMessage?.trim() || null };
    }),
    ownerAlerts: ownerAuthAlerts,
  });
  state.copilotAuthController = copilotAuthController;
  const runPrewarmCopilotCli = opts.copilotAuth?.prewarm ?? prewarmCopilotCli;
  const refreshCopilotAuthHealth = async (): Promise<void> => {
    if (state.closing) return;
    await copilotAuthController.refresh({ invalidateCache: true });
  };
  trackUpdateActivity(app, updateActivity);
  const updateIdle = (): boolean => {
    const bundle = state.bundle;
    const idle = !!bundle && state.relayConnected && state.inboundActivities === 0 && bundle.orchestrator.isIdleForUpdate()
      && !bundle.testChatRegistry.hasRunningTurns() && !bundle.scheduleScanner.isBusy()
      && !bundle.workingHoursScanner?.isBusy();
    idleReason = !bundle ? 'Runtime is not ready'
      : !state.relayConnected ? 'Relay is disconnected'
      : state.inboundActivities > 0 ? 'An inbound request is still being handled'
      : !bundle.orchestrator.isIdleForUpdate() ? 'Main work is active, queued or undergoing maintenance'
      : bundle.testChatRegistry.hasRunningTurns() ? 'A test-chat operation is running'
      : bundle.scheduleScanner.isBusy() ? 'A scheduled operation is running'
      : bundle.workingHoursScanner?.isBusy() ? 'Working-hours queue drain is running'
      : 'Waiting for 30 seconds quiet after completed work or an HTTP operation';
    if (!idle) updateActivity.touch();
    const lastWork = bundle ? Math.max(
      bundle.conversations.maxLastEventAt() ?? 0,
      bundle.orchestrator.lastUpdateActivityAt,
      bundle.testChatRegistry.lastUpdateActivityAt,
      bundle.scheduleScanner.lastUpdateActivityAt,
      bundle.workingHoursScanner?.lastUpdateActivityAt ?? 0,
    ) : 0;
    const quiet = idle && updateActivity.isQuiet(lastWork);
    if (quiet) idleReason = 'No active work; 30-second quiet window satisfied';
    return quiet;
  };
  /**
   * Positive update-idle check for machine-wide daemon health probes: enforces all
   * active/queued work checks and the 30-second quiet window without letting a
   * disconnected/unauthenticated idle bot starve other bots on the machine.
   */
  const daemonUpdateIdle = (): { idle: boolean; reason: string } => {
    const bundle = state.bundle;
    const workIdle = state.inboundActivities === 0 && (
      !bundle || (
        bundle.orchestrator.isIdleForUpdate()
        && !bundle.testChatRegistry.hasRunningTurns()
        && !bundle.scheduleScanner.isBusy()
        && !bundle.workingHoursScanner?.isBusy()
      )
    );
    if (!workIdle) {
      updateActivity.touch();
      const reason = state.inboundActivities > 0 ? 'An inbound request is still being handled'
        : bundle && !bundle.orchestrator.isIdleForUpdate() ? 'Main work is active, queued or undergoing maintenance'
        : bundle && bundle.testChatRegistry.hasRunningTurns() ? 'A test-chat operation is running'
        : bundle && bundle.scheduleScanner.isBusy() ? 'A scheduled operation is running'
        : 'Working-hours queue drain is running';
      return { idle: false, reason };
    }
    const lastWork = bundle ? Math.max(
      bundle.conversations.maxLastEventAt() ?? 0,
      bundle.orchestrator.lastUpdateActivityAt,
      bundle.testChatRegistry.lastUpdateActivityAt,
      bundle.scheduleScanner.lastUpdateActivityAt,
      bundle.workingHoursScanner?.lastUpdateActivityAt ?? 0,
    ) : 0;
    if (!updateActivity.isQuiet(lastWork)) {
      return { idle: false, reason: 'Waiting for 30 seconds quiet after completed work or an HTTP operation' };
    }
    return { idle: true, reason: 'No active work; 30-second quiet window satisfied' };
  };
  const collectIdleBlockers = () => {
    const bundle = state.bundle;
    if (!bundle) {
      return [{ kind: 'system', id: 'runtime', title: 'Runtime', detail: 'Not ready', teamsThreadUrl: null, consolePath: null, canStop: false }];
    }
    const blockers = [
      ...(!state.relayConnected ? [{ kind: 'system', id: 'relay', title: 'Relay', detail: 'Disconnected', teamsThreadUrl: null, consolePath: null, canStop: false }] : []),
      ...(state.inboundActivities > 0 ? [{ kind: 'system', id: 'inbound', title: 'Inbound Teams request', detail: `${state.inboundActivities} in progress`, teamsThreadUrl: null, consolePath: null, canStop: false }] : []),
      ...bundle.orchestrator.updateIdleBlockers(),
      ...bundle.testChatRegistry.runningTestChatBlockers(),
      ...(bundle.scheduleScanner.isBusy() ? [{ kind: 'system', id: 'schedule-scanner', title: 'Scheduled operation', detail: 'Running', teamsThreadUrl: null, consolePath: '#/schedules', canStop: false }] : []),
      ...(bundle.workingHoursScanner?.isBusy() ? [{ kind: 'system', id: 'working-hours', title: 'Working-hours queue drain', detail: 'Running', teamsThreadUrl: null, consolePath: null, canStop: false }] : []),
    ];
    return blockers;
  };
  const candidateInScope = async (candidate: UpdateMetadata): Promise<boolean> => {
    const channel = await readAutoUpdateChannel(opts.paths);
    const versions = await fetchUpdateVersions(state.cfg!.relayUrl);
    const selected = versions[channel];
    if (versions.errors[channel]) throw new Error(versions.errors[channel]);
    return !!selected && typeof selected === 'object' && 'version' in selected && 'sha256' in selected
      && 'bundle' in selected && 'platform' in selected && 'size' in selected
      && selected.version === candidate.version && selected.sha256 === candidate.sha256
      && selected.bundle === candidate.bundle && selected.platform === candidate.platform && selected.size === candidate.size;
  };
  const autoUpdater = new AutoUpdater({
    running: pkgVersion(),
    enabled: async () => !isSelfUpdateDisabled() && !!state.cfg && await readAutoUpdate(opts.paths),
    candidate: async () => fetchUpdateCandidate(state.cfg!.relayUrl, pkgVersion(), await readAutoUpdateChannel(opts.paths),
      (version, reason) => autoUpdater.record('skipped', reason, version)),
    idle: updateIdle,
    idleReason: () => { updateIdle(); return idleReason; },
    allowed: candidateInScope,
    install: (candidate, progress) => {
      if (opts.automaticUpdate) return opts.automaticUpdate.install(candidate, progress);
      return Promise.reject(new Error(SELF_UPDATE_DISABLED_REASON));
    },
    onEvent: event => {
      try { appendUpdateEvent(opts.paths.dataDir, event); journalError = null; }
      catch (error) {
        journalError = (error as Error).message;
        blog.error('automatic update journal write failed', { error: journalError });
      }
    },
    restart: async candidate => {
      const bundle = state.bundle;
      if (!bundle || !state.cfg) return false;
      if (!await candidateInScope(candidate) || !updateIdle() || !bundle.orchestrator.tryPauseForUpdate()) {
        return false;
      }
      const recover = (error: Error): void => {
        if (keepStoppedOnRestartFailure(error, candidate.version)) return;
        autoRestarting = false;
        bundle.orchestrator.resumeAfterUpdateFailure();
        bundle.scheduleScanner.start();
        bundle.workingHoursScanner?.start();
        bundle.raiDailyDigest.start();
        autoUpdater.status.phase = 'error';
        autoUpdater.status.error = error.message;
        autoUpdater.status.reason = error.message;
        autoUpdater.record('error', error.message, candidate.version);
        blog.error('automatic restart failed', { error: error.message });
        state.relay = null;
        state.innerRelay = null;
        void connectIfReady(state, opts, app).catch(err => blog.error('update recovery reconnect failed', { error: String(err) }));
      };
      try {
        autoRestarting = true;
        if (!opts.automaticUpdate) throw new Error(SELF_UPDATE_DISABLED_REASON);
        const started = await opts.automaticUpdate.restart(candidate);
        bundle.scheduleScanner.stop();
        bundle.workingHoursScanner?.stop();
        bundle.raiDailyDigest.stop();
        state.relay?.stop();
        state.relayConnected = false;
        return started;
      } catch (error) { recover(error as Error); throw error; }
    },
  });
  state.autoUpdater = autoUpdater;
  state.wakeDetector = new SystemWakeDetector({
    onWake: (event) => {
      state.relay?.onSystemWake(event.jumpMs);
      state.bundle?.scheduleScanner.onSystemWake(event.jumpMs);
    },
  });
  app.use((req, res, next) => {
    // Reject non-loopback Host headers on ALL requests (including GET) to prevent
    // DNS rebinding against the local loopback console.
    if (!isAllowedLoopbackHost(req.get('host'))) {
      res.status(403).json({ error: 'LOOPBACK_HOST_REQUIRED' });
      return;
    }
    // Local Console runs strictly on 127.0.0.1 in the user's browser — disallow framing.
    res.setHeader('Content-Security-Policy', "frame-ancestors 'none'");
    next();
  });
  app.use((req, res, next) => {
    // Block cross-site browser mutations against the local loopback console.
    if (['GET', 'HEAD', 'OPTIONS'].includes(req.method.toUpperCase())) {
      next();
      return;
    }
    const fetchSite = req.get('sec-fetch-site');
    if (fetchSite === 'cross-site') {
      res.status(403).json({ error: 'CROSS_SITE_FORBIDDEN' });
      return;
    }
    const origin = req.get('origin');
    if (origin && origin !== `http://${req.get('host')}`) {
      res.status(403).json({ error: 'CROSS_SITE_FORBIDDEN' });
      return;
    }
    next();
  });
  app.use((req, res, next) => {
    if (autoRestarting && req.path !== '/api/prepare-stop' && !['GET', 'HEAD', 'OPTIONS'].includes(req.method)) {
      res.set('Retry-After', '5').status(503).json({ error: 'UPDATE_RESTARTING', message: 'Twin is restarting after an automatic update; retry shortly.' });
      return;
    }
    if (!['GET', 'HEAD', 'OPTIONS'].includes(req.method)) {
      const finish = updateActivity.begin();
      res.once('finish', finish);
      res.once('close', finish);
    }
    next();
  });
  let restartPending = false;
  let restartError: string | null = null;
  let runtimeClosing: Promise<void> | undefined;
  const rejectDuringRestart = (req: Request, res: Response, next: NextFunction): void => {
    if (restartPending && req.path.startsWith('/api/')
      && !['/api/healthz', '/api/status', '/api/prepare-stop'].includes(req.path)) {
      res.status(503).json({ ok: false, error: restartError ?? 'Twin is restarting. Wait for the new process.' });
      return;
    }
    next();
  };
  app.use(rejectDuringRestart);
  app.use(express.json({ limit: '1mb' }));
  app.use(rejectDuringRestart);
  const upload = multer({ storage: multer.memoryStorage(), limits: { fileSize: 4 * 1024 * 1024 } });

  // Mount the SPA static assets immediately so the UI shell loads even
  // before a bundle has been imported. The SPA reads /api/status and
  // renders its Settings page when cfgLoaded=false so the user can
  // onboard from the same console — no separate /portal page needed.
  const staticMounted = mountStaticUi(app, (line) => blog.info(line));

  // Config load + relay connect happen AFTER the port is bound (below).
  // Console routes are registered first (so the UI never 404s during init).

  // Tracks the CURRENTLY-owned bot data dir (for the runtime lock). Null while
  // onboarding (no bot yet); set once onboarding re-homes into <root>/<botAppId>.
  const active: { dataDir: string | null; botAppId?: string } = {
    dataDir: opts.onboarding ? null : opts.paths.dataDir,
    botAppId: opts.botAppId,
  };

  interface OnboardSecuritySelection {
    modeId: SecurityModeId;
    acknowledgeMessageChecksCost?: boolean;
    acknowledgeAllUpRisk?: boolean;
  }

  function parseBooleanFlag(value: unknown): boolean {
    return value === true || value === 'true' || value === '1';
  }

  async function parseOnboardSecuritySelection(
    raw: { securityMode?: unknown; acknowledgeMessageChecksCost?: unknown; acknowledgeAllUpRisk?: unknown },
  ): Promise<OnboardSecuritySelection | undefined> {
    if (raw.securityMode === undefined || raw.securityMode === null || raw.securityMode === '') {
      return undefined;
    }
    const parsed = SecurityModeIdSchema.safeParse(raw.securityMode);
    if (!parsed.success) {
      throw new Error(`Invalid securityMode "${String(raw.securityMode)}". Expected sandbox, recommended, or all-up.`);
    }
    const modeId = parsed.data;
    const acknowledgeAllUpRisk = parseBooleanFlag(raw.acknowledgeAllUpRisk);
    const acknowledgeMessageChecksCost = parseBooleanFlag(raw.acknowledgeMessageChecksCost);
    if (modeId === 'all-up' && !acknowledgeAllUpRisk) {
      throw new Error('Confirm All-Up risk (shell tools & disabled AI reply check in shared spaces) before connecting.');
    }
    return { modeId, acknowledgeMessageChecksCost, acknowledgeAllUpRisk };
  }

  async function seedFreshOnboardSecurityFiles(
    targetPaths: ConfigPaths,
    selection?: OnboardSecuritySelection,
  ): Promise<void> {
    if (existsSync(targetPaths.configPath) || existsSync(targetPaths.dbPath)) return;
    await fs.mkdir(targetPaths.dataDir, { recursive: true });
    const modeId: SecurityModeId = selection?.modeId ?? 'sandbox';
    if (!existsSync(targetPaths.overridesPath)) {
      const defaultOrConsentedRai = selection?.acknowledgeMessageChecksCost
        ? { mode: 'on' as const, retryRejectedOutput: true, costConsent: 'fork-authorization-retry-v1' as const }
        : { mode: 'on' as const, retryRejectedOutput: true, defaultedFromSecurityMode: true as const };
      if (modeId === 'sandbox') {
        await patchLocalOverridesSandbox(targetPaths, () => structuredClone(SANDBOX_MODE_OVERRIDE));
        await patchLocalOverridesWorkiqDefault(targetPaths, false);
        await patchLocalOverridesMessageChecks(targetPaths, defaultOrConsentedRai);
      } else if (modeId === 'recommended') {
        await patchLocalOverridesSandbox(targetPaths, () => ({ enabled: false }));
        await patchLocalOverridesWorkiqDefault(targetPaths, false);
        await patchLocalOverridesMessageChecks(targetPaths, defaultOrConsentedRai);
      } else {
        await patchLocalOverridesSandbox(targetPaths, () => ({ enabled: false }));
        await patchLocalOverridesWorkiqDefault(targetPaths, true);
        await patchLocalOverridesMessageChecks(targetPaths, { mode: 'off' });
      }
    }
    const extPath = joinPath(targetPaths.dataDir, 'external-tool-policy.json');
    if (!existsSync(extPath)) {
      if (modeId === 'sandbox') {
        new ExternalToolPolicy(extPath).set('none', undefined, true);
      } else if (modeId === 'recommended') {
        new ExternalToolPolicy(extPath).set('custom', [...RECOMMENDED_LIMITED_TOOLS], true);
      } else {
        new ExternalToolPolicy(extPath).set('all', undefined, true);
      }
    }
  }

  async function rehomeOnboard(
    cfg: AgentConfig,
    icon?: Buffer | null,
    selection?: OnboardSecuritySelection,
  ): Promise<void> {
    const root = opts.rootDir ?? opts.paths.dataDir;
    const newPaths = resolveConfigPaths(joinPath(root, cfg.botAppId));
    await acquireBotLock(newPaths.dataDir, cfg.botAppId, opts.force);
    await seedFreshOnboardSecurityFiles(newPaths, selection);
    await writeBundle(newPaths, { config: cfg, icon });
    opts.paths = newPaths;
    state.botIconPath = newPaths.botIconPath;
    configureRepoDataDir(newPaths.dataDir);
    configureLogDir(newPaths.logsDir);
    recordBoundPort(newPaths.dataDir, opts.port, cfg.botAppId);
    active.dataDir = newPaths.dataDir;
    active.botAppId = cfg.botAppId;
    state.cfg = cfg;
    await initRuntime(state, opts);
    void runPrewarmCopilotCli(refreshCopilotAuthHealth);
    blog.info('onboarding re-homed', { bot: cfg.botAppId.slice(0, 8), dataDir: newPaths.dataDir });
  }

  // ---- portal routes (always registered) -------------------------------
  //
  // The SPA index.html is served by the `mountStaticUi` middleware above.
  // The SPA renders its Settings page when /api/status reports cfgLoaded=false
  // so first-time users can onboard from the same console — no separate
  // portal page needed.
  //
  // We keep /portal as a deprecated fallback for headless / non-SPA clients
  // (it still renders the old server-side onboarding form).
  const fallbackPortal = (): string =>
    renderPortal({ ...snapshot(state, opts.port), staticMissing: !staticMounted });
  app.get(['/portal', '/portal/'], (_req: Request, res: Response) => {
    res.set('content-type', 'text/html; charset=utf-8').send(fallbackPortal());
  });
  // Final fallback for `/` only when no static dir was found (e.g. dev
  // build with no dist/web/static/). The express.static middleware above
  // serves index.html when it exists, so this rarely fires.
  app.get('/', (_req: Request, res: Response) => {
    res.set('content-type', 'text/html; charset=utf-8').send(fallbackPortal());
  });

  // Helper: did the client ask for JSON? SPA fetches set `Accept: application/json`.
  const wantsJson = (req: Request): boolean => {
    const accept = (req.headers.accept ?? '').toLowerCase();
    return accept.includes('application/json') || accept.startsWith('application/json');
  };

  app.get('/api/status', (_req: Request, res: Response) => {
    res.json(snapshot(state, opts.port));
  });
  // Before connectIfReady() finishes mountTwinUi(), /api/twin/* routes are not
  // yet registered on Express. Return a structured 503 state instead of bare
  // Express HTML 404 so the Console shows an actionable onboarding/startup
  // state and auto-recovers as soon as the runtime finishes mounting.
  app.use('/api/twin', (_req: Request, res: Response, next: NextFunction) => {
    if (state.uiMounted) {
      next();
      return;
    }
    if (!state.cfg) {
      res.status(503).json({
        error: 'NOT_CONFIGURED',
        message: 'No bot is configured yet. Complete onboarding in Settings first.',
      });
      return;
    }
    if (state.lastConnectError) {
      res.status(503).json({
        error: 'CONNECT_FAILED',
        message: state.lastConnectError,
      });
      return;
    }
    res.status(503).json({
      error: 'STARTING',
      message: 'Twin is finishing startup and connecting to the relay…',
    });
  });
  const teamsAppAckRateLimit = rateLimit({
    windowMs: 60_000,
    limit: 60,
    standardHeaders: true,
    legacyHeaders: false,
  });
  for (const [action, key] of [
    ['acknowledge', 'acknowledgedTeamsAppVersion'],
    ['dismiss', 'dismissedTeamsAppVersion'],
  ] as const) {
    app.post(`/api/teams-app/${action}`, teamsAppAckRateLimit, async (req: Request, res: Response) => {
      if (!state.cfg) {
        res.status(409).json({ ok: false, error: 'no bot configured' });
        return;
      }
      const requested = typeof req.body?.version === 'string' && req.body.version.trim()
        ? req.body.version.trim()
        : state.latestTeamsAppVersion;
      if (!isValidTeamsAppVersion(requested)) {
        res.status(400).json({ ok: false, error: 'Provide a valid Teams app version (e.g. 1.2.4).' });
        return;
      }
      try {
        const saved = await patchTeamsAppVersion(opts.paths, key, requested);
        if (action === 'acknowledge') state.acknowledgedTeamsAppVersion = saved;
        else state.dismissedTeamsAppVersion = saved;
        if (action === 'acknowledge' && state.latestTeamsAppVersion
          && compareTeamsAppVersions(saved, state.latestTeamsAppVersion) >= 0) {
          state.teamsAppUpdateReason = null;
        }
        const status = snapshot(state, opts.port);
        res.json({ ok: true, teamsApp: status.teamsApp, status });
      } catch (err) {
        blog.warn('Teams app preference save failed', { action, err: (err as Error).message });
        res.status(500).json({ ok: false, error: (err as Error).message });
      }
    });
  }
  registerBotIconRoute(app, state);
  registerBotIdentityRoutes(app, state, {
    snapshot: () => snapshot(state, opts.port),
    getBotPersonaPath: () => opts.paths.botPersonaPath,
    applyProfileSync: (profile) => applyBotProfileSync(state, opts.paths, profile),
  });

  const authLoginRateLimit = rateLimit({
    windowMs: 60_000,
    limit: 30,
    standardHeaders: true,
    legacyHeaders: false,
  });

  // Explicit, user-triggered interactive sign-in (point 7). This is the ONLY
  // place WAM may prompt — never on boot or background reconnect.
  app.post('/api/auth/login', authLoginRateLimit, async (_req: Request, res: Response) => {
    if (!state.pkce || !(state.pkce instanceof ChainedTokenSource)) {
      res.status(409).json({ ok: false, error: 'not configured — onboard a bundle first' });
      return;
    }
    if (!state.pkce.interactiveAvailable) {
      res.status(400).json({ ok: false, error: 'interactive auth not available' });
      return;
    }
    state.pkce.enableInteractive();
    try {
      await state.pkce.getToken();
      state.lastConnectError = null;
      void connectIfReady(state, opts, app).catch((err) => {
        blog.warn('post-login connect failed', { err: (err as Error).message });
      });
      blog.info('interactive sign-in succeeded', { path: state.pkce.lastPath });
      res.json({ ok: true, status: snapshot(state, opts.port) });
    } catch (err) {
      const msg = formatAuthFailure(err);
      state.lastConnectError = msg;
      blog.warn('interactive sign-in failed', { err: msg });
      res.status(502).json({ ok: false, error: msg });
    }
  });

  app.get('/api/healthz', (_req: Request, res: Response) => {
    // Cheap busy/idle subset of /api/twin/workload so a caller can gate a
    // stop/restart on ONE probe (the full items[] is built by the workload
    // route). Turns + running sub-agents only — no schedule window, no full
    // item list. Never throws: a healthz probe must always answer.
    let busy = false;
    let idleMs: number | null = null;
    let pendingPermissionCount = 0;
    let activeThreads: Array<{
      conversationId: string;
      title: string;
      kind: string;
      inFlight: boolean;
      pendingDepth: number;
      detail: string;
      consolePath: string | null;
      teamsThreadUrl: string | null;
      currentTurnMessage: string | null;
      actorName: string | null;
      source: string | null;
      startedAt: number | null;
    }> = [];
    try {
      const b = state.bundle;
      if (b) {
        activeThreads = b.orchestrator.activeThreadsSnapshot();
        for (const tc of b.testChatRegistry.runningTestChatBlockers()) {
          activeThreads.push({
            conversationId: tc.id,
            title: tc.title,
            kind: 'test-chat',
            inFlight: true,
            pendingDepth: 0,
            detail: tc.detail,
            consolePath: tc.consolePath,
            teamsThreadUrl: null,
            currentTurnMessage: null,
            actorName: null,
            source: 'test-chat',
            startedAt: null,
          });
        }
        busy = activeThreads.length > 0 || b.orchestrator.workloadSnapshot().length > 0;
        pendingPermissionCount = b.orchestrator.nativePermissions.pendingCount();
        const maxEvt = b.conversations.maxLastEventAt();
        idleMs = maxEvt != null ? Math.max(0, Date.now() - maxEvt) : null;
      }
    } catch {
      /* healthz must never throw — fall back to busy=false, idleMs=null */
    }
    const relayConnected = currentRelayConnected(state);
    const relayStarting = currentRelayStarting(state);
    const uiMounted = state.uiMounted;
    const ready = !!state.cfg && relayConnected && uiMounted && !restartError && !state.lastConnectError;
    let isUpdateIdle = false;
    let isUpdateIdleReason: string | null = null;
    try {
      const check = daemonUpdateIdle();
      isUpdateIdle = check.idle;
      isUpdateIdleReason = check.reason;
    } catch {
      isUpdateIdle = false;
      isUpdateIdleReason = 'Update idle check failed';
    }
    res.json({
      ok: true,
      ready,
      pid: process.pid,
      version: pkgVersion(),
      port: opts.port,
      botAppId: state.cfg?.botAppId ?? active.botAppId ?? null,
      dataDir: opts.paths.dataDir,
      cfgLoaded: !!state.cfg,
      onboarding: !!opts.onboarding && !state.cfg,
      relayConnected,
      relayStarting,
      uiMounted,
      lastConnectError: state.lastConnectError,
      restartError,
      busy,
      activeThreadCount: activeThreads.length,
      pendingPermissionCount,
      activeThreads,
      updateIdle: isUpdateIdle,
      updateIdleReason: isUpdateIdleReason,
      idleMs,
    });
  });

  // ---- env readiness (#32) -------------------------------------------
  // Shared check (Copilot CLI / GitHub / Azure login). Azure reflects real
  // token health via the live token source, not merely whether `az` is on PATH.
  app.get('/api/env-readiness', async (_req: Request, res: Response) => {
    res.set('Cache-Control', 'no-store');
    try {
      const readiness = await checkEnvReadiness({
        tokenSource: state.pkce,
        tenantId: state.cfg?.aadTenantId,
        configPaths: opts.paths,
      });
      if (state.cfg && state.pkce && [readiness.copilot, readiness.github, readiness.azure].every(check => check.ok)) {
        res.set('Cache-Control', 'private, max-age=60');
      }
      res.json(readiness);
    } catch (err) {
      res.status(500).json({ error: (err as Error).message });
    }
  });

  // Advisory only: quota failures never participate in environment readiness,
  // startup, authentication, agent budgets, or conversation delivery.
  app.get('/api/copilot-quota', async (_req: Request, res: Response) => {
    res.json(await getCopilotQuota());
  });

  const adminActionRateLimit = rateLimit({
    windowMs: 60_000,
    limit: 60,
    standardHeaders: true,
    legacyHeaders: false,
  });

  // ---- machine-level daemon proxy (/api/machine/*) -------------------
  // Proxies owner-scoped machine operations to this dataRoot's twin-daemon
  // over local Named Pipe / UDS. Enforces state.cfg.ownerOid so one bot's
  // Console can never inspect or control another owner's bots.
  const resolveDaemonDataRoot = (): string => resolveDaemonDataRootForBot(opts, state.cfg?.botAppId);
  const getMachineDaemonClient = async (): Promise<DaemonClient | null> => {
    if (opts.daemonClient !== undefined) return opts.daemonClient;
    if (state.daemonClient && await state.daemonClient.isAlive()) return state.daemonClient;
    const client = await ensureDaemonRunning(resolveDaemonDataRoot());
    if (client) state.daemonClient = client;
    return client;
  };
  const requireConfiguredOwner = (res: Response): string | null => {
    const ownerOid = state.cfg?.ownerOid?.trim();
    if (!ownerOid) {
      res.status(409).json({ ok: false, error: 'Bot is not configured yet' });
      return null;
    }
    return ownerOid;
  };
  const requireSameOriginConsole = (req: Request, res: Response): boolean => {
    const site = req.get('sec-fetch-site');
    if (site && site !== 'same-origin' && site !== 'none') {
      res.status(403).json({ ok: false, error: 'OWNER_CONSOLE_ONLY' });
      return false;
    }
    return true;
  };
  const isCurrentBotTarget = (botAppId: string): boolean => {
    const selfId = state.cfg?.botAppId?.trim();
    return Boolean(selfId && botAppId.trim().toLowerCase() === selfId.toLowerCase());
  };
  const sendMachineProxyError = (res: Response, err: unknown, fallback = 'Machine service request failed'): void => {
    const rawStatus = (err as { status?: unknown })?.status;
    const status = typeof rawStatus === 'number' && Number.isInteger(rawStatus) && rawStatus >= 400 && rawStatus < 600
      ? rawStatus
      : 502;
    if (status >= 500) {
      blog.warn('machine daemon proxy failed', { status, err: (err as Error)?.message ?? String(err) });
      res.status(status).json({ ok: false, error: fallback });
    } else {
      const msg = err instanceof Error && err.message ? err.message : fallback;
      res.status(status).json({ ok: false, error: msg });
    }
  };

  app.get('/api/machine/summary', async (_req: Request, res: Response) => {
    res.set('Cache-Control', 'no-store');
    const ownerOid = requireConfiguredOwner(res);
    if (!ownerOid) return;
    const dataRoot = resolveDaemonDataRoot();
    try {
      const client = await getMachineDaemonClient();
      if (!client) {
        res.status(503).json({ ok: false, error: 'Machine service is unavailable' });
        return;
      }
      const [diag, configResp, readiness] = await Promise.all([
        client.getDiagnostics(ownerOid),
        client.getMachineConfig().catch(() => null),
        checkEnvReadiness({
          tokenSource: state.pkce,
          tenantId: state.cfg?.aadTenantId,
          configPaths: opts.paths,
        }).catch(() => null),
      ]);
      res.json({
        ok: true,
        currentBotAppId: state.cfg?.botAppId ?? null,
        dataRoot,
        daemon: diag.daemon,
        runtime: diag.runtime,
        bots: diag.bots,
        capabilities: diag.capabilities ?? { devtunnel: false, autoUpdate: false, keepWarm: false, tokenBroker: false },
        devtunnel: diag.devtunnel,
        metrics: diag.metrics ?? null,
        machineConfig: configResp?.config ?? null,
        update: null,
        readiness,
      });
    } catch (err) {
      sendMachineProxyError(res, err);
    }
  });

  app.post('/api/machine/bots/:botAppId/start', adminActionRateLimit, express.json(), async (req: Request, res: Response) => {
    if (!requireSameOriginConsole(req, res)) return;
    const ownerOid = requireConfiguredOwner(res);
    if (!ownerOid) return;
    try {
      const client = await getMachineDaemonClient();
      if (!client) { res.status(503).json({ ok: false, error: 'Machine service is unavailable' }); return; }
      const result = await client.startBot(String(req.params.botAppId), ownerOid);
      res.json(result);
    } catch (err) {
      sendMachineProxyError(res, err);
    }
  });

  app.post('/api/machine/bots/:botAppId/stop', adminActionRateLimit, express.json(), async (req: Request, res: Response) => {
    if (!requireSameOriginConsole(req, res)) return;
    const ownerOid = requireConfiguredOwner(res);
    if (!ownerOid) return;
    const targetBotId = String(req.params.botAppId);
    const ifIdle = req.body?.ifIdle === true;
    const force = req.body?.force === true;
    try {
      const client = await getMachineDaemonClient();
      if (!client) { res.status(503).json({ ok: false, error: 'Machine service is unavailable' }); return; }
      if (isCurrentBotTarget(targetBotId)) {
        if (!await client.isAlive()) {
          res.status(503).json({ ok: false, error: 'Machine service is unavailable' });
          return;
        }
        if (ifIdle) {
          const check = daemonUpdateIdle();
          if (!check.idle) {
            res.status(409).json({ ok: false, error: check.reason });
            return;
          }
        }
        res.status(202).json({ ok: true, self: true, accepted: true, action: 'stop' });
        res.once('finish', () => {
          void client.stopBot(targetBotId, { ownerOid, ifIdle, force }).catch((err) => {
            blog.error('deferred self-stop via daemon failed', { err: (err as Error).message });
          });
        });
        return;
      }
      const result = await client.stopBot(targetBotId, { ownerOid, ifIdle, force });
      res.json(result);
    } catch (err) {
      sendMachineProxyError(res, err);
    }
  });

  app.post('/api/machine/bots/:botAppId/restart', adminActionRateLimit, express.json(), async (req: Request, res: Response) => {
    if (!requireSameOriginConsole(req, res)) return;
    const ownerOid = requireConfiguredOwner(res);
    if (!ownerOid) return;
    const targetBotId = String(req.params.botAppId);
    const ifIdle = req.body?.ifIdle === true;
    try {
      const client = await getMachineDaemonClient();
      if (!client) { res.status(503).json({ ok: false, error: 'Machine service is unavailable' }); return; }
      if (isCurrentBotTarget(targetBotId)) {
        if (!await client.isAlive()) {
          res.status(503).json({ ok: false, error: 'Machine service is unavailable' });
          return;
        }
        if (ifIdle) {
          const check = daemonUpdateIdle();
          if (!check.idle) {
            res.status(409).json({ ok: false, error: check.reason });
            return;
          }
        }
        res.status(202).json({ ok: true, self: true, accepted: true, action: 'restart' });
        res.once('finish', () => {
          void client.restartBot(targetBotId, { ownerOid, ifIdle }).catch((err) => {
            blog.error('deferred self-restart via daemon failed', { err: (err as Error).message });
          });
        });
        return;
      }
      const result = await client.restartBot(targetBotId, { ownerOid, ifIdle });
      res.json(result);
    } catch (err) {
      sendMachineProxyError(res, err);
    }
  });

  // Import bots from an existing data dir (e.g. migrating dev → installed mode).
  // Copies each discovered bot's config/db/etc into <root>/<botAppId>. When the
  // import yields exactly one bot during onboarding, re-homes + runs it.

  app.post('/api/import-data-dir', adminActionRateLimit, async (req: Request, res: Response) => {
    const respondJson = wantsJson(req);
    const sourcePath = typeof req.body?.sourcePath === 'string' ? req.body.sourcePath.trim() : '';
    const fail = (code: number, msg: string): void => {
      res.status(code).json({ ok: false, error: msg });
    };
    try {
      if (!sourcePath) return fail(400, 'missing sourcePath');
      if (!opts.rootDir) return fail(409, 'import is only available during onboarding (empty data root)');
      const source = resolveLocalPath(sourcePath);
      if (!source) return fail(400, 'invalid local sourcePath');
      if (!existsSync(source)) return fail(400, `source path not found: ${source}`);

      const found = await discoverImportableBots(source);
      if (found.length === 0) return fail(400, `no bot data dirs found under ${source}`);

      const results: Array<{ botAppId: string; displayName: string; status: string }> = [];
      const importedCfgs: AgentConfig[] = [];
      for (const bot of found) {
        const target = joinPath(opts.rootDir, bot.botAppId);
        if (existsSync(joinPath(target, 'config.json'))) {
          results.push({ botAppId: bot.botAppId, displayName: bot.displayName, status: 'skipped (exists)' });
          continue;
        }
        const live = await getLiveOwner(bot.dataDir);
        if (live) {
          results.push({ botAppId: bot.botAppId, displayName: bot.displayName, status: 'skipped (source running)' });
          continue;
        }
        try {
          const cfg = await copyBotDir(bot.dataDir, target);
          importedCfgs.push(cfg);
          results.push({ botAppId: bot.botAppId, displayName: bot.displayName, status: 'imported' });
        } catch (err) {
          results.push({ botAppId: bot.botAppId, displayName: bot.displayName, status: `failed: ${(err as Error).message}` });
        }
      }

      // Auto-run only when exactly one bot was imported and we're onboarding.
      let activated: string | null = null;
      if (!state.cfg && importedCfgs.length === 1) {
        await rehomeOnboard(importedCfgs[0]);
        void connectIfReady(state, opts, app).catch((err) => {
          blog.warn('post-import connect failed', { err: (err as Error).message });
        });
        activated = importedCfgs[0].botAppId;
      }

      blog.info('import-data-dir complete', { source, results, activated });
      const payload = {
        ok: true,
        imported: results,
        activated,
        note:
          importedCfgs.length > 1 && !activated
            ? 'Imported multiple bots. Restart twin and pick one (it will prompt, or use --bot <id>).'
            : undefined,
        status: snapshot(state, opts.port),
      };
      if (respondJson) res.json(payload);
      else res.redirect(303, '/');
    } catch (err) {
      if (err instanceof BotLockError) return fail(409, err.message);
      blog.warn('import-data-dir failed', { err: (err as Error).message });
      fail(400, `import failed: ${(err as Error).message}`);
    }
  });

  // Shared by the zip upload and the cloud picker: both end up with the same
  // bundle bytes, so they must take the identical import path.
  class OnboardConflict extends Error {}
  const applyBundleBuffer = async (buffer: Buffer, selection?: OnboardSecuritySelection): Promise<void> => {
    const bundle = await readBundle(buffer);
    const cfg = bundle.config;
    if (state.cfg && state.cfg.botAppId !== cfg.botAppId) {
      throw new OnboardConflict(
        `already configured for bot ${state.cfg.botAppId.slice(0, 8)} — use /api/reset first`,
      );
    }
    const prevDisplayName = state.cfg?.displayName;
    const wasUnconfigured = !state.cfg;
    if (!state.cfg && opts.rootDir) {
      // Onboarding boot: relocate into <root>/<botAppId> (acquires the lock).
      await rehomeOnboard(cfg, bundle.icon, selection);
    } else {
      await seedFreshOnboardSecurityFiles(opts.paths, selection);
      await writeBundle(opts.paths, bundle);
      if (state.cfg) Object.assign(state.cfg, cfg);
      else state.cfg = cfg;
      state.bundle?.orchestrator.setBotDisplayName(cfg.displayName);
      state.bundle?.testChatRegistry.setBotDisplayName(cfg.displayName);
      if (prevDisplayName && (prevDisplayName !== cfg.displayName || bundle.icon)) {
        await syncBotShortcutsIfPresent(
          prevDisplayName,
          { botAppId: cfg.botAppId, displayName: cfg.displayName, iconPngPath: opts.paths.botIconPath },
          opts.paths.dataDir,
        ).catch((err) => {
          blog.warn('shortcut sync after bundle import failed', { err: (err as Error).message });
        });
      }
      await initRuntime(state, opts);
      if (wasUnconfigured) {
        void runPrewarmCopilotCli(refreshCopilotAuthHealth);
      }
    }
    void connectIfReady(state, opts, app).catch((err) => {
      blog.warn('post-onboard connect failed', { err: (err as Error).message });
    });
    blog.info('bundle imported', { bot: cfg.botAppId.slice(0, 8) });
  };

  app.post('/api/onboard', upload.single('bundle'), async (req: Request, res: Response) => {
    const respondJson = wantsJson(req);
    try {
      if (!req.file) {
        if (respondJson) res.status(400).json({ ok: false, error: 'missing bundle' });
        else res.status(400).send('missing bundle');
        return;
      }
      const selection = await parseOnboardSecuritySelection((req.body ?? {}) as Record<string, unknown>);
      await applyBundleBuffer(req.file.buffer, selection);
      if (respondJson) res.json({ ok: true, status: snapshot(state, opts.port) });
      else res.redirect(303, '/');
    } catch (err) {
      if (err instanceof OnboardConflict) {
        if (respondJson) res.status(409).json({ ok: false, error: err.message });
        else res.status(409).send(err.message);
        return;
      }
      if (err instanceof BotLockError) {
        blog.warn('onboard blocked by running instance', { info: err.info });
        if (respondJson) res.status(409).json({ ok: false, error: err.message });
        else res.status(409).send(err.message);
        return;
      }
      blog.warn('onboard failed', { err: (err as Error).message });
      const msg = `onboard failed: ${(err as Error).message}`;
      if (respondJson) res.status(400).json({ ok: false, error: msg });
      else res.status(400).send(msg);
    }
  });

  /** Create this bot's shortcuts exactly once, ever.
   *
   *  Shortcuts and start-at-sign-in ship on by default, which is also how an
   *  existing install picks them up: the first boot after upgrading has no
   *  bootstrap marker, so the shortcuts appear without the user hunting through
   *  Settings. The marker is written whether or not creation succeeded, because
   *  it records that we have already had our one turn — afterwards a deleted
   *  shortcut stays deleted and only an explicit button press brings it back.
   */
  const bootstrapShortcutsOnce = async (): Promise<void> => {
    if (!state.cfg || !isWindows()) return;
    if (await readShortcutsBootstrapped(opts.paths)) return;
    try {
      await createBotShortcuts(
        {
          botAppId: state.cfg.botAppId,
          displayName: state.cfg.displayName,
          iconPngPath: opts.paths.botIconPath,
        },
        opts.paths.dataDir,
      );
    } catch (err) {
      blog.warn('shortcut bootstrap failed — Settings can still create them', {
        err: (err as Error).message,
      });
    }
    await markShortcutsBootstrapped(opts.paths).catch((err) => {
      blog.warn('shortcut bootstrap marker failed', { err: (err as Error).message });
    });
  };

  // ---- cloud onboarding -----------------------------------------------------
  // Available before any bot is configured, so these live in the always-on
  // route group rather than the lazily-registered agent API.

  app.get('/api/cloud-bots', async (_req: Request, res: Response) => {
    try {
      res.json({ ok: true, ...(await discoverBots()) });
    } catch (err) {
      const msg = (err as Error).message;
      blog.warn('cloud bot discovery failed', { err: msg });
      res.status(502).json({ ok: false, error: msg, bootstrapOverride: process.env[BOOTSTRAP_ENV] ?? null });
    }
  });

  app.post('/api/cloud-onboard', express.json(), async (req: Request, res: Response) => {
    const body = (req.body ?? {}) as {
      botAppId?: unknown;
      relayBaseUrl?: unknown;
      securityMode?: unknown;
      acknowledgeMessageChecksCost?: unknown;
      acknowledgeAllUpRisk?: unknown;
    };
    const botAppId = typeof body.botAppId === 'string' ? body.botAppId.trim() : '';
    const relayBaseUrl = typeof body.relayBaseUrl === 'string' ? body.relayBaseUrl.trim() : '';
    if (!botAppId || !relayBaseUrl) {
      res.status(400).json({ ok: false, error: 'botAppId and relayBaseUrl are required' });
      return;
    }
    try {
      const selection = await parseOnboardSecuritySelection(body);
      const buffer = await downloadBundle(relayBaseUrl, botAppId);
      await applyBundleBuffer(buffer, selection);
      await bootstrapShortcutsOnce();
      const shortcuts = shortcutStatus({ displayName: state.cfg?.displayName ?? botAppId });
      res.json({ ok: true, shortcuts, status: snapshot(state, opts.port) });
    } catch (err) {
      if (err instanceof BotLockError) {
        res.status(409).json({ ok: false, error: err.message });
        return;
      }
      const msg = (err as Error).message;
      blog.warn('cloud onboard failed', { bot: botAppId.slice(0, 8), err: msg });
      res.status(400).json({ ok: false, error: `cloud onboard failed: ${msg}` });
    }
  });

  // ---- desktop shortcut + start on login ------------------------------------

  app.get('/api/shortcuts', async (_req: Request, res: Response) => {
    const displayName = state.cfg?.displayName ?? 'Twin';
    res.json({
      ok: true,
      ...shortcutStatus({ displayName }),
      autoStart: state.cfg ? await readAutoStart(opts.paths) : false,
      bootstrapped: state.cfg ? await readShortcutsBootstrapped(opts.paths) : false,
    });
  });

  app.post('/api/shortcuts', async (_req: Request, res: Response) => {
    if (!state.cfg) {
      res.status(409).json({ ok: false, error: 'no bot configured yet' });
      return;
    }
    if (!isWindows()) {
      res.status(400).json({ ok: false, error: 'shortcuts are only supported on Windows' });
      return;
    }
    try {
      const created = await createBotShortcuts(
        {
          botAppId: state.cfg.botAppId,
          displayName: state.cfg.displayName,
          iconPngPath: opts.paths.botIconPath,
        },
        opts.paths.dataDir,
      );
      // An explicit press also consumes the one automatic attempt.
      await markShortcutsBootstrapped(opts.paths).catch(() => {});
      res.json({ ok: true, created: created.created });
    } catch (err) {
      const msg = (err as Error).message;
      blog.warn('shortcut creation failed', { err: msg });
      res.status(500).json({ ok: false, error: msg });
    }
  });

  app.post('/api/autostart', express.json(), async (req: Request, res: Response) => {
    if (!state.cfg) {
      res.status(409).json({ ok: false, error: 'no bot configured yet' });
      return;
    }
    const enabled = (req.body as { enabled?: unknown })?.enabled === true;
    try {
      await patchLocalOverridesAutoStart(opts.paths, enabled);
      res.json({ ok: true, autoStart: enabled, ...shortcutStatus({ displayName: state.cfg.displayName }) });
    } catch (err) {
      const msg = (err as Error).message;
      blog.warn('autostart toggle failed', { err: msg });
      res.status(500).json({ ok: false, error: msg });
    }
  });

  const resolveOnboardDataRoot = (): string => {
    if (opts.rootDir) return opts.rootDir;
    const envRoot = process.env.TWIN_DATA_ROOT?.trim();
    if (envRoot) return resolvePath(envRoot);
    const botId = state.cfg?.botAppId ?? active.botAppId;
    if (botId && basename(opts.paths.dataDir).toLowerCase() === botId.toLowerCase()) {
      return dirname(opts.paths.dataDir);
    }
    return resolveDataRoot();
  };

  app.post('/api/onboard-new-bot', adminActionRateLimit, async (req: Request, res: Response) => {
    const site = req.get('sec-fetch-site');
    if (site && site !== 'same-origin' && site !== 'none') {
      res.status(403).json({ error: 'OWNER_CONSOLE_ONLY', message: 'Onboard a new bot from its Console.' });
      return;
    }
    const dataRoot = resolveOnboardDataRoot();
    try {
      const launched = await (opts.launchOnboardNewBot
        ? opts.launchOnboardNewBot({ dataRoot })
        : triggerOnboardNewBot({ dataRoot }));
      blog.info('launched onboarding for a new bot', { dataRoot, pid: launched.pid });
      res.status(202).json({
        ok: true,
        pid: launched.pid,
        dataRoot,
        command: 'twin start --onboard',
      });
    } catch (err) {
      const message = (err as Error).message || String(err);
      blog.error('failed to launch new-bot onboarding', { dataRoot, err: message });
      res.status(500).json({ ok: false, error: message });
    }
  });

  app.post('/api/reconnect', async (req: Request, res: Response) => {
    const respondJson = wantsJson(req);
    clearBootConnectRetry(state);
    if (state.relay) { try { state.relay.stop(); } catch { /* ignore */ } }
    state.pkce?.invalidateRejectedToken?.();
    state.innerRelay = null;
    state.relay = null;
    state.relayConnected = false;
    state.relayConnecting = false;
    state.relayStarting = false;
    state.lastConnectError = null;
    if (respondJson) {
      // Kick off connect, then respond with fresh status. The connect is
      // async — the SPA polls /api/status afterwards to observe relayConnected.
      void connectIfReady(state, opts, app).catch((err) => {
        blog.warn('reconnect failed', { err: (err as Error).message });
      });
      res.json({ ok: true, status: snapshot(state, opts.port) });
    } else {
      res.redirect(303, '/');
      void connectIfReady(state, opts, app).catch((err) => {
        blog.warn('reconnect failed', { err: (err as Error).message });
      });
    }
  });

  app.post('/api/prepare-stop', async (req: Request, res: Response) => {
    const site = req.get('sec-fetch-site');
    if (site && site !== 'same-origin' && site !== 'none') {
      res.status(403).json({ error: 'OWNER_CONSOLE_ONLY' });
      return;
    }
    if (!req.is('application/json')) {
      res.status(415).json({ error: 'JSON_REQUIRED' });
      return;
    }
    if (req.body?.pid !== process.pid) {
      res.status(409).json({ error: 'STALE_PROCESS' });
      return;
    }
    restartPending = true;
    try {
      await closeRuntime();
      res.json({ ok: true, pid: process.pid });
    } catch (error) {
      keepStoppedOnRestartFailure(error);
      res.status(500).json({ error: restartError });
    }
  });

  app.post('/api/restart', (req: Request, res: Response) => {
    const site = req.get('sec-fetch-site');
    if (site && site !== 'same-origin' && site !== 'none') {
      res.status(403).json({ error: 'OWNER_CONSOLE_ONLY', message: 'Restart Twin from its Console.' });
      return;
    }
    if (!req.is('application/json')) {
      res.status(415).json({ error: 'JSON_REQUIRED' });
      return;
    }
    if (req.body?.confirmed !== true) {
      res.status(400).json({ error: 'CONFIRMATION_REQUIRED', message: 'Confirm the interruption before restarting Twin.' });
      return;
    }
    restartPending = true;
    restartError = null;
    const target = { dataDir: opts.paths.dataDir, port: opts.port };
    let launched = false;
    const launchRestart = (): void => {
      if (launched) return;
      launched = true;
      void (opts.requestRestart ? opts.requestRestart() : triggerSelfRestart(target)).catch(error => {
        if (keepStoppedOnRestartFailure(error)) return;
        restartPending = false;
        restartError = `Twin restart failed: ${(error as Error).message}`;
        blog.error('Twin restart failed', { ...target, error: error instanceof Error ? error.stack : String(error) });
      });
    };
    res.once('finish', launchRestart);
    res.once('close', () => { if (!res.writableFinished) launchRestart(); });
    blog.info('Twin restart queued', { ...target, pid: process.pid, botAppId: state.cfg?.botAppId });
    res.status(202).json({
      ok: true, restarting: true, previousPid: process.pid,
      botAppId: state.cfg?.botAppId ?? active.botAppId ?? null, cfgLoaded: !!state.cfg,
    });
  });

  app.post('/api/reset', adminActionRateLimit, async (req: Request, res: Response) => {
    const respondJson = wantsJson(req);
    restartPending = true;
    try {
      for (const path of [opts.paths.botIconPath, opts.paths.configPath]) {
        try { await fs.unlink(path); }
        catch (err) {
          if ((err as NodeJS.ErrnoException).code !== 'ENOENT') throw err;
        }
      }
    } catch (err) {
      restartPending = false;
      const message = `Forget failed: ${(err as Error).message}`;
      blog.error(message);
      if (respondJson) res.status(500).json({ ok: false, error: message });
      else res.status(500).type('text/plain').send(message);
      return;
    }
    const forgottenRelay = state.relay;
    clearInterval(state.inboundPayloadTimer);
    state.cfg = null;
    state.pkce = null;
    state.innerRelay = null;
    state.relay = null;
    state.signedInAs = null;
    state.relayConnected = false;
    state.relayConnecting = false;
    state.relayStarting = false;
    state.relayEverConnected = false;
    state.lastConnectError = null;
    state.latestTeamsAppVersion = null;
    state.acknowledgedTeamsAppVersion = null;
    state.dismissedTeamsAppVersion = null;
    state.teamsAppUpdateReason = null;
    state.connectAttempt = (state.connectAttempt ?? 0) + 1;
    const target = { dataDir: opts.paths.dataDir, port: opts.port };
    // The restart CLI stops this process, so do not launch it until the response is flushed.
    let restartLaunched = false;
    const launchRestart = (): void => {
      if (restartLaunched) return;
      restartLaunched = true;
      void triggerSelfRestart(target).catch((err) => {
        restartError = `Automatic restart failed: ${(err as Error).message}. Restart Twin manually before importing a bot.`;
        blog.error('Forget restart failed', { err: restartError });
        state.lastConnectError = restartError;
        try { forgottenRelay?.stop(); }
        catch (stopError) { blog.error('Forget disconnect failed', { err: (stopError as Error).message }); }
      });
    };
    res.once('finish', launchRestart);
    res.once('close', () => { if (!res.writableFinished) launchRestart(); });
    blog.info('Forget complete; client restart queued', target);
    if (res.destroyed) { launchRestart(); return; }
    if (respondJson) res.status(202).json({ ok: true, restarting: true, previousPid: process.pid, status: snapshot(state, opts.port) });
    else res.status(202).type('html').send(renderRestarting(process.pid, opts.port));
  });

  const updateStatusRateLimit = rateLimit({
    windowMs: 60_000,
    limit: 120,
    standardHeaders: true,
    legacyHeaders: false,
  });

  // Update availability for the web-UI "Update" button. `running` is this
  // process's bundle version; `promoted` is what the relay currently serves
  // (null when the relay is unreachable or no bot is configured). The button is
  // actionable only for a newer version in the selected channel, never an implicit downgrade.
  app.get('/api/update/status', updateStatusRateLimit, async (_req: Request, res: Response) => {
    const running = pkgVersion();
    const selfUpdateDisabled = isSelfUpdateDisabled();
    const relayUrl = selfUpdateDisabled ? null : (state.cfg?.relayUrl ?? null);
    const versions = relayUrl ? await fetchUpdateVersions(relayUrl, true).catch(error => {
      blog.warn('version catalog unavailable', { error: String(error) });
      return { stable: null, preview: null, errors: { stable: (error as Error).message, preview: (error as Error).message } };
    }) : { stable: null, preview: null, errors: {} };
    const stable = versions.stable;
    const automaticSettings = await Promise.all([readAutoUpdate(opts.paths), readAutoUpdateChannel(opts.paths)])
      .then(([enabled, channel]) => ({ enabled: selfUpdateDisabled ? false : enabled, channel, settingsError: null }))
      .catch(error => ({ enabled: false, channel: null, settingsError: (error as Error).message }));
    const promoted = stable && typeof stable === 'object' && 'version' in stable && typeof stable.version === 'string'
      ? stable.version : relayUrl && automaticSettings.channel === 'stable' ? await fetchPromotedVersion(relayUrl) : null;
    const selected = automaticSettings.channel ? versions[automaticSettings.channel] : null;
    const targetVersion = selected && typeof selected === 'object' && 'version' in selected && typeof selected.version === 'string'
      ? selected.version : automaticSettings.channel === 'stable' ? promoted : null;
    let updateAvailable = false;
    if (targetVersion != null) {
      try { updateAvailable = newerVersion(targetVersion, running); }
      catch (error) { blog.warn('invalid update version metadata', { targetVersion, running, error: String(error) }); }
    }
    const lastAutomaticResult = await fs.readFile(joinPath(opts.paths.dataDir, 'auto-update-result.json'), 'utf8')
      .then(text => JSON.parse(text))
      .catch(error => {
        if (error.code === 'ENOENT') return null;
        blog.error('automatic update result unreadable', { error: String(error) });
        return { ok: false, error: 'Automatic update result unreadable; inspect client logs' };
      });
    const relayConnected = typeof currentRelayConnected === 'function'
      ? currentRelayConnected(state)
      : Boolean(state.relayConnected);
    const uiMounted = Boolean(state.uiMounted);
    const liveError = (typeof restartError === 'string' && restartError) || state.lastConnectError || null;
    const ready = !!state.cfg && relayConnected && uiMounted && !liveError;
    const packageCurrent = !updateAvailable && targetVersion != null;
    const matchesRunning = !!lastAutomaticResult && typeof lastAutomaticResult === 'object'
      && lastAutomaticResult.version === running;
    const activationAt = typeof lastAutomaticResult?.at === 'number' ? lastAutomaticResult.at : null;
    const activation = matchesRunning && lastAutomaticResult.ok === false
      ? {
          status: ready ? 'recovered' : 'failed',
          version: running,
          at: activationAt,
          error: typeof lastAutomaticResult.error === 'string' ? lastAutomaticResult.error : 'Activation failed',
          liveError,
          ready,
          packageCurrent,
        }
      : matchesRunning && lastAutomaticResult.ok === true
        ? {
            status: ready ? 'succeeded' : 'degraded',
            version: running,
            at: activationAt,
            error: null,
            liveError,
            ready,
            packageCurrent,
          }
        : {
            status: ready ? 'ready' : 'not-ready',
            version: running,
            at: activationAt,
            error: null,
            liveError,
            ready,
            packageCurrent,
          };
    res.json({
      running,
      promoted,
      targetVersion,
      versions,
      updateAvailable,
      supported: hasCapability('update'),
      capabilities: agentCapabilities(),
      automatic: { ...autoUpdater.status, enabled: automaticSettings.enabled,
        channel: automaticSettings.channel, journalError,
        ...(selfUpdateDisabled ? { phase: 'disabled' as const, error: null, reason: SELF_UPDATE_DISABLED_REASON } : {}),
        ...(automaticSettings.settingsError ? { phase: 'error', error: automaticSettings.settingsError,
          reason: 'Automatic update settings are invalid' } : {}),
        logPath: joinPath(opts.paths.dataDir, 'auto-update-events.jsonl'),
        installerLogPath: joinPath(opts.paths.dataDir, 'auto-update.log') },
      activation,
      lastAutomaticResult,
      idleBlockers: typeof collectIdleBlockers === 'function' ? collectIdleBlockers() : [],
    });
  });

  app.get('/api/update/events', (_req: Request, res: Response) => {
    try { res.json({ events: readUpdateEvents(opts.paths.dataDir), error: journalError }); }
    catch (error) {
      blog.error('automatic update journal read failed', { error: String(error) });
      res.status(500).json({ error: (error as Error).message });
    }
  });
  app.post('/api/update/check', (_req: Request, res: Response) => {
    if (isSelfUpdateDisabled()) {
      res.status(409).json({ ok: false, error: 'SELF_UPDATE_DISABLED', message: SELF_UPDATE_DISABLED_REASON });
      return;
    }
    autoUpdater.record('checking', 'User requested a new metadata check');
    autoUpdater.refresh();
    res.status(202).json({ ok: true });
  });

  app.post('/api/update/automatic', async (req: Request, res: Response) => {
    if (!state.cfg) { res.status(409).json({ error: 'NO_CONFIG' }); return; }
    if (typeof req.body?.enabled !== 'boolean') { res.status(400).json({ error: 'enabled must be a boolean' }); return; }
    if (isSelfUpdateDisabled() && req.body.enabled) {
      res.status(409).json({ ok: false, error: 'SELF_UPDATE_DISABLED', message: SELF_UPDATE_DISABLED_REASON });
      return;
    }
    if (req.body.channel !== undefined && req.body.channel !== 'stable' && req.body.channel !== 'preview') {
      res.status(400).json({ error: 'channel must be stable or preview' }); return;
    }
    try {
      await patchLocalOverridesAutoUpdate(opts.paths, req.body.enabled, req.body.channel);
      const preview = await readAutoUpdateChannel(opts.paths) === 'preview';
      state.bundle?.orchestrator.setLocalHistoryDefault(preview);
      state.bundle?.orchestrator.setMainAgentTrackerDefault(preview);
      if (!isSelfUpdateDisabled()) {
        autoUpdater.record(req.body.enabled ? 'checking' : 'disabled',
          `Automatic updates ${req.body.enabled ? 'enabled' : 'disabled'}; channel ${await readAutoUpdateChannel(opts.paths)}`);
        autoUpdater.refresh();
      }
      res.json({ ok: true, enabled: req.body.enabled, channel: await readAutoUpdateChannel(opts.paths) });
    } catch (error) {
      blog.error('automatic update toggle failed', { error: String(error) });
      res.status(500).json({ error: (error as Error).message });
    }
  });

  // An explicit Console update may interrupt work, but uses the same verified
  // installation/reuse and exact-version restart as an automatic update.
  app.post('/api/update', async (req: Request, res: Response) => {
    const respondJson = wantsJson(req);
    if (isSelfUpdateDisabled()) {
      if (respondJson) res.status(409).json({ ok: false, error: 'SELF_UPDATE_DISABLED', message: SELF_UPDATE_DISABLED_REASON });
      else res.status(409).send(SELF_UPDATE_DISABLED_REASON);
      return;
    }
    if (!state.cfg) {
      const msg = 'no bot configured — nothing to update (finish onboarding first)';
      if (respondJson) res.status(409).json({ ok: false, error: msg });
      else res.status(409).send(msg);
      return;
    }
    let candidate: UpdateMetadata | null;
    try {
      candidate = await fetchUpdateCandidate(state.cfg.relayUrl, pkgVersion(), await readAutoUpdateChannel(opts.paths));
    } catch (error) {
      blog.error('manual update metadata check failed', { error: String(error) });
      res.status(502).json({ ok: false, error: 'Update metadata is unavailable or invalid; inspect client logs.' });
      return;
    }
    if (!candidate) {
      res.status(409).json({ ok: false, error: 'No newer compatible version in the selected channel.' });
      return;
    }
    blog.info('web-UI update requested — preparing verified package', {
      bot: state.cfg.botAppId.slice(0, 8),
      running: pkgVersion(),
    });
    autoUpdater.stop();
    const update = async (candidate: UpdateMetadata): Promise<void> => {
      try {
        const progress = (phase: UpdatePhase, reason: string): void =>
          autoUpdater.record(phase, reason, candidate.version);
        if (!opts.automaticUpdate) throw new Error(SELF_UPDATE_DISABLED_REASON);
        await opts.automaticUpdate.install(candidate, progress);
        const started = await opts.automaticUpdate.restart(candidate);
        if (!started) throw new Error('Update restart did not start');
      } catch (error) {
        if (keepStoppedOnRestartFailure(error, candidate.version)) return;
        blog.error('manual update failed', { error: String(error) });
        autoUpdater.record('error', String(error), candidate.version);
        autoUpdater.start();
      }
    };
    void update(candidate);
    const msg = `Installing verified version ${candidate.version}, then restarting this bot.`;
    if (respondJson) res.status(202).json({ ok: true, version: candidate.version, message: msg });
    else res.status(202).send(msg);
  });

  // ---- listen (port floats upward on EADDRINUSE) -----------------------

  const initialCfg = await readConfig(opts.paths);

  const onPortBusy = active.dataDir
    ? async (busyPort: number): Promise<void> => {
        const owner = await probePortOwner(busyPort, active.dataDir!, {
          expectedBotAppId: active.botAppId ?? initialCfg?.botAppId,
        });
        if (owner && owner.pid !== process.pid) {
          throw new BotLockError(owner);
        }
      }
    : undefined;

  let bound: { server: Server; port: number };
  try {
    bound = await listenWithFallback(app, opts.port, '127.0.0.1', 20, onPortBusy);
  } catch (err) {
    if (active.dataDir) clearRuntime(active.dataDir);
    throw err;
  }
  const httpServer: Server = bound.server;
  if (bound.port !== opts.port) {
    blog.info('preferred port busy — bound a fallback', { preferred: opts.port, bound: bound.port });
  }
  opts.port = bound.port;
  httpServer.on('error', (err: Error) => blog.error('http server error', { err: err.message }));
  blog.info('listening', { url: `http://127.0.0.1:${opts.port}` });

  // Record the actual bound port into the per-bot runtime lock (the lock itself
  // was acquired in index.ts before startServer). Skipped while onboarding.
  if (active.dataDir) {
    recordBoundPort(active.dataDir, opts.port, active.botAppId);
  }

  // Now that the port is known, load config + connect.
  state.cfg = initialCfg;
  if (state.cfg) {
    blog.info('config loaded', { bot: state.cfg.botAppId.slice(0, 8), owner: state.cfg.ownerUpn });
    active.dataDir = opts.paths.dataDir;
    active.botAppId = state.cfg.botAppId;
    // Register with this dataRoot's twin-daemon as soon as config & port are bound,
    // independent of Relay auth status so local machine management works even offline.
    attachBotDaemonIfNeeded(state, opts);
    await initRuntime(state, opts);
    // One-time for installs that predate shortcuts. Fire-and-forget: it spawns
    // PowerShell and must never delay the relay connection.
    void bootstrapShortcutsOnce();
    startBootAutoConnect(state, opts, app);
    // Pre-warm the Copilot CLI subprocess so the FIRST conversation turn
    // doesn't pay the cold-start cost (CLI spawn + handshake, ~seconds).
    // The client is process-wide and conversation-agnostic, so we can start
    // it eagerly here. Fire-and-forget + non-fatal: a warm-up failure must
    // never block boot (the per-turn path retries via getOrCreateCopilotClient).
    void runPrewarmCopilotCli(refreshCopilotAuthHealth);
  } else if (opts.onboarding) {
    blog.info('onboarding mode; waiting for a bundle upload or data-dir import');
  } else {
    blog.info('no config; waiting for /onboard');
  }

  // Release the runtime lock on shutdown so a restart isn't blocked by a stale
  // "already running" record. Owns SIGINT/SIGTERM for the `start` lifecycle.
  let shuttingDown = false;
  if (isSelfUpdateDisabled()) {
    autoUpdater.status.phase = 'disabled';
    autoUpdater.status.reason = SELF_UPDATE_DISABLED_REASON;
  } else {
    autoUpdater.start();
  }
  const releaseLock = (): void => {
    if (active.dataDir) clearRuntime(active.dataDir);
  };
  const shutdown = (sig: string): void => {
    if (shuttingDown) return;
    shuttingDown = true;
    autoUpdater.stop();
    blog.info(`[boot] ${sig} — shutting down`);
    void closeRuntime().then(async () => {
      await flushLogs();
      process.exit(0);
    }, async error => {
      blog.error('shutdown cleanup failed', { pid: process.pid, error: String(error) });
      await flushLogs();
      process.exit(1);
    });
  };
  process.once('SIGINT', () => shutdown('SIGINT'));
  process.once('SIGTERM', () => shutdown('SIGTERM'));
  process.once('exit', releaseLock);

  function keepStoppedOnRestartFailure(error: unknown, version?: string): boolean {
    if (!runtimeClosing) return false;
    autoRestarting = false;
    restartPending = true;
    restartError ??= `Runtime stop/restart failed: ${String(error)}. This process cannot resume work after cleanup started. `
      + `To recover, run twin restart --data "${opts.paths.dataDir}" --force; forced termination may leave SDK occupancy markers.`;
    state.lastConnectError = restartError;
    autoUpdater.stop();
    autoUpdater.status.phase = 'error';
    autoUpdater.status.error = restartError;
    autoUpdater.status.reason = restartError;
    autoUpdater.record('error', restartError, version);
    blog.error('restart failed after runtime cleanup started; process remains fenced', { pid: process.pid, error: restartError });
    return true;
  }

  function closeRuntime(): Promise<void> {
    return runtimeClosing ??= (async () => {
      state.closing = true;
      state.connectAttempt = (state.connectAttempt ?? 0) + 1;
      if (state.bootConnectRetryTimer) {
        clearTimeout(state.bootConnectRetryTimer);
        state.bootConnectRetryTimer = null;
      }
      clearInterval(state.inboundPayloadTimer);
      restartError = null;
      autoUpdater.stop();
      let mainCleanupError: unknown;
      state.relay?.stop();
      state.relayConnected = false;
      state.relayConnecting = false;
      state.relayStarting = false;
      try { state.wakeDetector?.stop(); } catch { /* ignore */ }
      state.bundle?.inactiveConversations.stop();
      await state.channelMetadata?.close();
      try { state.bundle?.scheduleScanner.stop(); } catch { /* ignore */ }
      try { state.bundle?.workingHoursScanner.stop(); } catch { /* ignore */ }
      state.bundle?.raiDailyDigest.stop();
      try { state.bundle?.sseBroker.closeAll(); } catch { /* ignore */ }
      try { state.bundle?.testChatRegistry.shutdownAll(); } catch { /* ignore */ }
      try { await state.bundle?.orchestrator.shutdown(); }
      catch (error) {
        mainCleanupError = error;
        blog.error('main-session shutdown failed', { err: String(error) });
      }
      try { await disposeCopilotClient(true); }
      catch (error) {
        mainCleanupError ??= error;
        blog.error('Copilot runtime shutdown failed', { err: String(error) });
      }
      try { await state.bundle?.sdkEventLog.close(); }
      catch (error) { blog.error('SDK event log shutdown failed', { err: String(error) }); }
      try { await state.daemonSession?.unregister(); state.daemonSession = null; } catch { /* ignore */ }
      try { state.relay?.stop(); } catch { /* ignore */ }
      try { state.bundle?.db.close(); } catch { /* ignore */ }
      if (mainCleanupError) throw mainCleanupError;
      blog.info('runtime stop preparation complete', { pid: process.pid, version: pkgVersion() });
      await flushLogs();
    })();
  }

  return {
    port: opts.port,
    close: async () => {
      try { await closeRuntime(); }
      finally {
        releaseLock();
        await new Promise<void>((resolve) => httpServer.close(() => resolve()));
        await flushLogs();
      }
    },
  };
}

async function initRuntime(state: RuntimeState, opts: ServerOptions): Promise<void> {
  await state.channelMetadata?.close();
  state.channelMetadata = null;
  if (!state.cfg) return;
  if (!state.inboundPayloadTimer && !state.closing) {
    const { dataDir } = opts.paths;
    const prune = () => pruneInboundPayloads(dataDir);
    state.inboundPayloadTimer = setInterval(prune, SDK_EVENT_LOG_LIMITS.pruneIntervalMs).unref();
    await prune();
  }
  const teamsAppOverrides = await readLocalOverrides(opts.paths);
  state.acknowledgedTeamsAppVersion = teamsAppOverrides?.acknowledgedTeamsAppVersion ?? null;
  state.dismissedTeamsAppVersion = teamsAppOverrides?.dismissedTeamsAppVersion ?? null;
  if (opts.tokenSourceFactory) {
    requireLoopbackRelay(state.cfg);
    state.pkce = opts.tokenSourceFactory(state.cfg);
    return;
  }
  const useAzCliFallback = process.env.TWIN_USE_AZ_CLI === '1' || process.env.TWIN_USE_AZ_CLI === 'true';
  const az = useAzCliFallback ? new AzCliTokenSource({
    scope: state.cfg.aadScope,
    tenantId: state.cfg.aadTenantId,
    expectedOid: state.cfg.ownerOid,
    expectedUpn: state.cfg.ownerUpn,
  }) : null;
  // Default to native MSAL (Windows WAM / cross-platform loopback PKCE with
  // OS-encrypted persistent cache & silent auto-renewal). End users never need
  // Azure CLI (`az login`).
  const broker = new BrokerTokenSource({
    relayUrl: state.cfg.relayPublicBaseUrl,
    botAppId: state.cfg.botAppId,
    tenantId: state.cfg.aadTenantId,
    clientId: state.cfg.aadAudience.replace(/^api:\/\//, ''),
    expectedOid: state.cfg.ownerOid,
    expectedUpn: state.cfg.ownerUpn,
    cacheDir: opts.paths.dataDir,
  });
  state.pkce = new ChainedTokenSource(broker, az);
  state.signedInAs = state.cfg.ownerUpn;
  blog.info('auth: native MSAL source ready', {
    primary: 'MSAL (WAM/PKCE + persistent cache)',
    fallback: az ? 'az-cli (opt-in)' : 'none',
  });
}

/**
 * Pre-warm the shared Copilot CLI subprocess at boot so the first
 * conversation turn doesn't pay the cold-start (spawn + handshake) cost.
 * Process-wide and conversation-agnostic; safe to call once at startup.
 * Non-fatal: any failure is logged and swallowed — the per-turn path will
 * retry via getOrCreateCopilotClient().
 */
async function prewarmCopilotCli(onReady?: () => Promise<void>): Promise<void> {
  const startedAt = Date.now();
  try {
    await getOrCreateCopilotClient();
    blog.info('[prewarm] copilot CLI ready', { elapsedMs: Date.now() - startedAt });
    await onReady?.();
  } catch (err) {
    blog.warn('[prewarm] copilot CLI warm-up failed (non-fatal)', {
      elapsedMs: Date.now() - startedAt,
      err: (err as Error).message,
    });
  }
}

export async function resolveAdaptiveCardViewResponse(
  orchestrator: Pick<Orchestrator, 'resolveAdaptiveCardView'>, activity: unknown,
): Promise<{ status: number; body?: Record<string, unknown> }> {
  try {
    const value = await orchestrator.resolveAdaptiveCardView(activity);
    return { status: 200, body: { statusCode: 200, type: 'application/vnd.microsoft.card.adaptive', value } };
  } catch (error) {
    const act = activity as {
      conversation?: { id?: unknown };
      replyToId?: unknown;
      value?: { action?: { verb?: unknown; data?: { draftId?: unknown } } };
    } | undefined;
    blog.warn('adaptive card view refused', {
      conversationId: typeof act?.conversation?.id === 'string' ? act.conversation.id : undefined,
      replyToId: typeof act?.replyToId === 'string' ? act.replyToId : undefined,
      verb: typeof act?.value?.action?.verb === 'string' ? act.value.action.verb : undefined,
      error: error instanceof Error ? error.stack : String(error),
    });
    return { status: 400 };
  }
}

const DEFAULT_BOOT_CONNECT_RETRY_DELAYS_MS = [2_000, 5_000, 10_000, 20_000, 30_000];
const DEFAULT_BOOT_CONNECT_RETRY_JITTER_RATIO = 0.15;

function clearBootConnectRetry(state: RuntimeState): void {
  if (state.bootConnectRetryTimer) {
    clearTimeout(state.bootConnectRetryTimer);
    state.bootConnectRetryTimer = null;
  }
}

function startBootAutoConnect(
  state: RuntimeState,
  opts: ServerOptions,
  app: Express,
  retryIndex = 0,
): void {
  if (state.closing || state.relay || !state.cfg || !state.pkce) return;
  const expectedAttempt = (state.connectAttempt ?? 0) + 1;
  void connectIfReady(state, opts, app).catch((err) => {
    blog.warn('auto-connect failed', {
      err: formatAuthFailure(err),
      retryAttempt: retryIndex,
    });
    if (err instanceof InteractiveSignInRequired) return;
    if (state.closing || state.relay || !state.cfg || !state.pkce) return;
    if (state.connectAttempt !== expectedAttempt) return;

    const delays = opts.bootConnectRetry?.delaysMs ?? DEFAULT_BOOT_CONNECT_RETRY_DELAYS_MS;
    if (retryIndex >= delays.length) {
      blog.warn('auto-connect retries exhausted; staying disconnected until manual reconnect', {
        attempts: retryIndex + 1,
        lastConnectError: state.lastConnectError,
      });
      return;
    }

    const baseDelayMs = Math.max(0, delays[retryIndex]);
    const jitterRatio = opts.bootConnectRetry?.jitterRatio ?? DEFAULT_BOOT_CONNECT_RETRY_JITTER_RATIO;
    const jitterMs = jitterRatio > 0 ? Math.floor(Math.random() * baseDelayMs * jitterRatio) : 0;
    const delayMs = baseDelayMs + jitterMs;

    clearBootConnectRetry(state);
    blog.info('scheduling boot auto-connect retry', {
      nextRetry: retryIndex + 1,
      maxRetries: delays.length,
      delayMs,
    });
    const timer = setTimeout(() => {
      if (state.bootConnectRetryTimer === timer) {
        state.bootConnectRetryTimer = null;
      }
      if (state.closing || state.relay || state.connectAttempt !== expectedAttempt || !state.cfg || !state.pkce) {
        return;
      }
      startBootAutoConnect(state, opts, app, retryIndex + 1);
    }, delayMs);
    timer.unref();
    state.bootConnectRetryTimer = timer;
  });
}

async function connectIfReady(state: RuntimeState, opts: ServerOptions, app: Express): Promise<void> {
  clearBootConnectRetry(state);
  if (state.closing || !state.cfg || !state.pkce) return;
  if (state.relay) return; // already connecting/connected

  const attempt = (state.connectAttempt ?? 0) + 1;
  state.connectAttempt = attempt;
  state.lastConnectError = null;
  state.relayConnecting = true;
  state.relayStarting = !state.relayEverConnected;
  let bundle: OrchestratorBundle;
  let pendingStartupWarmup = false;
  try {
    try {
      const token = await state.pkce.getToken();
      if (state.closing || state.connectAttempt !== attempt) return;
      state.signedInAs = token.upn ?? state.cfg.ownerUpn;
    } catch (err) {
      if (state.closing || state.connectAttempt !== attempt) return;
      const reason = formatAuthFailure(err);
      state.relayConnected = false;
      state.signedInAs = null;
      if (err instanceof InteractiveSignInRequired) {
        state.lastConnectError = `sign-in required: ${reason}`;
        blog.warn('auto-connect deferred: needs interactive sign-in', { err: reason });
        return;
      }
      state.lastConnectError =
        `Pre-Relay authentication failed: ${reason}. Click Sign in or run \`twin auth login\`, then reconnect.`;
      blog.warn('pre-relay authentication failed', { err: reason });
      throw err;
    }

    // Build orchestrator first so we have a stable handle for the onActivity
    // closure. Activities arrive only after relay.connect() resolves, by which
    // point the bundle is wired.
    let createdAdapter: TwinRelayClient | null = null;
    try {
      if (!state.bundle) {
        const built = await buildOrchestratorBundle(state, opts);
        if (state.closing || state.connectAttempt !== attempt || state.relay) {
          try { await built.orchestrator.shutdown(); } catch { /* ignore */ }
          try { await built.sdkEventLog.close(); } catch { /* ignore */ }
          try { built.db.close(); } catch { /* ignore */ }
          return;
        }
        state.bundle = built;
        opts.onLocalOrchestratorReady?.(state.bundle.orchestrator);
      }
      if (state.closing || state.connectAttempt !== attempt || state.relay) return;
      bundle = state.bundle;

    const adapter = (opts.relayClientFactory ?? createRelayClient)({
    activityReceipts: bundle.activityReceipts,
    relayUrl: state.cfg.relayUrl,
    botAppId: state.cfg.botAppId,
    pkce: state.pkce,
    onSocketReady: (sock) => {
      sock.on('feedbackView', async (activity: unknown, ack: (result: { status: number; body?: Record<string, unknown> }) => void) => {
        if (typeof ack !== 'function') return;
        ack(await resolveAdaptiveCardViewResponse(bundle.orchestrator, activity));
      });
      sock.on('teamsCommand', async (request: unknown, ack: (result: TeamsCommandReply) => void) => {
        if (typeof ack !== 'function') return;
        state.inboundActivities++;
        try {
          const result = await bundle.commands.handle(request);
          blog.info('Teams command completed', { ok: result.ok });
          ack(result);
        } catch (error) {
          blog.error('Teams command failed', { error: error instanceof Error ? error.stack : String(error) });
          ack({ ok: false, text: 'Twin could not complete the command. Check client diagnostics before retrying.' });
        } finally { state.inboundActivities--; }
      });
    },
    onActivity: async (payload) => {
      state.inboundActivities++;
      try {
        state.channelMetadata?.observe(payload.activity);
        const act = payload.activity as { type?: string; id?: string; text?: string } | undefined;
        blog.info('inbound activity', {
          id: payload.id,
          actType: act?.type,
          actId: act?.id,
          textLen: act?.text?.length ?? 0,
        });
        await handleActivity(payload, bundle, state.cfg?.ownerOid, {
          relay: state.relay,
        });
      } catch (err) {
        blog.error('activity handler threw', { err: (err as Error).message });
        throw err;
      } finally { state.inboundActivities--; }
    },
    onPeerDeliveryAccepted: (event) => {
      bundle.orchestrator.handlePeerDeliveryAccepted(event);
    },
    onPeerDeliveryFailed: (event) => {
      bundle.orchestrator.handlePeerDeliveryFailed(event);
    },
    onPeerMessage: async (message) => {
      const startedAtMs = Date.now();
      const logContext = {
        peerMessageId: message.messageId,
        requestId: message.requestId ?? message.messageId,
        correlationId: message.contextId,
        replyTo: message.replyTo,
        ...(message.teamsMessageId ? { teamsMessageId: message.teamsMessageId } : {}),
        conversationId: message.conversationId,
        senderBotId: message.senderBotId,
        targetBotId: message.targetBotId,
      };
      blog.info('inbound peer message', {
        event: 'peer.runtime.admission.started',
        ...logContext,
      });
      try {
        await bundle.orchestrator.handlePeerMessage(message);
        blog.info('inbound peer message processed', {
          event: 'peer.runtime.admission.succeeded',
          ...logContext,
          backendState: 'processed',
          latencyMs: Date.now() - startedAtMs,
        });
      } catch (error) {
        blog.error('inbound peer message rejected', {
          event: 'peer.runtime.admission.failed',
          ...logContext,
          decision: 'deny',
          latencyMs: Date.now() - startedAtMs,
          errorClass: error instanceof Error ? error.name : 'UnknownError',
          errorMessage: error instanceof Error ? error.message : String(error),
          ...(error instanceof Error && error.stack
            ? { errorStack: error.stack.slice(0, 8_192) }
            : {}),
        });
        throw error;
      }
    },
    onPeerTask: async (task) => {
      const startedAtMs = Date.now();
      blog.info('inbound peer task', {
        event: 'peer.task.runtime-admission.started',
        taskId: task.taskId,
        centralTaskId: task.centralTaskId,
        messageId: task.messageId,
        requestId: task.requestId,
        correlationId: task.contextId,
        conversationId: task.conversationId,
        senderBotId: task.senderBotId,
        targetBotId: task.targetBotId,
      });
      await bundle.orchestrator.handlePeerTask(task);
      blog.info('inbound peer task admitted', {
        event: 'peer.task.runtime-admission.succeeded',
        taskId: task.taskId,
        centralTaskId: task.centralTaskId,
        requestId: task.requestId,
        correlationId: task.contextId,
        latencyMs: Date.now() - startedAtMs,
      });
    },
    hasPeerTask: (taskId) => bundle.orchestrator.hasPeerTask(taskId),
    onPeerTaskCancel: (taskId, conversationId) =>
      bundle.orchestrator.cancelPeerTask(taskId, conversationId),
    // Active relay state propagation. Every (re)connect or disconnect at the
    // inner socket.io level lands here — keeps state.relayConnected fresh
    // for the SPA's /api/status poll, and produces a clear state-change
    // line in the file log for post-mortems.
    onConnected: () => {
      const prev = state.relayConnected;
      state.relayConnected = true;
      state.relayEverConnected = true;
      state.relayStarting = false;
      state.lastConnectError = null;
      blog.info('relay state -> connected', { prev, now: true });
      void bundle.workingHoursScanner.triggerScan('reconnect');
      bundle.scheduleScanner.onRelayConnected();
      bundle.orchestrator.publishRelayActivity(true);
      void bundle.orchestrator.reconcileMainAgentCards();
      void state.copilotAuthController?.flushPendingAlert();
      void (async () => {
        let warmupExecuted = false;
        try {
          const result = await adapter.getPeerNetworkEligibility();
          if (state.relay !== adapter) return;
          if (!result.ok || typeof result.eligible !== 'boolean') {
            throw new Error(result.error?.message ?? 'Relay did not return Peer Network eligibility');
          }
          if (!adapter.isConnected()) return;
          const enabled = await initializeTwinPeerNetwork(opts.paths, result.eligible);
          await bundle.orchestrator.setTwinPeerNetworkEnabled(enabled);
          bundle.orchestrator.setTwinPeerNetworkEligible(result.eligible);
          blog.info('Peer Network eligibility loaded', { eligible: result.eligible, enabled });
          // Peer workers cannot warm before the relay has admitted this bot.
          if (enabled && bundle.orchestrator.getTwinPeerV2Enabled()) {
            warmupExecuted = true;
            pendingStartupWarmup = false;
            try { await bundle.orchestrator.warmRecentSessions(); }
            catch (error) {
              blog.error('Peer session warmup failed after eligibility', { err: error instanceof Error ? error.stack : String(error) });
            }
          }
        } catch (error: unknown) {
          if (state.relay !== adapter) return;
          bundle.orchestrator.setTwinPeerNetworkEligible(false);
          blog.warn('Peer Network eligibility failed', {
            err: error instanceof Error ? error.stack : String(error),
          });
          try {
            await bundle.orchestrator.setTwinPeerNetworkEnabled(false);
          } catch (disableErr: unknown) {
            blog.error('Peer Network disable failed', {
              err: disableErr instanceof Error ? disableErr.stack : String(disableErr),
            });
          }
        } finally {
          if (!warmupExecuted && pendingStartupWarmup && state.relay === adapter && adapter.isConnected() && !state.closing) {
            pendingStartupWarmup = false;
            try { await bundle.orchestrator.warmRecentSessions(); }
            catch (error) {
              blog.error('deferred startup session warmup failed after relay connect', {
                err: error instanceof Error ? error.stack : String(error),
              });
            }
          }
        }
      })();
    },
    onRelayCapabilities: (caps) => {
      if (state.relay !== adapter || !state.relayConnected || caps.length === 0) return;
      void bundle.orchestrator.reconcileMainAgentCards();
    },
    onDisconnected: (reason) => {
      const prev = state.relayConnected;
      state.relayConnected = false;
      blog.warn('relay state -> disconnected', { prev, now: false, reason });
    },
    onKick: (reason) => {
      blog.error('relay kicked us', { reason });
      state.relayConnected = false;
      state.lastConnectError = `kicked: ${reason}`;
    },
    // Relay pushed a control command (portal "Update" button). The relay only
    // forwards this for the bot's OWNER (portal enforces ownership), so we act
    // on it directly: fire the detached `twin update && twin restart` chain for
    // THIS instance and let it tear us down. The ack was already sent by the
    // inner client before this fires.
    onCommand: (payload) => {
      if (payload.command !== 'update') {
        blog.warn('relay command ignored (unknown)', { command: String(payload.command) });
        return;
      }
      blog.warn('relay command: update ignored in source-only TwinX', {
        requestId: payload.requestId,
        bot: state.cfg?.botAppId?.slice(0, 8),
      });
    },
    onBotProfile: async (profile) => {
      await applyBotProfileSync(state, opts.paths, profile);
    },
    onSignInRequired: (reason) => {
      blog.warn('relay signin-required', { reason });
      state.relayConnected = false;
      state.signedInAs = null;
      state.lastConnectError = `sign-in required: ${reason}`;
    },
  });
  createdAdapter = adapter;
  state.relay = adapter;
  // onConnected/onDisconnected (above) keep state.relayConnected in sync
  // with the underlying socket.io reconnect loop. We also live-read via
  // `currentRelayConnected(state)` in all status endpoints as a belt-and-
  // braces guard (e.g. if the inner client started a reconnect AFTER
  // start() returned with connectedOnce=false on a cold-start relay).

  // Wire orchestrator to use the adapter for outbound sends.
  (bundle.orchestrator as unknown as { opts: { relay: TwinRelayClient } }).opts.relay = adapter;

  // Mount UI routes onto the same Express app (idempotent guard inside).
  const abortIfSuperseded = (): boolean => {
    if (!state.closing && state.connectAttempt === attempt) return false;
    try { adapter.stop(); } catch { /* ignore */ }
    if (state.relay === adapter) state.relay = null;
    return true;
  };
  await mountTwinUi(app, opts, state, bundle);
  if (abortIfSuperseded()) return;

  // SDK transcript orphan repair runs lazily per session in
  // ConversationWorker.ensureSession() immediately before client.resumeSession(),
  // avoiding a full-history disk scan that blocks adapter.start() on startup.
  try {
    await surveyOwnedSdkSessions(bundle, state.cfg!.botAppId);
  } catch (err) {
    blog.error('surveyOwnedSdkSessions failed', { err: (err as Error).message });
  }
  if (abortIfSuperseded()) return;
  // A restart is a hard message boundary: cancel queue leftovers, never replay.
  try {
    await bundle.orchestrator.cancelLeftoverQueueOnBoot();
  } catch (err) {
    blog.error('cancelLeftoverQueueOnBoot failed', { err: (err as Error).message });
  }
  if (abortIfSuperseded()) return;
  try {
    bundle.orchestrator.reconcileWorkingHoursOnBoot();
  } catch (err) {
    blog.error('reconcileWorkingHoursOnBoot failed', { err: (err as Error).message });
  }
  if (abortIfSuperseded()) return;

  state.wakeDetector?.start();
  bundle.scheduleScanner.start();
  bundle.workingHoursScanner.start();
  bundle.inactiveConversations.start();
  bundle.raiDailyDigest.start();
  bundle.orchestrator.startIdleWorkerEviction();
  bundle.orchestrator.startRelayMetricsPublishing(30_000, opts.paths.dataDir);
  bundle.orchestrator.publishRelayActivity(true);

    await adapter.start();
    if (abortIfSuperseded()) return;
    const liveAfterStart = adapter.isConnected();
    blog.info('connectIfReady done', {
      relayConnected: state.relayConnected,
      liveAfterStart,
      note: liveAfterStart ? 'online' : 'socket.io will keep retrying — see [relay] reconnect_* lines',
    });
    state.relayConnected = liveAfterStart;
    if (liveAfterStart) {
      state.relayEverConnected = true;
      state.lastConnectError = null;
    }
    // Ensure daemon attachment (also covers post-onboarding config activation).
    attachBotDaemonIfNeeded(state, opts);
  } catch (err) {
    if (createdAdapter && state.relay === createdAdapter) {
      try { createdAdapter.stop(); } catch { /* ignore */ }
      state.relay = null;
    }
    if (state.connectAttempt === attempt) {
      state.relayConnected = false;
      state.lastConnectError = `Runtime initialization failed before Relay connect: ${formatAuthFailure(err)}`;
    }
    throw err;
  }
  } finally {
    if (state.connectAttempt === attempt) {
      state.relayConnecting = false;
      state.relayStarting = false;
    }
  }

  if (state.closing || state.connectAttempt !== attempt) return;
  if (state.relayConnected) {
    try {
      await bundle.orchestrator.warmRecentSessions();
    } catch (err) {
      blog.error('warmRecentSessions failed', {
        err: (err as Error).stack ?? String(err),
      });
    }
  } else {
    pendingStartupWarmup = true;
    blog.info('deferring startup session warmup until relay connects', {
      relayConnected: false,
    });
  }
  if (state.closing || state.connectAttempt !== attempt) return;
  try {
    await bundle.orchestrator.reconcileInterruptedDiagnostics();
  } catch (err) {
    blog.error('reconcileInterruptedDiagnostics failed', {
      err: (err as Error).stack ?? String(err),
    });
  }
  if (state.closing || state.connectAttempt !== attempt) return;
  if (state.relayConnected) {
    void bundle.orchestrator.reconcileMainAgentCards();
    void state.copilotAuthController?.flushPendingAlert();
  }

  try {
    const t = await state.pkce.getToken();
    if (state.closing || state.connectAttempt !== attempt) return;
    state.signedInAs = t.upn ?? state.cfg.ownerUpn;
  } catch {
    if (state.closing || state.connectAttempt !== attempt) return;
    state.signedInAs ??= state.cfg.ownerUpn;
  }
}

function resolveDaemonDataRootForBot(opts: Pick<ServerOptions, 'rootDir' | 'paths'>, botAppId?: string | null): string {
  if (opts.rootDir) return opts.rootDir;
  if (botAppId && basename(opts.paths.dataDir).toLowerCase() === botAppId.trim().toLowerCase()) {
    return dirname(opts.paths.dataDir);
  }
  return opts.paths.dataDir;
}

function attachBotDaemonIfNeeded(state: RuntimeState, opts: ServerOptions): void {
  if (!state.cfg || state.daemonSession || state.closing) return;
  const dtPort = opts.port;
  const dtBot = state.cfg.botAppId;
  const dtDisplayName = state.cfg.displayName;
  const dtOwnerOid = state.cfg.ownerOid;
  const dtOwnerUpn = state.cfg.ownerUpn;
  const dtDataDir = opts.paths.dataDir;
  const dtDataRoot = resolveDaemonDataRootForBot(opts, dtBot);

  let detached = false;
  state.daemonSession = {
    handle: null,
    unregister: async () => { detached = true; },
  };

  void (async () => {
    const client = opts.daemonClient !== undefined
      ? opts.daemonClient
      : await ensureDaemonRunning(dtDataRoot);
    if (detached || state.closing) return;
    if (!client) {
      state.daemonSession = null;
      return;
    }
    state.daemonClient = client;
    const session = await attachBotToDaemon({
      client,
      botAppId: dtBot,
      displayName: dtDisplayName,
      ownerOid: dtOwnerOid,
      ownerUpn: dtOwnerUpn,
      dataDir: dtDataDir,
      port: dtPort,
      version: pkgVersion(),
      devTunnelEnabled: false,
      onUrl: () => {},
    });
    if (detached || state.closing) {
      await session.unregister();
      return;
    }
    state.daemonSession = session;
  })().catch((err) => {
    state.daemonSession = null;
    blog.warn('daemon attach failed', { err: (err as Error).message });
  });
}

// ---------------------------------------------------------------------------
// Data-dir import (migration helper)
// ---------------------------------------------------------------------------

/** Files that make up a bot's persistent state (everything except logs/locks). */
const BOT_STATE_FILES = [
  'config.json',
  'bot-icon.png',
  'twin.db',
  'twin.db-wal',
  'twin.db-shm',
  'token-cache.json',
  'local-overrides.json',
  'bot-persona.md',
  'custom-main-prompt.md',
] as const;

function readBotConfigFile(dir: string): { botAppId: string; displayName: string } | null {
  try {
    const safeDir = resolveLocalPath(dir);
    const configPath = safeDir ? resolveSafeChild(safeDir, 'config.json') : null;
    if (!configPath) return null;
    const cfg = JSON.parse(readFileSync(configPath, 'utf8')) as {
      botAppId?: string;
      displayName?: string;
    };
    if (cfg && typeof cfg.botAppId === 'string' && cfg.botAppId.length > 0) {
      return { botAppId: cfg.botAppId, displayName: cfg.displayName ?? '' };
    }
  } catch {
    /* not a bot dir */
  }
  return null;
}

/** Treat `source` as a single bot dir if it holds a config.json, else scan it. */
async function discoverImportableBots(source: string): Promise<BotEntry[]> {
  const self = readBotConfigFile(source);
  if (self) {
    return [{ botAppId: self.botAppId, displayName: self.displayName, dataDir: source, dirName: source }];
  }
  return scanBots(source);
}

/** State files copied verbatim (db handled separately via a consistent backup). */
const DB_FILES = new Set(['twin.db', 'twin.db-wal', 'twin.db-shm']);

/**
 * Copy a bot's state files from `srcDir` into `targetDir`, then integrity-check
 * the copied sqlite db. Returns the imported bot's config. Never copies
 * runtime.json (a stale lock) or logs.
 *
 * The sqlite db is copied with better-sqlite3's online backup API rather than a
 * raw file copy: backup integrates the WAL into a single self-contained file and
 * produces a transaction-consistent snapshot even if the source is still being
 * written (the `getLiveOwner` guard only catches sources with a runtime.json,
 * so legacy dirs can slip through). The `-wal`/`-shm` sidecars are intentionally
 * NOT copied — the backup already folds them in.
 */
async function copyBotDir(srcDir: string, targetDir: string): Promise<AgentConfig> {
  await fs.mkdir(targetDir, { recursive: true });
  for (const name of BOT_STATE_FILES) {
    if (DB_FILES.has(name)) continue;
    const from = resolvePath(srcDir, name);
    if (!existsSync(from)) continue;
    await fs.copyFile(from, resolvePath(targetDir, name));
  }
  const srcDbPath = resolvePath(srcDir, 'twin.db');
  if (existsSync(srcDbPath)) {
    const targetDbPath = resolvePath(targetDir, 'twin.db');
    const src = openDbReadonly(srcDbPath);
    try {
      await src.backup(targetDbPath);
    } finally {
      src.close();
    }
    const db = openDb(targetDbPath);
    try {
      const check = db.pragma('quick_check', { simple: true });
      if (check !== 'ok') throw new Error(`copied db failed integrity check: ${String(check)}`);
    } finally {
      db.close();
    }
  }
  const raw = await fs.readFile(resolvePath(targetDir, 'config.json'), 'utf8');
  return JSON.parse(raw) as AgentConfig;
}

async function buildOrchestratorBundle(state: RuntimeState, opts: ServerOptions): Promise<OrchestratorBundle> {
  const cfg = state.cfg!;
  const isNewDb = !existsSync(opts.paths.dbPath);
  const db = openDb(opts.paths.dbPath);
  const migration = migrateDb(db);
  if (migration.applied.length > 0) {
    blog.info('db migration applied', {
      from: migration.fromVersion,
      to: migration.toVersion,
      applied: migration.applied,
    });
  }

  const conversations = new ConversationsRepo(db, cfg.channelAgentDefaults);
  const preview = await readAutoUpdateChannel(opts.paths) === 'preview';
  await restorePersonalChatScopes(conversations, opts.paths.dataDir, cfg.botAppId);
  const sessions = new SessionsRepo(db);
  const events = new EventsRepo(db);
  const localHistory = new LocalHistoryRepo(db, opts.paths.dataDir);
  const replyResults = new ReplyResultsRepo(db);
  const pendingEvents = new PendingEventsRepo(db);
  const schedules = new SchedulesRepo(db);
  const botMessages = new BotMessagesRepo(db);
  const members = new ConversationMembersRepo(db);
  const testChats = new TestChatsRepo(db);
  const testChatEvents = new TestChatEventsRepo(db);
  const mainOverrides = new MainAgentOverridesRepo(db);
  const riskProtection = resolveRiskProtectionConfig(cfg.riskProtection);
  const workingHours = resolveWorkingHoursConfig((await readLocalOverrides(opts.paths))?.workingHours);
  if (workingHours.invalidError) {
    blog.warn('workingHours config is invalid; failing closed until corrected', {
      error: workingHours.invalidError,
    });
  }
  const workingHoursQueue = new WorkingHoursQueueRepo(db);
  const users = new GlobalUsersRepo(db, () => riskProtection.threshold);
  const peerInvitations = new PeerInvitationsRepo(db);
  const channelMetadata = new ChannelMetadataHydrator({
    conversations,
    read: (conversationId) => state.relay
      ? state.relay.readChannelMetadata(conversationId)
      : Promise.resolve({ error: { code: 'NOT_CONNECTED', message: 'Relay is disconnected' } }),
  });
  const roster = new ConversationRoster({
    db, members, users,
    ownerOid: cfg.ownerOid, botAppId: cfg.botAppId,
    memberRefresh: cfg.memberRefresh,
    readMembers: (request) => state.relay
      ? state.relay.readMembers(request)
      : Promise.resolve({ error: { code: 'NOT_CONNECTED', message: 'Relay is disconnected' } }),
  });
  const sseBroker = new SseBroker();
  const sdkEventLog = new SdkEventLog();
  sdkEventLog.startRetention();

  let autoEnabledBuiltinMcp: string[] | undefined;
  let copilotSubagentTrackerMode: CopilotSubagentTrackerMode = resolveCopilotSubagentTrackerMode(undefined);
  let globalMessageProcessingMode: GlobalMessageProcessingMode = resolveGlobalMessageProcessingMode(undefined);
  let messageEditingEnabled = false;
  let personalThreadsEnabled = resolvePersonalThreadsEnabled(undefined);
  let suggestedActionsMode = resolveSuggestedActionsMode();
  let monologueFilterMode: MonologueFilterMode = 'on';
  let reactionAckMode: ReactionAckMode = DEFAULT_REACTION_ACK_MODE;
  let reactionAckEmoji: string = DEFAULT_REACTION_ACK_EMOJI;
  try {
    const ovRaw = readFileSync(opts.paths.overridesPath, 'utf8');
    const ovParsed = JSON.parse(ovRaw) as {
      autoEnabledBuiltinMcp?: string[];
      copilotSubagentTracker?: { mode?: CopilotSubagentTrackerMode };
      messageProcessing?: { mode?: GlobalMessageProcessingMode };
      messageEditing?: { enabled?: boolean };
      personalThreads?: { enabled?: boolean };
      mentionCompose?: MentionComposeOverride;
      monologueFilter?: { enabled?: boolean; mode?: MonologueFilterMode };
      reactionAck?: { mode?: ReactionAckMode; emoji?: string };
    };
    if (Array.isArray(ovParsed.autoEnabledBuiltinMcp) && ovParsed.autoEnabledBuiltinMcp.length > 0) {
      autoEnabledBuiltinMcp = ovParsed.autoEnabledBuiltinMcp;
    }
    copilotSubagentTrackerMode = resolveCopilotSubagentTrackerMode(ovParsed.copilotSubagentTracker?.mode);
    globalMessageProcessingMode = resolveGlobalMessageProcessingMode(ovParsed.messageProcessing?.mode);
    messageEditingEnabled = ovParsed.messageEditing?.enabled === true;
    personalThreadsEnabled = resolvePersonalThreadsEnabled(ovParsed.personalThreads?.enabled);
    suggestedActionsMode = resolveSuggestedActionsMode(ovParsed.mentionCompose);
    monologueFilterMode = resolveMonologueFilterMode(ovParsed.monologueFilter);
    reactionAckMode = resolveReactionAckMode(ovParsed.reactionAck?.mode);
    reactionAckEmoji = resolveReactionAckEmoji(ovParsed.reactionAck?.emoji);
  } catch (err) {
    if ((err as NodeJS.ErrnoException).code !== 'ENOENT') {
      blog.warn('local overrides read failed', { path: opts.paths.overridesPath, err: (err as Error).message });
    }
  }

  conversations.setAutoEnabledBuiltinMcp(autoEnabledBuiltinMcp ?? []);
  conversations.setOwnerOid(cfg.ownerOid ?? null);

  blog.info('mention compose configured', { mode: suggestedActionsMode, botAppId: cfg.botAppId });
  const toolProviders = await loadToolProviders(opts.paths.dataDir);
  const twinPeerV2Enabled = await readTwinPeerV2Enabled(opts.paths);
  const twinPeerNetwork = await readTwinPeerNetworkConfig(opts.paths);
  const twinPeerNetworkEligible = twinPeerNetwork.eligible === true;
  const twinPeerNetworkEnabled = twinPeerNetworkEligible && resolveTwinPeerNetworkEnabled(twinPeerNetwork.enabled);
  blog.info('Peer Network cache restored', { eligible: twinPeerNetworkEligible, enabled: twinPeerNetworkEnabled });
  blog.info('Twin Peer 2.0 configured', { enabled: twinPeerV2Enabled });
  const messageChecks = new MessageChecks(events, (await readLocalOverrides(opts.paths, true))?.messageChecks ?? {},
    undefined, async config => {
      await patchLocalOverridesMessageChecks(opts.paths, config);
      raiDailyDigest.onConfigChange(config ?? { mode: 'off' });
    },
    usage => orchestrator.recordTurnCredits(usage),
    undefined,
    () => loadEffectiveMainAgent('default', mainOverrides.getAll('default')).frontmatter.model);

  const historyOverride = (await readLocalOverrides(opts.paths, true))?.localHistory;
  resolveLocalHistoryEnabled(historyOverride, preview);
  const progressOverrides = await readLocalOverrides(opts.paths, true);
  const sandboxOverride = validateSandboxOverride(progressOverrides?.sandbox);
  if (isNewDb && sandboxOverride?.enabled === false) {
    const curDefault = mainOverrides.getAll('default');
    if (curDefault.enableConfigDiscovery === undefined) {
      mainOverrides.replaceAll('default', { ...curDefault, enableConfigDiscovery: true });
    }
  }
  const externalToolPolicy = new ExternalToolPolicy(joinPath(opts.paths.dataDir, 'external-tool-policy.json'));
  const securityMode = new SecurityModeService({
    paths: opts.paths,
    conversations,
    mainOverrides,
    externalToolPolicy,
    messageChecks,
    initialSandbox: sandboxOverride,
  });
  const resolvedDefaultSandbox = resolveSandboxPolicy(sandboxOverride, { dataDir: opts.paths.dataDir });
  if (resolvedDefaultSandbox) {
    blog.info('copilot sandbox override configured', {
      enabled: resolvedDefaultSandbox.config.enabled,
      failIfUnavailable: resolvedDefaultSandbox.failIfUnavailable,
    });
  }
  const mainTrackerOverride = progressOverrides?.mainAgentTracker;
  resolveMainAgentTrackerEnabled(mainTrackerOverride, preview);
  const runtimeUrls = {
    localConsoleUrl: `http://127.0.0.1:${opts.port}`,
    relayPortalUrl: new URL('/portal', new URL(cfg.relayPublicBaseUrl).origin).href,
  };
  const orchestrator = new Orchestrator({
    ownerPortalUrl: runtimeUrls.localConsoleUrl,
    onCopilotAuthFailure: (info) => {
      if (info.kind === 'unauthenticated') {
        void state.copilotAuthController?.handleRuntimeUnauthenticatedFailure({
          raw: info.raw,
          ownerOnlyAudience: info.ownerOnlyAudience,
          source: info.source,
        });
      }
    },
    onCopilotAuthChanged: (reason) => {
      if (reason === 'logout') {
        state.copilotAuthController?.recordExplicitLogout();
        return;
      }
      void state.copilotAuthController?.refresh({ invalidateCache: true });
    },
    idleWorkerEviction: progressOverrides?.idleWorkerEviction,
    localHistory,
    localHistoryEnabled: historyOverride?.enabled,
    localHistoryDefault: preview,
    mainAgentTrackerEnabled: mainTrackerOverride?.enabled,
    mainAgentTrackerDefault: preview,
    progressVisibility: {
      'main-agent-tracker': resolveProgressVisibility(mainTrackerOverride?.visibility),
      'copilot-subagent-tracker': resolveProgressVisibility(progressOverrides?.copilotSubagentTracker?.visibility),
    },
    messageChecks,
    botAppId: cfg.botAppId,
    runtimeUrls,
    getPortalToken: async () => {
      if (!state.pkce) throw new Error('Owner authentication is not ready.');
      return (await state.pkce.ensureToken()).accessToken;
    },
    tenantId: cfg.aadTenantId,
    mentionCompose: { botAppId: cfg.botAppId, displayName: cfg.displayName },
    suggestedActionsMode,
    ownerUpn: cfg.ownerUpn,
    ownerAadId: cfg.ownerOid,
    botPersonaPath: opts.paths.botPersonaPath,
    customMainPromptPath: opts.paths.customMainPromptPath,
    copilotSubagentTrackerMode,
    globalMessageProcessingMode,
    messageEditingEnabled,
    guardrailSetupPromptEnabled: resolveGuardrailSetupPromptEnabled(progressOverrides?.guardrailSetupPrompt),
    saveGuardrailSetupPromptEnabled: enabled => patchLocalOverridesGuardrailSetupPrompt(opts.paths, enabled),
    saveRiskProtectionConfig: patch => patchLocalOverridesRiskProtection(opts.paths, patch),
    saveWorkingHoursConfig: next => patchLocalOverridesWorkingHours(opts.paths, next),
    personalThreadsEnabled,
    twinPeerNetworkEnabled,
    twinPeerV2Enabled,
    monologueFilterMode,
    reactionAckMode,
    reactionAckEmoji,
    reactionSender: (instr) =>
      state.relay
        ? state.relay.reactActivity(instr)
        : Promise.resolve({ error: { code: 'NOT_CONNECTED', message: 'no relay' } }),
    sandboxOverride,
    conversations,
    sessions,
    events,
    replyResults,
    pendingEvents,
    botMessages,
    providerDeliveries: new ProviderDeliveriesRepo(db),
    toolProvidersDataDir: opts.paths.dataDir,
    members,
    users,
    peerInvitations,
    hydrateMembers: (conversationId) => roster.refresh(conversationId, 'teams'),
    hydrateChannelMetadata: (conversationId, trigger) => channelMetadata.refresh(conversationId, trigger),
    externalToolPolicy,
    riskProtection,
    workingHoursQueue,
    workingHours,
    schedules,
    relay: null as unknown as TwinRelayClient,
    mainOverrides,
    toolProviders,
    onSdkMessage: (conversationId, msg) => {
      sseBroker.publish({ channel: 'sdk', conversationId, data: msg });
      sdkEventLog.append(conversationId, msg);
    },
    onSdkBackfill: (conversationId, evts) => {
      sdkEventLog.applyBackfill(conversationId, evts);
    },
    onSessionReset: (conversationId) => {
      sdkEventLog.resetSessionSnapshot(conversationId);
    },
    onEventAppended: (conversationId, eventRow) => {
      sseBroker.publish({ channel: 'events', conversationId, data: eventRow });
    },
    onNativePermissionsChanged: (conversationId, items) => {
      sseBroker.publish({ channel: 'pending-permissions', conversationId, data: { conversationId, items } });
    },
    onNativeElicitationsChanged: (conversationId, items) => {
      sseBroker.publish({ channel: 'pending-elicitations', conversationId, data: { conversationId, items } });
    },
  });
  orchestrator.setTwinPeerNetworkEligible(twinPeerNetworkEligible);

  const testChatRegistry = new TestChatRegistry({
    localHistory,
    nativePermissions: orchestrator.nativePermissions,
    nativeElicitations: orchestrator.nativeElicitations,
    getLocalHistoryEnabled: () => orchestrator.getLocalHistoryEnabled(),
    botAppId: cfg.botAppId,
    botDisplayName: cfg.displayName,
    runtimeUrls,
    ownerUpn: cfg.ownerUpn,
    ownerAadId: cfg.ownerOid,
    botPersonaPath: opts.paths.botPersonaPath,
    customMainPromptPath: opts.paths.customMainPromptPath,
    conversations,
    members,
    getRelay: () => state.relay,
    getPeerMentionTargets: conversationId => orchestrator.getMentionTargets(conversationId),
    testChats,
    testChatEvents,
    schedules,
    getGlobalMessageProcessingMode: () => orchestrator.getGlobalMessageProcessingMode(),
    getMessageEditingEnabled: () => orchestrator.getMessageEditingEnabled(),
    getTwinPeerNetworkEnabled: () => orchestrator.getTwinPeerNetworkEnabled(),
    getTwinPeerV2Enabled: id => orchestrator.getTwinPeerV2Enabled(id),
    getPeerNetworkPromptPart: id => orchestrator.getPeerNetworkPromptPart(id),
    getSuggestedActionsMode: () => orchestrator.getSuggestedActionsMode(),
    getMonologueFilterEnabled: () => orchestrator.getMonologueFilterEnabled(),
    mainOverrides,
    onEventAppended: (testChatId, row) => {
      sseBroker.publish({ channel: 'test-chat-events', conversationId: testChatId, data: row });
    },
    onSdkMessage: (testChatId, msg) => {
      sseBroker.publish({ channel: 'test-chat-sdk', conversationId: testChatId, data: msg });
      sdkEventLog.append(testChatId, msg);
    },
    onSdkBackfill: (testChatId, evts) => {
      sdkEventLog.applyBackfill(testChatId, evts);
    },
    onSessionReset: (testChatId) => {
      sdkEventLog.resetSessionSnapshot(testChatId);
    },
    sandboxOverride,
    dataDir: opts.paths.dataDir,
  });

  orchestrator.setDiagnosticTestChatStarter((source, prompt, title, images) =>
    testChatRegistry.startDiagnosticChat(source.id, prompt, title, images),
  );

  const scheduleScanner = new ScheduleScanner({
    schedules,
    conversations,
    orchestrator,
    authorization: { events, botAppId: cfg.botAppId, ownerAadId: cfg.ownerOid },
    testChatRegistry,
    isRelayConnected: () => currentRelayConnected(state),
    onBeforeTick: () => { state.wakeDetector?.checkNow(); },
  });
  const workingHoursScanner = new WorkingHoursScanner({
    queue: workingHoursQueue,
    getConfig: () => orchestrator.getWorkingHoursConfig(),
    isRelayConnected: () => currentRelayConnected(state),
    processBatch: (batch) => orchestrator.processWorkingHoursBatch(batch),
  });
  const inactiveConversations = new InactiveConversations({
    conversations,
    config: (await readLocalOverrides(opts.paths, true))?.inactiveConversations,
    busyConversationIds: () => orchestrator.workloadSnapshot().map(row => row.conversationId),
  });
  const raiDailyDigest = new RaiDailyDigestScheduler({
    db, conversations, events,
    getConfig: () => messageChecks.status(),
    getRelay: () => state.relay,
    isRelayConnected: () => currentRelayConnected(state),
    ownerAadId: cfg.ownerOid,
    botAppId: cfg.botAppId,
    tenantId: cfg.aadTenantId,
    consoleBaseUrl: runtimeUrls.localConsoleUrl,
    recordCredits: usage => orchestrator.recordTurnCredits(usage),
  });
  const restartCopilot = async () => {
    const result = await restartCopilotRuntime({
      conversations: orchestrator,
      testChats: testChatRegistry,
      stop: async () => {
        await disposeCopilotClient(true);
      },
      start: getOrCreateCopilotClient,
    });
    void state.copilotAuthController?.refresh({ invalidateCache: true });
    return result;
  };
  orchestrator.setCopilotRestartHandler(restartCopilot);
  try {
    const configuredConfigDir = loadEffectiveMainAgent('default', mainOverrides.getAll('default')).frontmatter.configDir;
    await migrateBotIsolatedSessions({
      botAppId: cfg.botAppId,
      configuredConfigDir,
      conversations,
      sessions,
    });
  } catch (err) {
    blog.error('migrateBotIsolatedSessions failed', { err: err instanceof Error ? err.message : String(err) });
  }
  const commands = new TeamsCommands({
    db, config: () => state.cfg!, conversations, users,
    run: (conversationId, name, input, actor) => orchestrator.runTeamsCommand(conversationId, name, input, actor),
    onChange: record => sseBroker.publish({ channel: 'commands', conversationId: record.conversationId, data: record }),
    supportsCommandCards: () => state.relay?.hasRelayCapability(COMMAND_CARDS_RELAY_CAP) ?? false,
    supportsCommandSuggestedActions: () => state.relay?.hasRelayCapability(COMMAND_SUGGESTED_ACTIONS_RELAY_CAP) ?? false,
    botDisplayName: () => state.cfg?.displayName ?? 'Twin',
  });
  orchestrator.setDiagnosticSourceResolver(id => commands.diagnosticSource(id));
  securityMode.setRuntimeHooks({
    hasBusyOrQueuedWorkers: () =>
      orchestrator.hasBusyOrQueuedWorkers()
      || testChatRegistry.hasRunningTurns(),
    runWhileIdle: (action, onBusy) =>
      orchestrator.runWhileIdleForToolGate(
        () => testChatRegistry.runWhileIdle(action, onBusy),
        onBusy,
      ),
    setExternalToolMode: (mode, tools, enabled) =>
      orchestrator.setExternalToolMode(mode, tools, enabled ?? true, { underRuntimeLock: true, skipWorkerRestart: true }),
    configureMessageChecks: (config, ack, mcOpts) => orchestrator.configureMessageChecks(config, ack, false, mcOpts),
    onSandboxChanged: (nextSandbox) => {
      orchestrator.setSandboxOverride(nextSandbox);
      testChatRegistry.setSandboxOverride(nextSandbox);
    },
    reloadIdleWorkers: () => orchestrator.detachIdleWorkersUnderGlobalLock(),
    reloadIdleTestChats: () => testChatRegistry.detachIdleTestChatsUnderGlobalLock(),
    disposeCopilotClientOnSandboxFlip: () => disposeCopilotClient(false),
  });
  void getOrCreateCopilotClient()
    .then((client) => securityMode.refreshHostReadiness(client))
    .catch((err) => {
      blog.debug('initial sandbox host readiness probe skipped', {
        err: err instanceof Error ? err.message : String(err),
      });
    });

  return {
    inactiveConversations,
    commands,
    securityMode,
    activityReceipts: new ActivityReceipts(db, cfg.botAppId),
    resolveSandbox: (conversationId: string) => resolveSandboxPolicy(securityMode.getSandboxOverride(), {
      conversationId,
      scopeId: conversations.configScopeId(conversationId),
      dataDir: opts.paths.dataDir,
    }),
    db,
    conversations,
    sessions,
    events,
    replyResults,
    pendingEvents,
    botMessages,
    members,
    roster,
    connectorMetadata: channelMetadata,
    schedules,
    testChats,
    testChatEvents,
    mainOverrides,
    users,
    sseBroker,
    sdkEventLog,
    orchestrator,
    testChatRegistry,
    restartCopilot,
    scheduleScanner,
    workingHoursQueue,
    workingHoursScanner,
    raiDailyDigest,
  };
}

async function mountTwinUi(app: Express, opts: ServerOptions, state: RuntimeState, bundle: OrchestratorBundle): Promise<void> {
  if (state.uiMounted) return;
  const cfg = state.cfg!;
  const consoleSettings = new ConsoleSettings({
    botAppId: cfg.botAppId, paths: opts.paths, conversations: bundle.conversations,
    runtime: bundle.orchestrator, inactiveConversations: bundle.inactiveConversations,
    mainOverrides: bundle.mainOverrides,
    securityModeService: bundle.securityMode,
    onWorkingHoursChanged: () => { void bundle.workingHoursScanner?.triggerScan('config-change'); },
    autoUpdate: {
      isDisabled: isSelfUpdateDisabled,
      disabledReason: SELF_UPDATE_DISABLED_REASON,
      onEnabledChanged: (enabled, channel) => {
        if (!isSelfUpdateDisabled() && state.autoUpdater) {
          state.autoUpdater.record(enabled ? 'checking' : 'disabled',
            `Automatic updates ${enabled ? 'enabled' : 'disabled'}; channel ${channel}`);
          state.autoUpdater.refresh();
        }
      },
      onChannelChanged: async (channel) => {
        const preview = channel === 'preview';
        bundle.orchestrator.setLocalHistoryDefault(preview);
        bundle.orchestrator.setMainAgentTrackerDefault(preview);
        if (!isSelfUpdateDisabled() && state.autoUpdater) {
          const enabled = await readAutoUpdate(opts.paths);
          state.autoUpdater.record(enabled ? 'checking' : 'disabled',
            `Automatic updates ${enabled ? 'enabled' : 'disabled'}; channel ${channel}`);
          state.autoUpdater.refresh();
        }
      },
    },
  });
  bundle.orchestrator.setConsoleSettings(consoleSettings);
  bundle.testChatRegistry.setConsoleSettings(consoleSettings);
  registerWebRoutes(app, {
    consoleSettings,
    securityModeService: bundle.securityMode,
    inactiveConversations: bundle.inactiveConversations,
    commands: bundle.commands,
    port: opts.port,
    ownerUpn: state.cfg!.ownerUpn,
    ownerAadId: state.cfg!.ownerOid,
    botAppId: state.cfg!.botAppId,
    botDisplayName: state.cfg!.displayName,
    getBotDisplayName: () => state.cfg?.displayName,
    botPersonaPath: opts.paths.botPersonaPath,
    customMainPromptPath: opts.paths.customMainPromptPath,
    orchestrator: bundle.orchestrator,
    conversations: bundle.conversations,
    sessions: bundle.sessions,
    events: bundle.events,
    replyResults: bundle.replyResults,
    schedules: bundle.schedules,
    scheduleScanner: bundle.scheduleScanner,
    workingHoursQueue: bundle.workingHoursQueue,
    workingHoursScanner: bundle.workingHoursScanner,
    raiDailyDigest: bundle.raiDailyDigest,
    botMessages: bundle.botMessages,
    testChats: bundle.testChats,
    testChatEvents: bundle.testChatEvents,
    testChatRegistry: bundle.testChatRegistry,
    restartCopilot: bundle.restartCopilot,
    mainOverrides: bundle.mainOverrides,
    users: bundle.users,
    members: bundle.members,
    roster: bundle.roster,
    channelMetadata: bundle.connectorMetadata,
    configPaths: opts.paths,
    sseBroker: bundle.sseBroker,
    sdkEventLog: bundle.sdkEventLog,
    relayPublicBaseUrl: state.cfg!.relayPublicBaseUrl,
    describeTeamsApp: () => computeTeamsAppUpdateStatus(
      state.latestTeamsAppVersion,
      state.acknowledgedTeamsAppVersion,
      state.dismissedTeamsAppVersion,
      state.teamsAppUpdateReason,
    ),
    describeRelay: async () => {
      const live = currentRelayConnected(state);
      const reconnecting = currentRelayReconnecting(state);
      const starting = currentRelayStarting(state);
      return {
        connected: live,
        reconnecting,
        starting,
        details: { connected: live, reconnecting, starting, lastConnectError: state.lastConnectError },
      };
    },
  });
  state.uiMounted = true;
  blog.info('twin UI mounted', { port: opts.port });
}

// ---- inbound activity routing (mirrors twin-main/src/index.ts) -----------

export function inboundMessageMetadata(input: {
  from?: { id?: unknown; aadObjectId?: unknown };
  receivedAt: string;
  controlText: string;
  now?: () => number;
}): {
  actorAadId: string | undefined;
  actorMri: string | undefined;
  receivedAtMs: number;
  controlText: string;
} {
  const parsedReceivedAt = Date.parse(input.receivedAt);
  return {
    actorAadId: typeof input.from?.aadObjectId === 'string' && input.from.aadObjectId
      ? input.from.aadObjectId
      : undefined,
    actorMri: typeof input.from?.id === 'string' && input.from.id
      ? input.from.id
      : undefined,
    receivedAtMs: Number.isFinite(parsedReceivedAt)
      ? parsedReceivedAt
      : (input.now ?? Date.now)(),
    controlText: input.controlText,
  };
}

export function personalThreadAddressFromActivity(activity: {
  conversation?: { conversationType?: unknown };
  replyToId?: unknown;
  channelData?: unknown;
}): string | undefined {
  if (activity.conversation?.conversationType !== 'personal') return undefined;
  const channelData = activity.channelData && typeof activity.channelData === 'object'
    ? activity.channelData as {
        chat?: { id?: unknown };
        replyChain?: { id?: unknown };
      }
    : undefined;
  const chatId = typeof channelData?.chat?.id === 'string' ? channelData.chat.id : '';
  const rootMessageId = typeof channelData?.replyChain?.id === 'string'
    ? channelData.replyChain.id
    : typeof activity.replyToId === 'string'
      ? activity.replyToId
      : '';
  if (!isTeamsChatId(chatId)) return undefined;
  return teamsThreadConversationId(chatId, rootMessageId);
}

type CommandCardRelay = Pick<TwinRelayClient, 'sendOwnerTargetedCard' | 'updateOwnerTargetedCard'>;

type ActivityHandlerBundle = Pick<OrchestratorBundle,
  'orchestrator' | 'conversations' | 'members' | 'users' | 'botMessages' | 'events'
> & {
  roster?: Pick<ConversationRoster, 'refresh'>;
  commands?: Pick<TeamsCommands, 'handle'> & Partial<Pick<
    TeamsCommands,
    'handleWithRecord' | 'getRecord' | 'markShared' | 'shareOnce' | 'buildCardForRecord' | 'isSharedConversation'
  >>;
};

export async function handleCommandCardClick(input: {
  activity: ActivityPayload['activity'];
  conversationId: string;
  botId: string | undefined;
  ownerOid: string | undefined;
  bundle: ActivityHandlerBundle;
  relay: (ReactionOutput & Partial<CommandCardRelay>) | null;
}): Promise<void> {
  const { activity, conversationId, botId, ownerOid, bundle, relay } = input;
  const parsed = parseCommandCardAction(activity.value);
  if (!parsed || parsed.op === 'noop') return;
  const commands = bundle.commands;
  if (!commands?.getRecord || !commands.handleWithRecord || !commands.markShared || !commands.buildCardForRecord) {
    blog.warn('command card action ignored: command store unavailable', { conversationId });
    return;
  }
  const same = (a: string | undefined, b: string | undefined) => !!a && !!b && a.toLowerCase() === b.toLowerCase();
  const actorAadId = typeof activity.from?.aadObjectId === 'string' ? activity.from.aadObjectId : undefined;
  const actorMri = typeof activity.from?.id === 'string' ? activity.from.id : undefined;
  const botAppId = botId?.replace(/^28:/, '');
  const replyToId = typeof activity.replyToId === 'string' ? activity.replyToId.trim() : '';
  const activityId = typeof activity.id === 'string' ? activity.id.trim() : '';
  const convTenantId = typeof activity.conversation?.tenantId === 'string' ? activity.conversation.tenantId.trim() : '';
  const rawDataTenant = (activity.channelData as { tenant?: { id?: unknown } } | undefined)?.tenant?.id;
  const channelTenantId = typeof rawDataTenant === 'string' ? rawDataTenant.trim() : '';
  const tenantId = convTenantId && channelTenantId && convTenantId.toLowerCase() !== channelTenantId.toLowerCase()
    ? undefined
    : (convTenantId || channelTenantId || undefined);

  if (!ownerOid || !same(actorAadId, ownerOid)
    || !actorMri || !/^(?:29:|8:orgid:)/i.test(actorMri)
    || !botAppId || !tenantId || !replyToId || !activityId) {
    blog.warn('command card action rejected: unauthorized envelope', {
      conversationId, hasReplyToId: !!replyToId, hasActivityId: !!activityId,
    });
    return;
  }

  const convType = activity.conversation?.conversationType;
  const isChatScope = convType === 'personal' || convType === 'groupChat';
  const data = activity.channelData as { chat?: { id?: unknown }; replyChain?: { id?: unknown } } | undefined;
  const chatId = isChatScope && typeof data?.chat?.id === 'string' && data.chat.id.trim()
    ? data.chat.id.trim()
    : undefined;
  const chatRootMessageId = isChatScope && typeof data?.replyChain?.id === 'string' && /^\d+$/.test(data.replyChain.id.trim())
    ? data.replyChain.id.trim()
    : undefined;
  const chatThread = isChatScope && chatId && chatRootMessageId
    ? { chatId, rootMessageId: chatRootMessageId }
    : undefined;

  const matchedChatThread = chatId && chatRootMessageId
    ? bundle.conversations.chatThreadByAddress?.(chatId, chatRootMessageId)
    : undefined;
  const resolvedConvId = matchedChatThread?.id ?? conversationId;
  const isShared = convType === 'channel' || convType === 'groupChat'
    || (commands.isSharedConversation?.(resolvedConvId) ?? false);

  const matchesRecordConversation = (recordConvId: string): boolean => {
    if (recordConvId === resolvedConvId || recordConvId === conversationId) return true;
    if (convType === 'personal') {
      const pid = personalChatIdentity(activity);
      if (pid && bundle.conversations.hasPersonalIdentity(pid, recordConvId)) return true;
    }
    return false;
  };

  const updatePrivateCard = async (card: Record<string, unknown>, fallbackToSend = true): Promise<boolean> => {
    if (!relay?.updateOwnerTargetedCard) return false;
    const updated = await relay.updateOwnerTargetedCard({
      conversationId,
      messageId: replyToId,
      card,
      ...(chatThread ? { chatThread } : {}),
    });
    if (!updated?.error) return true;
    if (fallbackToSend && relay.sendOwnerTargetedCard) {
      blog.warn('command card in-place update failed; falling back to new private card', {
        conversationId, replyToId, code: updated.error.code,
      });
      const sent = await relay.sendOwnerTargetedCard({
        conversationId,
        card,
        notifyOwner: false,
        ...(chatThread ? { chatThread } : {}),
      });
      return !sent?.error;
    }
    return false;
  };

  const sendAdditionalPrivateCard = async (card: Record<string, unknown>): Promise<boolean> => {
    if (!relay?.sendOwnerTargetedCard) return false;
    const sent = await relay.sendOwnerTargetedCard({
      conversationId,
      card,
      notifyOwner: false,
      ...(chatThread ? { chatThread } : {}),
    });
    return !sent?.error;
  };

  if (parsed.op === 'cancel') {
    const source = commands.getRecord(parsed.sourceCommandId);
    if (!source || !matchesRecordConversation(source.conversationId)) {
      blog.warn('command card cancel rejected: unknown or mismatched source command', { conversationId });
      return;
    }
    await updatePrivateCard(buildCancelledCommandCard(source.command), false);
    return;
  }

  if (parsed.op === 'share') {
    const record = commands.getRecord(parsed.commandId);
    if (!record || !matchesRecordConversation(record.conversationId) || !record.result?.ok) {
      blog.warn('command card share rejected: unknown or mismatched command record', { conversationId });
      return;
    }
    const shareResult = commands.shareOnce
      ? await commands.shareOnce(record.id, fresh => bundle.orchestrator.shareCommandResultToConversation(
        fresh.conversationId,
        fresh,
        parsed.mode,
      ))
      : await bundle.orchestrator.shareCommandResultToConversation(record.conversationId, record, parsed.mode);
    if (!shareResult.ok) {
      blog.warn('command card share failed', {
        conversationId, commandId: record.id, code: shareResult.code, message: shareResult.message,
      });
      return;
    }
    const refreshed = commands.shareOnce
      ? (commands.getRecord(record.id) ?? record)
      : (shareResult.alreadyShared ? record : (commands.markShared(record.id, shareResult.messageId) ?? record));
    const built = commands.buildCardForRecord(refreshed, true);
    const nextCard = built.card ?? built.actionCard;
    if (nextCard) await updatePrivateCard(nextCard, false);
    return;
  }

  const source = commands.getRecord(parsed.sourceCommandId);
  if (!source || !matchesRecordConversation(source.conversationId)) {
    blog.warn('command card run rejected: unknown or mismatched source command', { conversationId });
    return;
  }
  const allowed = source.result?.quickActions?.some(a => !a.disabled && a.command === parsed.command);
  if (!allowed) {
    blog.warn('command card run rejected: command not offered on source card', {
      conversationId, sourceCommandId: source.id,
    });
    return;
  }
  const parsedCmd = parseTeamsCommand(parsed.command, botAppId);
  const isSetting = parsedCmd?.name === 'setting';
  const executed = await commands.handleWithRecord({
    botAppId,
    tenantId,
    actorOid: ownerOid,
    conversationId,
    ...(chatId ? { chatId } : {}),
    ...(chatRootMessageId ? { chatRootMessageId } : {}),
    activityId,
    command: parsed.command,
    deadline: Date.now() + 120_000,
    ...(isSetting ? { ownerManualSetting: true as const } : {}),
  });
  if (executed.reply.card) {
    await updatePrivateCard(executed.reply.card, true);
    return;
  }
  const display = executed.record?.command ?? parsed.command;
  const chunkCards = buildCommandTextChunkCards(display, executed.reply, isShared);
  let allDelivered = true;
  for (let i = 0; i < chunkCards.length; i++) {
    const ok = i === 0
      ? await updatePrivateCard(chunkCards[i]!, true)
      : await sendAdditionalPrivateCard(chunkCards[i]!);
    if (!ok) {
      allDelivered = false;
      blog.warn('command card chunk delivery failed; skipping follow-up action card', {
        conversationId, command: display, chunkIndex: i, totalChunks: chunkCards.length,
      });
      break;
    }
  }
  if (allDelivered && executed.reply.actionCard) {
    await sendAdditionalPrivateCard(executed.reply.actionCard);
  }
}

export async function handleActivity(
  payload: ActivityPayload,
  bundle: ActivityHandlerBundle,
  ownerOid: string | undefined,
  reactionCtx: { relay: ReactionOutput | null },
): Promise<void> {
  const activity = payload.activity;
  if (activity.type === 'conversationUpdate') {
    const conversationId = handleConversationUpdate(activity, bundle.conversations, ownerOid);
    recordMembersFromActivity(activity, bundle.members, bundle.users);
    if (conversationId) {
      await bundle.roster?.refresh(conversationId, 'teams');
      await bundle.orchestrator?.notifyGuardrailSetupOnBotAdded?.(conversationId);
      await bundle.orchestrator?.notifyOwnerPersonalSetupOnEnabled?.(conversationId, 'bot_added');
    }
    return;
  }
  if (activity.type === 'messageReaction') {
    handleMessageReaction(activity, bundle);
    return;
  }
  if (activity.type !== 'message') return;
  if ((activity.recipient?.id && activity.from?.id === activity.recipient.id)
    || bundle.botMessages.getByMessageId(payload.id)?.conversationId === activity.conversation?.id) return;

  const conversationId = activity.conversation?.id;
  const serviceUrl = typeof activity.serviceUrl === 'string' ? activity.serviceUrl : '';
  if (!conversationId || !serviceUrl) return;

  const botId = typeof activity.recipient?.id === 'string' ? activity.recipient.id : undefined;

  if (isMainAgentStopCardAction(activity.value)) {
    const personalIdentity = personalChatIdentity(activity);
    const convTenantId = typeof activity.conversation?.tenantId === 'string' ? activity.conversation.tenantId.trim() : '';
    const rawDataTenant = (activity.channelData as { tenant?: { id?: unknown } } | undefined)?.tenant?.id;
    const channelTenantId = typeof rawDataTenant === 'string' ? rawDataTenant.trim() : '';
    const tenantId = convTenantId && channelTenantId && convTenantId.toLowerCase() !== channelTenantId.toLowerCase()
      ? undefined
      : (convTenantId || channelTenantId || undefined);
    await bundle.orchestrator.handleMainAgentStopCardAction({
      conversationId,
      conversationType: activity.conversation?.conversationType,
      tenantId,
      ...(personalIdentity ? { personalIdentity } : {}),
      actorAadId: activity.from?.aadObjectId,
      actorMri: activity.from?.id,
      botAppId: botId?.replace(/^28:/, ''),
      replyToId: typeof activity.replyToId === 'string' ? activity.replyToId : undefined,
      value: activity.value,
    });
    return;
  }

  if (isNativePermissionCardAction(activity.value)) {
    const personalIdentity = personalChatIdentity(activity);
    const convTenantId = typeof activity.conversation?.tenantId === 'string' ? activity.conversation.tenantId.trim() : '';
    const rawDataTenant = (activity.channelData as { tenant?: { id?: unknown } } | undefined)?.tenant?.id;
    const channelTenantId = typeof rawDataTenant === 'string' ? rawDataTenant.trim() : '';
    const tenantId = convTenantId && channelTenantId && convTenantId.toLowerCase() !== channelTenantId.toLowerCase()
      ? undefined
      : (convTenantId || channelTenantId || undefined);
    await bundle.orchestrator.handleNativePermissionCardAction({
      conversationId,
      conversationType: activity.conversation?.conversationType,
      tenantId,
      ...(personalIdentity ? { personalIdentity } : {}),
      actorAadId: activity.from?.aadObjectId,
      actorMri: activity.from?.id,
      botAppId: botId?.replace(/^28:/, ''),
      replyToId: typeof activity.replyToId === 'string' ? activity.replyToId : undefined,
      value: activity.value,
    });
    return;
  }

  if (isNativeElicitationCardAction(activity.value)) {
    const personalIdentity = personalChatIdentity(activity);
    const convTenantId = typeof activity.conversation?.tenantId === 'string' ? activity.conversation.tenantId.trim() : '';
    const rawDataTenant = (activity.channelData as { tenant?: { id?: unknown } } | undefined)?.tenant?.id;
    const channelTenantId = typeof rawDataTenant === 'string' ? rawDataTenant.trim() : '';
    const tenantId = convTenantId && channelTenantId && convTenantId.toLowerCase() !== channelTenantId.toLowerCase()
      ? undefined
      : (convTenantId || channelTenantId || undefined);
    await bundle.orchestrator.handleNativeElicitationCardAction({
      conversationId,
      conversationType: activity.conversation?.conversationType,
      tenantId,
      ...(personalIdentity ? { personalIdentity } : {}),
      actorAadId: activity.from?.aadObjectId,
      actorMri: activity.from?.id,
      botAppId: botId?.replace(/^28:/, ''),
      replyToId: typeof activity.replyToId === 'string' ? activity.replyToId : undefined,
      value: activity.value,
    });
    return;
  }

  if (isGuardrailSetupCardAction(activity.value)) {
    const personalIdentity = personalChatIdentity(activity);
    const convTenantId = typeof activity.conversation?.tenantId === 'string' ? activity.conversation.tenantId.trim() : '';
    const rawDataTenant = (activity.channelData as { tenant?: { id?: unknown } } | undefined)?.tenant?.id;
    const channelTenantId = typeof rawDataTenant === 'string' ? rawDataTenant.trim() : '';
    const tenantId = convTenantId && channelTenantId && convTenantId.toLowerCase() !== channelTenantId.toLowerCase()
      ? undefined
      : (convTenantId || channelTenantId || undefined);
    await bundle.orchestrator.handleGuardrailSetupCardAction({
      conversationId,
      conversationType: activity.conversation?.conversationType,
      tenantId,
      ...(personalIdentity ? { personalIdentity } : {}),
      actorAadId: activity.from?.aadObjectId,
      actorMri: activity.from?.id,
      botAppId: botId?.replace(/^28:/, ''),
      replyToId: typeof activity.replyToId === 'string' ? activity.replyToId : undefined,
      value: activity.value,
    });
    return;
  }

  if (isOwnerPersonalSetupCardAction(activity.value)) {
    const personalIdentity = personalChatIdentity(activity);
    const convTenantId = typeof activity.conversation?.tenantId === 'string' ? activity.conversation.tenantId.trim() : '';
    const rawDataTenant = (activity.channelData as { tenant?: { id?: unknown } } | undefined)?.tenant?.id;
    const channelTenantId = typeof rawDataTenant === 'string' ? rawDataTenant.trim() : '';
    const tenantId = convTenantId && channelTenantId && convTenantId.toLowerCase() !== channelTenantId.toLowerCase()
      ? undefined
      : (convTenantId || channelTenantId || undefined);
    await bundle.orchestrator.handleOwnerPersonalSetupCardAction({
      conversationId,
      conversationType: activity.conversation?.conversationType,
      tenantId,
      ...(personalIdentity ? { personalIdentity } : {}),
      actorAadId: activity.from?.aadObjectId,
      actorMri: activity.from?.id,
      botAppId: botId?.replace(/^28:/, ''),
      replyToId: typeof activity.replyToId === 'string' ? activity.replyToId : undefined,
      value: activity.value,
    });
    return;
  }

  if (isCommandCardAction(activity.value)) {
    await handleCommandCardClick({
      activity,
      conversationId,
      botId,
      ownerOid,
      bundle,
      relay: reactionCtx.relay,
    });
    return;
  }

  recordMembersFromActivity(activity, bundle.members, bundle.users);

  const teamsTeamId = incomingTeamsTeamId(activity);
  if (teamsTeamId && bundle.conversations.get(conversationId)) {
    bundle.conversations.fillTeamsTeamId(conversationId, teamsTeamId);
  }
  const message = parseInboundMessage(activity as Record<string, unknown>, botId);
  const subject = typeof activity.topicName === 'string' ? activity.topicName : undefined;
  const blockedCredential = inboundCredential(message.cleanText, message.quoted?.text, subject,
    typeof activity.text === 'string' && activity.text !== message.cleanText ? activity.text : undefined,
    ...(message.links?.flatMap(link => [link.url, link.text]) ?? []));
  // Keep only routing information for a policy-aware reply, never the original body or quote.
  const parsed: ParsedInbound = blockedCredential
    ? { cleanText: '[message withheld]', botMentioned: message.botMentioned, mentions: [], hasValue: false }
    : message;
  if (blockedCredential) blog.warn('Inbound message blocked', { category: blockedCredential });

  // Pure-code reaction "ack": add an emoji reaction to THIS inbound message —
  // immediately as a normal receipt when the worker admits/steers right away,
  // or as `holdon` (⌛) while queued behind a busy turn (swapped to the normal
  // receipt on dequeue). Suppressed outside working hours / pending guardrail
  // setup so the bot stays completely silent until eligible.
  const reactionTenantId = activity.conversation?.tenantId
    ?? (activity.channelData as { tenant?: { id?: string } } | undefined)?.tenant?.id
    ?? bundle.conversations.get(conversationId)?.tenantId
    ?? undefined;
  const reactionSend: ReactionSender = (instr) =>
    reactionCtx.relay
      ? reactionCtx.relay.reactActivity(instr)
      : Promise.resolve({ error: { code: 'NOT_CONNECTED', message: 'no relay' } });
  const reactionTarget = !blockedCredential && !bundle.orchestrator.shouldSuppressInboundReaction?.({
    conversationId,
    tenantId: reactionTenantId,
    actorAadId: activity.from?.aadObjectId,
  })
    ? inboundReactionTargetFromActivity(activity)
    : null;
  let reactionClaimed = false;
  const inboundReaction = reactionTarget
    ? {
        target: reactionTarget,
        send: reactionSend,
        claim: () => { reactionClaimed = true; },
      }
    : undefined;

  const personalIdentity = personalChatIdentity(activity);
  const personalThreadAddress = personalThreadAddressFromActivity(activity);
  const inboundMetadata = inboundMessageMetadata({
    from: activity.from,
    receivedAt: payload.receivedAt,
    controlText: parsed.cleanText,
  });

  // Optional raw activity diagnostics run independently of message handling.
  if (!blockedCredential) recordInboundPayload(activity as Record<string, unknown>, parsed);

  // Pull image attachments into the model context using the short-lived token
  // the relay handed us (relay-provides-token, client-downloads). Best-effort —
  // the turn proceeds with text + attachment summary even if this fails. (#54)
  const images = blockedCredential ? [] : await downloadInboundImages(
    activity as { attachments?: unknown; conversation?: { id?: string } },
    payload.attachmentToken?.token,
  );

  // Decide the body the LLM sees. Previously we dropped any turn with empty
  // cleanText — that silently lost image-only messages and Action.Submit card
  // replies (which arrive with empty text + a `value` payload). Now we keep the
  // turn whenever there's ANY content to act on and synthesize a short body so
  // the structured detail in TWIN-CTX (quoted / links / attachments) isn't
  // stranded. (Issue #54.)
  let body = parsed.cleanText;

  // Only images are downloaded for the model. Log counts and types for the rest.
  const nonImageAttachments = (parsed.attachments ?? []).filter(
    (a) => !a.contentType.toLowerCase().startsWith('image/'),
  );
  if (nonImageAttachments.length > 0) {
    blog.info('inbound non-image attachments dropped', {
      conv: conversationId.slice(0, 14),
      count: nonImageAttachments.length,
      types: nonImageAttachments.map((a) => a.contentType),
    });
  }

  // Append one `[image: <name>]` line per image, using the ACTUAL downloaded
  // file name so each placeholder maps 1:1 to a vision attachment the model
  // receives (same order). The name is stateless — it's the unique file we just
  // wrote to disk, recomputed every message, so a process restart can't desync
  // it. When the download was unavailable (no token / skipped / failed) we fall
  // back to a bare `[image]` per image attachment so the agent still knows an
  // image was sent. (#54)
  const imageNames: (string | undefined)[] =
    images.length > 0
      ? images.map((im) => im.name)
      : (parsed.attachments ?? [])
          .filter((a) => a.contentType.toLowerCase().startsWith('image/'))
          .map(() => undefined);
  body = appendImagePlaceholders(body, imageNames);

  if (!body) {
    if (parsed.hasValue) {
      body = '(submitted a card action)';
    } else if (parsed.quoted) {
      body = '(replied to a message)';
    } else {
      // Nothing actionable for the model (e.g. a file-only message — now
      // logged + dropped — or an empty typing-only artifact). Drop the turn.
      return;
    }
  }

  const physicalPersonalThread = personalThreadAddress
    ? parseTeamsThreadConversationId(personalThreadAddress)
    : undefined;
  const ownerPersonalThread = bundle.orchestrator.getPersonalThreadsEnabled?.() === true
    && !!ownerOid
    && inboundMetadata.actorAadId?.toLowerCase() === ownerOid.toLowerCase()
    && personalIdentity
    && physicalPersonalThread;
  let routedConversationId = ownerPersonalThread
    ? personalMessageThreadConversationId(conversationId, ownerPersonalThread.rootMessageId) ?? conversationId
    : conversationId;
  if (routedConversationId !== conversationId && personalIdentity) {
    bundle.conversations.upsertOnActivity({
      id: conversationId,
      personalIdentity,
      kind: 'personal',
      serviceUrl,
      tenantId: activity.conversation?.tenantId,
    });
  }

  const data = activity.channelData as { chat?: { id?: unknown }; replyChain?: { id?: unknown } } | undefined;
  const chatKind = inferKind(activity);
  const chatId = typeof data?.chat?.id === 'string' && isTeamsChatId(data.chat.id) ? data.chat.id
    : chatKind === 'groupChat' && isTeamsChatId(conversationId) ? conversationId : undefined;
  const rootId = typeof data?.replyChain?.id === 'string' && /^\d+$/.test(data.replyChain.id)
    ? data.replyChain.id : undefined;
  let chatRootContext: string | undefined;
  let chatChild = false;
  if (chatId && (chatKind === 'personal' || chatKind === 'groupChat')) {
    const known = rootId ? bundle.conversations.chatThreadByAddress(chatId, rootId) : null;
    if (known && known.tenantId === activity.conversation?.tenantId) {
      routedConversationId = known.id;
      chatChild = true;
    } else {
      bundle.conversations.upsertOnActivity({
        id: conversationId, personalIdentity, kind: chatKind, serviceUrl,
        tenantId: activity.conversation?.tenantId,
        displayNameHint: typeof activity.conversation?.name === 'string' ? activity.conversation.name : undefined,
      });
      bundle.conversations.recordChatAddress(conversationId, chatId, rootId);
      if (rootId && (ownerPersonalThread || rootId !== payload.id)) {
        chatRootContext = bundle.orchestrator.collectedChatRoot(conversationId, rootId);
        const child = bundle.conversations.createChatThread(conversationId, chatId, rootId,
          chatRootContext?.slice(0, 120) || body.slice(0, 120));
        routedConversationId = child.id;
        chatChild = true;
      }
    }
  }

  await bundle.orchestrator.handle({
    conversationId: routedConversationId,
    personalIdentity: chatChild ? undefined : personalIdentity,
    chatRootContext,
    teamsTeamId,
    serviceUrl,
    tenantId: activity.conversation?.tenantId,
    text: body,
    blockedCredential,
    mentions: parsed.mentions.length > 0 ? parsed.mentions : undefined,
    botMentioned: parsed.botMentioned,
    quoted: parsed.quoted,
    links: parsed.links,
    images: images.length > 0 ? images : undefined,
    actorName: activity.from?.name,
    actorAadId: inboundMetadata.actorAadId,
    actorMri: inboundMetadata.actorMri,
    receivedAtMs: inboundMetadata.receivedAtMs,
    controlText: inboundMetadata.controlText,
    provenanceSource: 'teams',
    eventSource: 'user',
    activityId: payload.id,
    kind: inferKind(activity),
    threadSubject: blockedCredential ? undefined : subject,
    conversationName: (() => {
      const n = (activity.conversation as { name?: unknown } | undefined)?.name;
      return typeof n === 'string' ? n : undefined;
    })(),
    ...(inboundReaction ? { inboundReaction } : {}),
  });
  if (reactionTarget && !reactionClaimed) {
    void maybeAckInboundMessage({
      activity,
      config: bundle.orchestrator.getReactionAckConfig(),
      limiter: defaultReactionLimiter,
      send: reactionSend,
      log: (msg, meta) => blog.info(msg, meta ?? {}),
    });
  }
}

function handleConversationUpdate(
  activity: {
    type?: string;
    conversation?: { id?: string; conversationType?: string; tenantId?: string; name?: string };
    serviceUrl?: string;
    recipient?: { id?: string };
    membersAdded?: { id?: string }[];
    from?: { id?: string; name?: string; aadObjectId?: string };
  },
  conversations: ConversationsRepo,
  ownerOid: string | undefined,
): string | undefined {
  const conversationId = activity.conversation?.id;
  const serviceUrl = typeof activity.serviceUrl === 'string' ? activity.serviceUrl : '';
  if (!conversationId || !serviceUrl) return;
  const botId = activity.recipient?.id;
  const botAdded = Array.isArray(activity.membersAdded)
    && !!botId
    && activity.membersAdded.some((m) => m?.id === botId);
  if (!botAdded) return;
  const kind = inferKind(activity);
  const channelData = (activity as { channelData?: { channel?: { name?: unknown }; team?: { name?: unknown } } }).channelData;
  const fallbackChannelName = typeof channelData?.channel?.name === 'string' ? channelData.channel.name.trim() : '';
  const fallbackTeamName = typeof channelData?.team?.name === 'string' ? channelData.team.name.trim() : '';
  const convName = typeof activity.conversation?.name === 'string' && activity.conversation.name.trim()
    ? activity.conversation.name.trim()
    : (fallbackTeamName && fallbackChannelName ? `${fallbackTeamName} / ${fallbackChannelName}` : (fallbackChannelName || undefined));
  const teamsTeamId = incomingTeamsTeamId(activity);
  const adderOid =
    typeof activity.from?.aadObjectId === 'string' && activity.from.aadObjectId
      ? activity.from.aadObjectId
      : null;
  const adderName =
    typeof activity.from?.name === 'string' && activity.from.name ? activity.from.name : null;
  const isOwner = !!ownerOid && adderOid !== null && adderOid.toLowerCase() === ownerOid.toLowerCase();
  conversations.upsertOnActivity({
    id: conversationId,
    kind,
    serviceUrl,
    tenantId: activity.conversation?.tenantId,
    ...(teamsTeamId ? { teamsTeamId } : {}),
    ...(kind === 'personal' && isOwner ? { isOwnerPersonal: true } : {}),
    displayNameHint: convName,
  });
  blog.info('conversationUpdate: bot added', { kind, conv: conversationId.slice(0, 14), name: convName });

  // Capture WHO added the bot + set the per-chat enable default (v18).
  // `activity.from` is the user who added the bot. We compare their REAL AAD
  // object id to the owner oid: owner-added chats default ON, everyone else OFF.
  // The adder's real oid only arrives on `from.aadObjectId` AFTER the relay
  // resolves it (getConversationMember). `from.id` is a Teams MRI (`29:…`) that
  // can never equal the owner GUID (teams-delivery landmine #10), so we do NOT
  // fall back to it — an unresolved adder yields isOwner=false and the chat
  // fails closed (disabled). markBotAdded sets the enable default exactly once
  // (gated by enable_initialized) so a re-add never re-clobbers a manual toggle;
  // it still backfills added_by_oid/name on a later resolved re-add for display.
  conversations.markBotAdded(conversationId, { addedByOid: adderOid, addedByName: adderName, isOwner });
  if (kind === 'personal') {
    const personalIdentity = personalChatIdentity(activity, botId?.replace(/^28:/, ''));
    if (personalIdentity) {
      try {
        conversations.recordPersonalIdentity(conversationId, personalIdentity);
        conversations.initializePersonalScopes();
      } catch (err) {
        blog.warn('conversationUpdate: personal identity recording skipped', {
          conv: conversationId.slice(0, 14),
          err: err instanceof Error ? err.message : String(err),
        });
      }
    }
  }
  blog.info('conversationUpdate: recorded adder', {
    conv: conversationId.slice(0, 14),
    hasAdderOid: adderOid !== null,
    isOwner,
  });
  return conversationId;
}

export function recordMembersFromActivity(
  activity: {
    conversation?: { id?: string };
    from?: { id?: string; name?: string; aadObjectId?: string };
    entities?: { type?: string; mentioned?: { id?: string; name?: string; aadObjectId?: string } }[];
    membersAdded?: { id?: string; name?: string; aadObjectId?: string }[];
  },
  members: ConversationMembersRepo,
  users: GlobalUsersRepo,
): void {
  const conversationId = activity.conversation?.id;
  if (!conversationId) return;
  const observedAt = Date.now();
  const recordGlobalUser = (
    aadObjectId: string | undefined,
    displayName: string | undefined,
    mri: string | undefined,
  ): void => {
    if (mri?.toLowerCase().startsWith('28:') && AAD_OBJECT_ID_PATTERN.test(mri.slice(3))) {
      users.recordBotSeen(mri.slice(3), displayName, undefined, observedAt);
      return;
    }
    if (!aadObjectId || !AAD_OBJECT_ID_PATTERN.test(aadObjectId)) return;
    users.recordSeen(aadObjectId, displayName, observedAt, mri);
  };
  const speakerId = activity.from?.id;
  const speakerName = activity.from?.name;
  if (speakerId && speakerName) {
    members.upsert({
      conversationId,
      mri: speakerId,
      displayName: speakerName,
      aadOid: activity.from?.aadObjectId,
    });
  }
  recordGlobalUser(activity.from?.aadObjectId, speakerName, speakerId);
  const entities = Array.isArray(activity.entities) ? activity.entities : [];
  for (const ent of entities) {
    if (ent?.type !== 'mention') continue;
    const id = ent.mentioned?.id;
    const name = ent.mentioned?.name;
    // The relay enriches mention entities with the real AAD oid (best-effort);
    // capture it so outbound @-rendering can map the handle back to this MRI.
    if (id && name) {
      members.upsert({ conversationId, mri: id, displayName: name, aadOid: ent.mentioned?.aadObjectId });
    }
    recordGlobalUser(ent.mentioned?.aadObjectId, name, id);
  }
  const added = Array.isArray(activity.membersAdded) ? activity.membersAdded : [];
  for (const m of added) {
    if (m?.id && m?.name) {
      members.upsert({ conversationId, mri: m.id, displayName: m.name, aadOid: m.aadObjectId });
    }
    recordGlobalUser(m?.aadObjectId, m?.name, m?.id);
  }
}

function handleMessageReaction(
  activity: {
    type?: string;
    conversation?: { id?: string };
    replyToId?: string;
    reactionsAdded?: { type?: string }[];
    reactionsRemoved?: { type?: string }[];
    from?: { id?: string; name?: string };
  },
  bundle: Pick<OrchestratorBundle, 'botMessages' | 'events'>,
): void {
  const conversationId = activity.conversation?.id;
  const replyToId = typeof activity.replyToId === 'string' ? activity.replyToId : undefined;
  if (!conversationId || !replyToId) return;
  const target = bundle.botMessages.getByMessageId(replyToId);
  if (!target || target.conversationId !== conversationId) return;
  const userId = typeof activity.from?.id === 'string' ? activity.from.id : undefined;
  const userName = typeof activity.from?.name === 'string' ? activity.from.name : undefined;
  const now = Date.now();
  const added = Array.isArray(activity.reactionsAdded) ? activity.reactionsAdded : [];
  const removed = Array.isArray(activity.reactionsRemoved) ? activity.reactionsRemoved : [];
  for (const r of added) {
    const type = typeof r?.type === 'string' ? r.type : 'unknown';
    bundle.botMessages.recordReaction(replyToId, { type, userId, userName, addedAt: now });
    bundle.events.append({
      conversationId, source: 'user', actorKind: 'user', actorId: userId, actorName: userName,
      kind: 'reaction', text: `${userName ?? 'someone'} reacted ${type} to bot reply`,
      replyToEventId: target.replyEventId,
      raw: { messageId: replyToId, type, op: 'added' },
    });
  }
  for (const r of removed) {
    const type = typeof r?.type === 'string' ? r.type : 'unknown';
    bundle.botMessages.removeReaction(replyToId, type, userId, now);
    bundle.events.append({
      conversationId, source: 'user', actorKind: 'user', actorId: userId, actorName: userName,
      kind: 'reaction', text: `${userName ?? 'someone'} removed ${type} reaction from bot reply`,
      replyToEventId: target.replyEventId,
      raw: { messageId: replyToId, type, op: 'removed' },
    });
  }
}

function inferKind(activity: { conversation?: Record<string, unknown> | undefined }): 'personal' | 'groupChat' | 'channel' | 'unknown' {
  const t = activity.conversation?.conversationType;
  if (t === 'personal') return 'personal';
  if (t === 'groupChat') return 'groupChat';
  if (t === 'channel') return 'channel';
  return 'unknown';
}

function ownedSdkSessionStores(bundle: OrchestratorBundle, botAppId: string) {
  const sessions = bundle.sessions.listAll();
  const testChats = bundle.testChats.listAll();
  const fallback = loadEffectiveMainAgent('default', bundle.mainOverrides.getAll('default')).frontmatter.configDir;
  const stores = new Map<string, string | undefined>();
  for (const session of sessions) {
    const conversation = bundle.conversations.get(session.conversationId);
    stores.set(session.mainSessionId, conversation
      ? conversationSessionConfigDirectory(botAppId, conversation, bundle.conversations, fallback)
      : fallback);
  }
  for (const chat of testChats) {
    if (chat.sdkSessionId) stores.set(chat.sdkSessionId, fallback);
  }
  return { sessions, testChats, stores };
}

/** Check only saved sessions at startup, before abandoned Windows PIDs can be reused. */
async function surveyOwnedSdkSessions(bundle: OrchestratorBundle, botAppId: string): Promise<void> {
  const { sessions, testChats, stores } = ownedSdkSessionStores(bundle, botAppId);
  const slog = blog.child({ phase: 'sdk-lock-survey' });
  const ownedCliPids = getOwnedCopilotCliPids();
  slog.info('sdk lock survey: start', {
    convSessions: sessions.length,
    testChatSessions: testChats.filter((t) => t.sdkSessionId).length,
    totalUnique: stores.size,
    myPid: process.pid,
    ownedCliPids,
  });
  let totalForeignLive = 0;
  let totalMultiLive = 0;
  let totalStale = 0;
  for (const [sessionId, configDirectory] of stores) {
    let locks;
    try {
      locks = await listInuseLocks(sessionId, configDirectory, { ownedPids: getOwnedCopilotCliPids() });
    } catch (err) {
      slog.warn('sdk lock survey: per-session read error', { sessionId, err: (err as Error).message });
      continue;
    }
    const sum = summarizeLocks(sessionId, locks);
    totalStale += sum.staleCount;
    if (sum.liveCount > 1) totalMultiLive++;
    if (sum.foreignLive.length > 0) totalForeignLive++;
    slog.info('sdk lock survey: session', {
      sessionId,
      lockCount: locks.length,
      liveCount: sum.liveCount,
      staleCount: sum.staleCount,
      locks: toLogShape(locks),
    });
    if (sum.liveCount > 1) {
      slog.warn('sdk lock survey: MULTIPLE live locks on one session', {
        sessionId,
        liveCount: sum.liveCount,
        liveLocks: toLogShape(locks.filter((l) => l.isAlive)),
      });
    }
    if (sum.foreignLive.length > 0) {
      slog.warn('sdk lock survey: marker references a foreign live PID on a saved Twin session', {
        sessionId,
        myPid: process.pid,
        foreign: toLogShape(sum.foreignLive),
      });
    }
    if (sum.staleCount) {
      try {
        for (const { pid, result } of await reclaimDeadSdkLocks(sessionId, configDirectory, locks)) {
          if (result === 'removed') slog.info('sdk lock survey: reclaimed dead marker pair', { sessionId, pid });
          else slog.warn('sdk lock survey: incomplete marker cleanup', { sessionId, pid, result });
        }
      } catch (err) {
        slog.warn('sdk lock survey: marker cleanup failed', { sessionId, err: String(err) });
      }
    }
  }
  slog.info('sdk lock survey: done', {
    totalScanned: stores.size,
    sessionsWithMultiLive: totalMultiLive,
    sessionsWithForeignLive: totalForeignLive,
    totalStaleLockFiles: totalStale,
  });
}

const botProfileSyncState = new WeakMap<
  Pick<RuntimeState, 'cfg' | 'bundle'>,
  { queue: Promise<unknown>; lastUpdatedAt?: number }
>();

/**
 * Apply a relay-synced bot display name and/or color icon sequentially: drops
 * stale out-of-order `updatedAt` events, persists to disk first (atomic with
 * icon rollback on failure), then propagates live to console status, system
 * prompt composition, mention shortcuts, Cross-Twin identity, and any existing
 * Windows desktop/Start Menu shortcuts.
 */
export function computeTeamsAppUpdateStatus(
  latestVersion: string | null | undefined,
  acknowledgedVersion: string | null | undefined,
  dismissedVersion?: string | null | undefined,
  updateReason?: 'branding' | 'manifest' | null | undefined,
): TeamsAppUpdateStatus {
  const latest = isValidTeamsAppVersion(latestVersion) ? latestVersion.trim() : null;
  const acknowledged = isValidTeamsAppVersion(acknowledgedVersion) ? acknowledgedVersion.trim() : null;
  const dismissed = isValidTeamsAppVersion(dismissedVersion) ? dismissedVersion.trim() : null;
  const updateAvailable = Boolean(latest && acknowledged && compareTeamsAppVersions(latest, acknowledged) > 0);
  const needsConfirmation = Boolean(latest && !acknowledged);
  return {
    latestVersion: latest,
    acknowledgedVersion: acknowledged,
    dismissedVersion: dismissed,
    updateReason: (updateAvailable || needsConfirmation) && (updateReason === 'branding' || updateReason === 'manifest')
      ? updateReason
      : null,
    updateAvailable,
    needsConfirmation,
    bannerDismissed: Boolean(latest && dismissed && compareTeamsAppVersions(dismissed, latest) >= 0),
  };
}

export function applyBotProfileSync(
  state: Pick<RuntimeState, 'cfg' | 'bundle' | 'latestTeamsAppVersion' | 'teamsAppUpdateReason'>,
  paths: ConfigPaths,
  profile: BotProfileEvent,
  refreshShortcuts = syncBotShortcutsIfPresent,
): Promise<{ changed: boolean; nameChanged: boolean; iconChanged: boolean }> {
  let tracker = botProfileSyncState.get(state);
  if (!tracker) {
    tracker = { queue: Promise.resolve() };
    botProfileSyncState.set(state, tracker);
  }
  const run = async (): Promise<{ changed: boolean; nameChanged: boolean; iconChanged: boolean }> => {
    if (!state.cfg) return { changed: false, nameChanged: false, iconChanged: false };
    const nextTeamsAppVersion = isValidTeamsAppVersion(profile.teamsAppVersion) ? profile.teamsAppVersion.trim() : null;
    const isStaleProfile = profile.updatedAt !== undefined && tracker!.lastUpdatedAt !== undefined
      && profile.updatedAt < tracker!.lastUpdatedAt;
    if (isStaleProfile) {
      // Stale bot.updatedAt must not overwrite newer displayName/icon on disk,
      // but a strictly newer manifest version (e.g. raced admin activation) still advances.
      if (nextTeamsAppVersion
        && (!state.latestTeamsAppVersion || compareTeamsAppVersions(nextTeamsAppVersion, state.latestTeamsAppVersion) > 0)) {
        state.latestTeamsAppVersion = nextTeamsAppVersion;
        if (profile.teamsAppUpdateReason === 'manifest') {
          state.teamsAppUpdateReason = 'manifest';
        }
        blog.info('teams app package version synced from relay', {
          botAppId: state.cfg.botAppId.slice(0, 8),
          latestTeamsAppVersion: state.latestTeamsAppVersion,
        });
        return { changed: true, nameChanged: false, iconChanged: false };
      }
      return { changed: false, nameChanged: false, iconChanged: false };
    }
    const prevDisplayName = state.cfg.displayName;
    const result = await syncBotProfileOnDisk(paths, state.cfg, profile);
    const teamsAppVersionChanged = Boolean(nextTeamsAppVersion && nextTeamsAppVersion !== (state.latestTeamsAppVersion ?? null));
    if (nextTeamsAppVersion) {
      state.latestTeamsAppVersion = nextTeamsAppVersion;
    }
    if (profile.teamsAppUpdateReason === 'branding' || result.nameChanged || result.iconChanged) {
      state.teamsAppUpdateReason = 'branding';
    } else if (profile.teamsAppUpdateReason === 'manifest') {
      state.teamsAppUpdateReason = 'manifest';
    }
    if (profile.updatedAt !== undefined) {
      tracker!.lastUpdatedAt = Math.max(tracker!.lastUpdatedAt ?? -Infinity, profile.updatedAt);
    }
    if (!result.changed) {
      if (teamsAppVersionChanged) {
        blog.info('teams app package version synced from relay', {
          botAppId: state.cfg.botAppId.slice(0, 8),
          latestTeamsAppVersion: state.latestTeamsAppVersion,
        });
      }
      return { changed: teamsAppVersionChanged, nameChanged: false, iconChanged: false };
    }

    // Mutate state.cfg.displayName in place so shared references (mountCrossTwin,
    // snapshot, shortcuts, web preview getter) stay synchronized immediately.
    if (result.nameChanged) {
      state.cfg.displayName = result.config.displayName;
      state.bundle?.orchestrator.setBotDisplayName(result.config.displayName);
      state.bundle?.testChatRegistry.setBotDisplayName(result.config.displayName);
    }
    try {
      await refreshShortcuts(
        prevDisplayName,
        {
          botAppId: state.cfg.botAppId,
          displayName: state.cfg.displayName,
          iconPngPath: paths.botIconPath,
        },
        paths.dataDir,
      );
    } catch (err) {
      blog.warn('bot profile shortcut sync failed', { err: (err as Error).message });
    }
    blog.info('bot profile synced from relay', {
      botAppId: state.cfg.botAppId.slice(0, 8),
      nameChanged: result.nameChanged,
      iconChanged: result.iconChanged,
      teamsAppVersionChanged,
      latestTeamsAppVersion: state.latestTeamsAppVersion ?? null,
      displayName: state.cfg.displayName,
    });
    return { changed: true, nameChanged: result.nameChanged, iconChanged: result.iconChanged };
  };
  const next = tracker.queue.then(run, run);
  tracker.queue = next.catch(() => {});
  return next;
}

function snapshot(state: RuntimeState, port: number): PortalState {
  return {
    port,
    cfgLoaded: !!state.cfg,
    ownerUpn: state.cfg?.ownerUpn ?? null,
    displayName: state.cfg?.displayName ?? null,
    iconUrl: botIconUrl(state),
    botAppId: state.cfg?.botAppId ?? null,
    relayUrl: state.cfg?.relayUrl ?? null,
    relayPublicBaseUrl: state.cfg?.relayPublicBaseUrl ?? null,
    signedIn: !!state.signedInAs,
    signedInAs: state.signedInAs,
    relayConnected: currentRelayConnected(state),
    relayReconnecting: currentRelayReconnecting(state),
    relayStarting: currentRelayStarting(state),
    uiMounted: state.uiMounted,
    lastConnectError: state.lastConnectError,
    replyCount: 0,
    authPath: state.pkce?.lastPath ?? 'none',
    interactiveAuthAvailable: state.pkce instanceof ChainedTokenSource && state.pkce.interactiveAvailable,
    teamsApp: computeTeamsAppUpdateStatus(
      state.latestTeamsAppVersion,
      state.acknowledgedTeamsAppVersion,
      state.dismissedTeamsAppVersion,
      state.teamsAppUpdateReason,
    ),
  };
}

function botIconUrl(state: RuntimeState): string | null {
  if (!state.cfg) return null;
  try {
    return `/api/bot-icon?v=${Math.trunc(statSync(state.botIconPath).mtimeMs)}`;
  } catch {
    return null;
  }
}

/** Live read of the inner socket.io connection state. The cached
 * `state.relayConnected` is now maintained actively via onConnected/
 * onDisconnected, but we live-probe at every status call as a backstop
 * for any code path that forgets to flip the cache. If the two disagree
 * we log a `relay-state-drift` warning so the regression is impossible
 * to miss in the file log. */
function currentRelayConnected(state: RuntimeState): boolean {
  let live: boolean | null = null;
  try {
    live = state.relay?.isConnected() ?? null;
  } catch (err) {
    blog.warn('relay isConnected threw', { err: (err as Error).message });
    return state.relayConnected;
  }
  if (live === null) return state.relayConnected;
  if (live !== state.relayConnected) {
    blog.warn('relay-state-drift', {
      cached: state.relayConnected,
      live,
      note: 'live wins; check onConnected/onDisconnected wiring',
    });
    state.relayConnected = live;
  }
  return live;
}

function currentRelayReconnecting(state: RuntimeState): boolean {
  if (currentRelayConnected(state) || state.lastConnectError || state.closing) return false;
  if (state.relayConnecting) return true;
  try {
    return state.relay?.isReconnecting() ?? false;
  } catch {
    return false;
  }
}

function currentRelayStarting(state: RuntimeState): boolean {
  if (currentRelayConnected(state) || state.lastConnectError || state.closing) return false;
  return state.relayStarting === true;
}
