// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Singleton Microsoft Copilot SDK client wrapper.
//
// Owns a single `CopilotClient` for the whole twin-main process: the SDK
// spawns one `copilot` CLI child process when `start()` is first called,
// and every `createSession` / `resumeSession` multiplexes JSON-RPC over
// that connection. Mirrors the pattern from terminus's
// `packages/agent/src/copilot-conductor.ts` (`getOrCreateClient`).
//
// Auth model: `useLoggedInUser: true` (SDK default — reads the OS keychain
// via `gh auth login` / `copilot /login`). Twin never sees the token.
//
// Node 24+ required: the bundled `copilot` CLI imports `constants` from
// `node:sqlite`, which only exists on Node 24+. We pre-flight this check
// in `getOrCreateClient()` and surface a stable `COPILOT_NODE_TOO_OLD`
// reason code so callers can render a clear message.

import {
  approveAll,
  CopilotClient,
  RuntimeConnection,
  type GetAuthStatusResponse,
  type GetStatusResponse,
  type Model,
  type CreateSessionOptions,
} from '@microsoft/copilot-sdk';
import { getLogger } from '../log.js';
import { twinCopilotClientInfo } from '../version.js';
import { requireCopilotCli, resolveCopilotCliPath } from './sdk-manager.js';
import { isPidAlive } from './sdk-session-locks.js';
import { discoverBuiltinPluginDirectories, resetDiscoveredCliMcpServers } from './copilot-builtin-plugins.js';

const clog = getLogger('copilot-client');

// Runtime prerequisite errors pass through to callers unchanged.
export const ERR_NODE_TOO_OLD_PREFIX = 'COPILOT_NODE_TOO_OLD';
export const ERR_SDK_BAD = 'COPILOT_SDK_BAD: @microsoft/copilot-sdk loaded but does not expose CopilotClient.';

/**
 * Preserve the original SDK/runtime error text. Words such as "auth" or
 * "token" do not establish that the local machine needs to sign in again.
 */
export function remapToUserError(msg: string): string {
  return msg;
}

/** JSON-RPC rejects these before allocating or writing a request, unlike
 * pending-response disconnects whose acceptance and effects are unknown. */
export function isDefinitelyUnsentConnectionError(error: unknown): boolean {
  if (!error || typeof error !== 'object') return false;
  const e = error as { code?: unknown; message?: unknown };
  return (e.code === 1 && e.message === 'Connection is closed.')
    || (e.code === 2 && e.message === 'Connection is disposed.');
}

export function isClosedConnectionError(error: unknown): boolean {
  if (isDefinitelyUnsentConnectionError(error)) return true;
  if (!error || typeof error !== 'object') return false;
  const e = error as { code?: unknown; message?: unknown };
  return e.code === -32097 && e.message === 'Pending response rejected since connection got disposed';
}

/** SDK/JSON-RPC errors that prove the shared Copilot CLI transport is closed. */
export function isDisconnectedClientError(error: unknown): boolean {
  if (isClosedConnectionError(error)) return true;
  if (!error || typeof error !== 'object') return false;
  const message = (error as { message?: unknown }).message;
  return message === 'Client not connected'
    || message === 'Client disconnected during session initialization'
    || (typeof message === 'string' && (
      message.startsWith('CLI server exited')
      || message.startsWith('CLI server connection failed:')
    ));
}

// Re-export the SDK's auto-approve permission handler so callers that need
// it don't have to import from `@microsoft/copilot-sdk` directly.
export { approveAll };

/** CLI 1.0.105 exposes Fusion High through Auto's routing preference. */
export function withCopilotFusion(config: CreateSessionOptions): CreateSessionOptions {
  if (config.model !== 'fusion') return config;
  const { reasoningEffort, contextTier, ...inference } = config.inference ?? {};
  return {
    ...config,
    model: 'auto',
    inference,
    github: { ...config.github, capi: { ...config.github?.capi, autoTier: 'hydrafusion' } },
    experiments: { ...config.experiments, flags: { ...config.experiments?.flags, DYNAMIC_AUTO_TIERS: true } },
  };
}

export interface CopilotModelContextTier {
  id: 'default' | 'long_context';
  maxPromptTokens?: number;
}

export interface CopilotModelCatalogEntry {
  id: string;
  name: string;
  maxContextWindowTokens: number | null;
  contextTiers: CopilotModelContextTier[];
  reasoningEfforts: string[];
  defaultReasoningEffort?: string;
}

function positiveNumber(value: unknown): number | undefined {
  return typeof value === 'number' && Number.isFinite(value) && value > 0 ? value : undefined;
}

/** Whether a model offers the 1M `long_context` tier. Copilot models advertise
 *  it through tiered token pricing; providers without published pricing list it
 *  in `supportedContextTiers` instead. Single source of truth for both the
 *  settings catalog and the `/model` summary. */
export function hasLongContextTier(model: unknown): boolean {
  const entry = model as {
    supportedContextTiers?: unknown;
    billing?: { tokenPrices?: { longContext?: unknown } };
  } | undefined;
  if (Array.isArray(entry?.supportedContextTiers)) return entry.supportedContextTiers.includes('long_context');
  return !!entry?.billing?.tokenPrices?.longContext;
}

/** Reduce the SDK model payload to the capability data the settings UI needs. */
export function toCopilotModelCatalog(models: readonly Model[]): CopilotModelCatalogEntry[] {
  const catalog = models
    .filter((model) => model.policy?.state !== 'disabled')
    .map((model) => {
      const prices = model.billing?.tokenPrices;
      const defaultPromptTokens = positiveNumber(
        prices?.maxPromptTokens ?? model.capabilities.limits?.max_prompt_tokens,
      );
      const contextTiers: CopilotModelContextTier[] = [
        {
          id: 'default',
          ...(defaultPromptTokens ? { maxPromptTokens: defaultPromptTokens } : {}),
        },
      ];
      if (hasLongContextTier(model)) {
        const longPromptTokens = positiveNumber(
          prices?.longContext?.maxPromptTokens,
        );
        contextTiers.push({
          id: 'long_context',
          ...(longPromptTokens ? { maxPromptTokens: longPromptTokens } : {}),
        });
      }

      return {
        id: model.id,
        name: model.name,
        maxContextWindowTokens: positiveNumber(model.capabilities.limits?.max_context_window_tokens) ?? null,
        contextTiers,
        reasoningEfforts: [...(model.supportedReasoningEfforts ?? [])],
        ...(model.defaultReasoningEffort
          ? { defaultReasoningEffort: model.defaultReasoningEffort }
          : {}),
      };
    });

  // Twin maps this opt-in to Auto's Fusion High routing preference.
  if (catalog.some((model) => model.id === 'auto')
    && !models.some((model) => model.id === 'fusion')) {
    catalog.push({
      id: 'fusion',
      name: 'Copilot Fusion (High)',
      maxContextWindowTokens: null,
      contextTiers: [{ id: 'default' }],
      reasoningEfforts: [],
    });
  }

  return catalog;
}

/** Query the authenticated Copilot runtime for the models available to this user. */
export async function getCopilotModelCatalog(): Promise<CopilotModelCatalogEntry[]> {
  const client = await getOrCreateCopilotClient();
  return toCopilotModelCatalog(await client.listModels());
}

// ── Module state ─────────────────────────────────────────────────────────

const CLI_STATUS_CACHE_MS = 5_000;
const CLI_PROBE_TIMEOUT_MS = 5_000;
const CLI_GRACEFUL_STOP_TIMEOUT_MS = 15_000;

export interface CopilotCliTransportDiagnostic {
  kind: 'process_exit' | 'connection_disposed' | 'transport_error';
  exitCode?: number | null;
  signal?: string | null;
  at: number;
  twinRssMb?: number;
  twinHeapUsedMb?: number;
}

export interface CopilotCliProbeClient {
  getStatus(): Promise<GetStatusResponse>;
  getAuthStatus(): Promise<GetAuthStatusResponse>;
}

interface ObservableChildProcess {
  pid?: number;
  exitCode?: number | null;
  signalCode?: string | null;
  once?: (event: string, listener: (...args: unknown[]) => void) => unknown;
}

interface ObservableConnection {
  onClose?: (listener: () => void) => { dispose?: () => void } | void;
  onDispose?: (listener: () => void) => { dispose?: () => void } | void;
}

function errorMessage(err: unknown): string {
  return err instanceof Error ? err.message : String(err);
}

function twinMemorySnapshot(): { twinRssMb: number; twinHeapUsedMb: number } {
  const usage = process.memoryUsage();
  return {
    twinRssMb: Math.round(usage.rss / (1024 * 1024)),
    twinHeapUsedMb: Math.round(usage.heapUsed / (1024 * 1024)),
  };
}

function withProbeTimeout<T>(promise: Promise<T>, timeoutMs: number, message: string): Promise<T> {
  if (!Number.isFinite(timeoutMs) || timeoutMs <= 0) return promise;
  let timer: NodeJS.Timeout | undefined;
  return new Promise<T>((resolve, reject) => {
    timer = setTimeout(() => reject(new Error(message)), timeoutMs);
    timer.unref?.();
    promise.then(resolve, reject);
  }).finally(() => { if (timer) clearTimeout(timer); });
}

function toAuthSummary(auth: GetAuthStatusResponse): NonNullable<CopilotCliStatus['auth']> {
  return {
    isAuthenticated: auth.isAuthenticated,
    authType: auth.authType,
    host: auth.host,
    login: auth.login,
    statusMessage: auth.statusMessage,
  };
}

interface HealthyStatusCache {
  client: CopilotCliProbeClient;
  status: GetStatusResponse;
  auth: GetAuthStatusResponse;
  at: number;
}

/** Tracks shared Copilot CLI liveness, probe classification, and safe transport diagnostics. */
export function createCopilotCliStatusTracker(options?: {
  staleMs?: number;
  probeTimeoutMs?: number;
  now?: () => number;
}) {
  const staleMs = options?.staleMs ?? CLI_STATUS_CACHE_MS;
  const probeTimeoutMs = options?.probeTimeoutMs ?? CLI_PROBE_TIMEOUT_MS;
  const nowFn = options?.now ?? (() => Date.now());

  let clientPromise: Promise<CopilotCliProbeClient> | null = null;
  let activeClient: CopilotCliProbeClient | null = null;
  let everStarted = false;
  let connectedAt: number | null = null;
  let lastError: { message: string; at: number } | null = null;
  let lastTransport: CopilotCliTransportDiagnostic | null = null;
  let healthyCache: HealthyStatusCache | null = null;
  let disposing = false;
  let loggedProbeState: string | null = null;

  function recordTransportDiagnostic(
    client: CopilotCliProbeClient,
    diagnostic: CopilotCliTransportDiagnostic,
    logEvent: string,
    extra?: Record<string, unknown>,
  ): void {
    if (activeClient !== client) return;
    healthyCache = null;
    const expected = disposing;
    if (!expected) {
      // Keep an observed process_exit over a later connection_disposed event,
      // while allowing a late child exit to refine an earlier connection_disposed.
      if (!lastTransport || diagnostic.kind === 'process_exit' || lastTransport.kind !== 'process_exit') {
        lastTransport = diagnostic;
      }
      connectedAt = null;
    }
    const payload = { ...diagnostic, expected, ...extra };
    if (expected) clog.info(logEvent, payload);
    else clog.warn(logEvent, payload);
  }

  function observeClient(client: CopilotCliProbeClient): number | null {
    const internal = client as unknown as {
      cliProcess?: ObservableChildProcess;
      connection?: ObservableConnection;
    };
    const child = internal.cliProcess;
    const conn = internal.connection;
    const cliPid = typeof child?.pid === 'number' ? child.pid : null;

    // Best-effort read-only observation on SDK 2.0.1 internals so logs can
    // distinguish child exit code/signal from connection disposal without
    // reading raw stderr. Live probes remain authoritative if absent.
    if (child && typeof child.once === 'function') {
      child.once('exit', (code, signal) => recordTransportDiagnostic(client, {
        kind: 'process_exit',
        exitCode: typeof code === 'number' ? code : null,
        signal: typeof signal === 'string' ? signal : null,
        at: nowFn(),
        ...twinMemorySnapshot(),
      }, 'Copilot CLI subprocess exited', { cliPid }));
      child.once('error', (err) => recordTransportDiagnostic(client, {
        kind: 'transport_error',
        at: nowFn(),
        ...twinMemorySnapshot(),
      }, 'Copilot CLI subprocess error', { cliPid, err: errorMessage(err) }));
    }

    let connectionLogged = false;
    const onConnectionClosed = (source: 'close' | 'dispose') => {
      if (connectionLogged) return;
      connectionLogged = true;
      const exitCode = typeof child?.exitCode === 'number' ? child.exitCode : null;
      const signal = typeof child?.signalCode === 'string' ? child.signalCode : null;
      recordTransportDiagnostic(client, {
        kind: exitCode !== null || signal !== null ? 'process_exit' : 'connection_disposed',
        exitCode,
        signal,
        at: nowFn(),
        ...twinMemorySnapshot(),
      }, 'Copilot CLI RPC connection closed', { cliPid, source });
    };
    conn?.onClose?.(() => onConnectionClosed('close'));
    conn?.onDispose?.(() => onConnectionClosed('dispose'));

    return cliPid;
  }

  return {
    setClientPromise(promise: Promise<CopilotCliProbeClient> | null): void {
      clientPromise = promise;
    },
    markConnected(client: CopilotCliProbeClient): number | null {
      activeClient = client;
      everStarted = true;
      connectedAt = nowFn();
      lastError = null;
      lastTransport = null;
      healthyCache = null;
      loggedProbeState = null;
      return observeClient(client);
    },
    markStartFailed(err: unknown): void {
      clientPromise = null;
      activeClient = null;
      healthyCache = null;
      lastError = { message: errorMessage(err), at: nowFn() };
    },
    invalidateAuthCache(): void {
      healthyCache = null;
    },
    beginDispose(): void {
      disposing = true;
    },
    cancelDispose(): void {
      disposing = false;
    },
    finishDispose(): void {
      disposing = false;
      clientPromise = null;
      activeClient = null;
      connectedAt = null;
      lastError = null;
      healthyCache = null;
      lastTransport = null;
      loggedProbeState = null;
    },
    async getStatus(): Promise<CopilotCliStatus> {
      const now = nowFn();
      const baseline: CopilotCliStatus = {
        state: 'disconnected',
        everStarted,
        connectedAt,
        processUptimeMs: Math.round(process.uptime() * 1000),
        nodeVersion: process.versions.node,
        twinPid: process.pid,
        lastError: lastError ?? undefined,
        transport: lastTransport ?? undefined,
        fetchedAt: now,
      };

      const pending = clientPromise;
      if (!pending) return baseline;

      let client: CopilotCliProbeClient;
      try {
        client = await pending;
      } catch (err) {
        return { ...baseline, state: 'error', lastError: { message: errorMessage(err), at: now } };
      }

      if (healthyCache && healthyCache.client === client && now - healthyCache.at <= staleMs) {
        return {
          ...baseline,
          state: 'connected',
          connectedAt: connectedAt ?? healthyCache.at,
          cliVersion: healthyCache.status.version,
          protocolVersion: healthyCache.status.protocolVersion,
          auth: toAuthSummary(healthyCache.auth),
          lastError: undefined,
          transport: undefined,
        };
      }

      const [statusResult, authResult] = await Promise.allSettled([
        withProbeTimeout(client.getStatus(), probeTimeoutMs, 'CLI status probe timed out'),
        withProbeTimeout(client.getAuthStatus(), probeTimeoutMs, 'CLI auth probe timed out'),
      ]);

      const disconnectedReason =
        statusResult.status === 'rejected' && isDisconnectedClientError(statusResult.reason)
          ? statusResult.reason
          : authResult.status === 'rejected' && isDisconnectedClientError(authResult.reason)
            ? authResult.reason
            : null;

      if (disconnectedReason !== null) {
        const probeError = { message: errorMessage(disconnectedReason), at: now };
        if (activeClient === client) {
          healthyCache = null;
          connectedAt = null;
          lastError = probeError;
        }
        if (loggedProbeState !== 'disconnected') {
          loggedProbeState = 'disconnected';
          clog.warn('CLI live status probe observed disconnected transport', {
            err: probeError.message,
            transport: lastTransport,
            ...twinMemorySnapshot(),
          });
        }
        return {
          ...baseline,
          state: 'disconnected',
          everStarted: true,
          connectedAt: null,
          lastError: probeError,
          transport: lastTransport ?? undefined,
        };
      }

      if (statusResult.status === 'rejected') {
        const probeError = { message: errorMessage(statusResult.reason), at: now };
        if (activeClient === client) {
          healthyCache = null;
          lastError = probeError;
        }
        if (loggedProbeState !== 'unknown') {
          loggedProbeState = 'unknown';
          clog.warn('CLI live status probe failed without verified disconnect', {
            err: probeError.message,
            ...twinMemorySnapshot(),
          });
        }
        return { ...baseline, state: 'unknown', lastError: probeError, transport: lastTransport ?? undefined };
      }

      const status = statusResult.value;
      if (activeClient === client) {
        everStarted = true;
        connectedAt ??= now;
        lastError = null;
        lastTransport = null;
        loggedProbeState = null;
      }

      if (authResult.status === 'rejected') {
        const authError = { message: errorMessage(authResult.reason), at: now };
        if (activeClient === client) healthyCache = null;
        clog.warn('CLI auth status probe failed while transport responded', { err: authError.message });
        return {
          ...baseline,
          state: 'connected',
          everStarted: true,
          connectedAt: connectedAt ?? now,
          cliVersion: status.version,
          protocolVersion: status.protocolVersion,
          authError,
          lastError: undefined,
          transport: undefined,
        };
      }

      const auth = authResult.value;
      if (activeClient === client) healthyCache = { client, status, auth, at: now };
      return {
        ...baseline,
        state: 'connected',
        everStarted: true,
        connectedAt: connectedAt ?? now,
        cliVersion: status.version,
        protocolVersion: status.protocolVersion,
        auth: toAuthSummary(auth),
        lastError: undefined,
        transport: undefined,
      };
    },
  };
}

const _statusTracker = createCopilotCliStatusTracker();
let _clientPromise: Promise<CopilotClient> | null = null;
const _liveManagedClients = new Set<CopilotClient>();

/** Return the live spawned Copilot CLI child PID for a managed client, or null
 *  when the client has no spawned child or the child has already exited. */
export function getCopilotClientPid(client: unknown): number | null {
  const child = (client as { cliProcess?: ObservableChildProcess } | null | undefined)?.cliProcess;
  if (!child || child.exitCode != null || child.signalCode != null) return null;
  return typeof child.pid === 'number' && Number.isInteger(child.pid) && child.pid > 0 ? child.pid : null;
}

/** Return the live Copilot CLI child PIDs currently owned by this twin-main process. */
export function getOwnedCopilotCliPids(): number[] {
  const pids = new Set<number>();
  for (const client of _liveManagedClients) {
    const pid = getCopilotClientPid(client);
    if (pid !== null) pids.add(pid);
  }
  return [...pids];
}

/** Clear the cached healthy status probe after account sign-in/switch/logout. */
export function invalidateCopilotAuthCache(): void {
  _statusTracker.invalidateAuthCache();
}

/**
 * Lazily create (and memoize) a single `CopilotClient` for this process.
 *
 * Defaults match what we want:
 *   - useStdio: true        (no TCP port juggling)
 *   - useLoggedInUser: true (CLI authenticates via the OS keychain)
 *   - copilotHome: undefined → CLI uses ~/.copilot, so settings.json,
 *     enabledPlugins, skills, custom agents, MCP discovery are picked up
 *   - autoStart: true       (start() invoked on first createSession)
 *
 * On the first call we explicitly invoke `start()` so that connection
 * failures surface up front rather than at the first `createSession`.
 */
export function getOrCreateCopilotClient(): Promise<CopilotClient> {
  if (_clientPromise) return _clientPromise;
  _clientPromise = (async () => {
    const major = parseInt(process.versions.node.split('.')[0] ?? '0', 10);
    if (major < 24) {
      throw new Error(
        `${ERR_NODE_TOO_OLD_PREFIX}: @github/copilot requires Node.js v24+ (current: ${process.versions.node}). The bundled \`copilot\` CLI imports \`constants\` from \`node:sqlite\`, which is only exported on Node 24+.`,
      );
    }
    if (typeof CopilotClient !== 'function') {
      throw new Error(ERR_SDK_BAD);
    }
    // The 265 MB @github/copilot CLI is excluded from the distributable bundle
    // and installed on demand. Use that validated binary explicitly rather
    // than the SDK's separately downloaded runtime snapshot.
    await requireCopilotCli();
    const cliPath = process.env.COPILOT_CLI_PATH || resolveCopilotCliPath();
    const client = new CopilotClient({
      mode: 'coding-agent',
      runtime: RuntimeConnection.forSpawnedStdio({ path: cliPath }),
      plugins: { builtinDirectories: await discoverBuiltinPluginDirectories(cliPath) },
      observability: { logLevel: 'warning' },
      clientInfo: twinCopilotClientInfo(),
    });
    await client.start();
    _liveManagedClients.add(client);
    const cliPid = _statusTracker.markConnected(client);
    clog.info('CopilotClient connected', { node: process.versions.node, cliPath, cliPid });
    return client;
  })().catch((err) => {
    // Reset so a future call retries (e.g. after the user runs `gh auth login`).
    _clientPromise = null;
    _statusTracker.markStartFailed(err);
    throw err;
  });
  _statusTracker.setClientPromise(_clientPromise);
  return _clientPromise;
}

/** Persistence RPCs use the runtime's home, not a session's configDirectory. */
export async function withCopilotSessionStore<T>(
  configDirectory: string,
  operation: (client: CopilotClient) => Promise<T>,
): Promise<T> {
  if (!process.env.COPILOT_CLI_PATH) await requireCopilotCli();
  const client = new CopilotClient({
    mode: 'coding-agent',
    runtime: RuntimeConnection.forSpawnedStdio({
      path: process.env.COPILOT_CLI_PATH || resolveCopilotCliPath(), baseDirectory: configDirectory,
    }),
    observability: { logLevel: 'warning' },
    clientInfo: twinCopilotClientInfo(),
  });
  try {
    await client.start();
    return await operation(client);
  } finally {
    const errors = await client.stop();
    if (errors.length) {
      clog.warn('session store runtime stop failed', { errors: errors.map(error => error.message) });
      await client.forceStop();
    }
  }
}

// ── Attach clients (forUri) — one per running `copilot --ui-server` ──────────
// Unlike the shared stdio client above (which SPAWNS a headless runtime), these
// CONNECT to an already-running ui-server (a human-visible TUI) so a local
// sub-agent runs in a session the owner can watch + type into. Cached per
// host:port endpoint; NOT stopped on teardown — the ui-server (and the human's
// TUI) own the runtime; twin only disconnects its own session handle.
const _uiClients = new Map<string, Promise<CopilotClient>>();

/** A stopped endpoint must not reuse a disconnected client if its port is recycled. */
export function forgetUiServer(host: string, port: number): void {
  _uiClients.delete(`${host}:${port}`);
}

/** Connect (attach) to an already-running ui-server at host:port via forUri.
 *  Memoized per endpoint. `token` may be null for loopback servers. */
export function connectUiServer(host: string, port: number, token: string | null): Promise<CopilotClient> {
  const key = `${host}:${port}`;
  const existing = _uiClients.get(key);
  if (existing) return existing;
  const p = (async () => {
    const client = new CopilotClient({
      mode: 'coding-agent',
      runtime: RuntimeConnection.forTcp(host, port, token ? { connectionToken: token } : undefined),
      clientInfo: twinCopilotClientInfo(),
    });
    await client.start();
    clog.info('ui-server attach connected', { host, port });
    return client;
  })().catch((err) => {
    _uiClients.delete(key);
    throw err;
  });
  _uiClients.set(key, p);
  return p;
}

/**
 * Probe whether the local Copilot CLI is authenticated. Used at startup to
 * warn (non-fatally) if the user hasn't run `gh auth login` / `copilot
 * /login`. Failure here doesn't crash twin; callers receive the original
 * SDK/runtime error text.
 */
export async function getAuthStatus(): Promise<GetAuthStatusResponse | { isAuthenticated: false; error: string }> {
  try {
    const client = await getOrCreateCopilotClient();
    return await client.getAuthStatus();
  } catch (err) {
    return { isAuthenticated: false, error: remapToUserError((err as Error).message) };
  }
}

/** Process-wide CLI status, surfaced in the SDK debug panel. */
export interface CopilotCliStatus {
  /** Connection state: disconnected / connecting / connected / unknown / error. */
  state: 'disconnected' | 'connecting' | 'connected' | 'unknown' | 'error';
  /** True once getOrCreateCopilotClient() has ever resolved successfully
   *  in this process. Stays true even if we later disconnect — useful to
   *  distinguish "never started" from "started then died". */
  everStarted: boolean;
  /** When start() most recently succeeded (epoch ms), or null when disconnected. */
  connectedAt: number | null;
  /** Process uptime in ms, for a "twin-main has been up for N minutes" line. */
  processUptimeMs: number;
  /** Node.js version we're running on (the CLI's hard floor is v24). */
  nodeVersion: string;
  /** Twin-main process pid (the JS process — NOT the spawned copilot CLI). */
  twinPid: number;
  /** Copilot CLI package version, from CopilotClient.getStatus(). */
  cliVersion?: string;
  /** Negotiated SDK protocol version. */
  protocolVersion?: number;
  /** Auth subset of GetAuthStatusResponse. */
  auth?: {
    isAuthenticated: boolean;
    authType?: GetAuthStatusResponse['authType'];
    host?: string;
    login?: string;
    statusMessage?: string;
  };
  /** Non-transport auth probe error while the CLI transport itself responded. */
  authError?: { message: string; at: number };
  /** Safe child-exit or transport-close diagnostic, when observed. */
  transport?: CopilotCliTransportDiagnostic;
  /** Most recent start() or live probe failure, if any. */
  lastError?: { message: string; at: number };
  /** When this status object was assembled (epoch ms). */
  fetchedAt: number;
}

/**
 * Snapshot of the SDK CLI process state for the debug panel.
 *
 * Never throws — live transport disconnect surfaces as `state: 'disconnected'`,
 * non-disconnect status probe failure as `state: 'unknown'`, and startup
 * failure as `state: 'error'`. Only healthy probes are cached briefly.
 */
export async function getCopilotCliStatus(): Promise<CopilotCliStatus> {
  return _statusTracker.getStatus();
}

export interface DisposableCopilotClient {
  stop(): Promise<Error[]>;
  forceStop(): Promise<void>;
}

/**
 * Stop one managed CopilotClient: attempt graceful `stop()` first; if graceful
 * shutdown returns errors or throws (e.g. a wedged CLI subprocess), escalate to
 * `forceStop()`. A resolved `forceStop()` with no live spawned child confirms
 * termination and completes cleanly; a failed `forceStop()` or surviving child
 * fails closed.
 */
export async function stopManagedCopilotClient(
  client: DisposableCopilotClient,
  key = 'direct',
  isAlive: (pid: number) => boolean = isPidAlive,
  stopTimeoutMs = CLI_GRACEFUL_STOP_TIMEOUT_MS,
): Promise<void> {
  // Capture the spawned child handle before stop(): SDK stop() may clear
  // cliProcess on a kill() error without populating unexitedCliProcess.
  const child = (client as unknown as { cliProcess?: ObservableChildProcess }).cliProcess;
  let stopFailure: unknown;
  try {
    const errors = await withProbeTimeout(
      client.stop(),
      stopTimeoutMs,
      `CopilotClient graceful stop timed out after ${stopTimeoutMs}ms`,
    );
    if (!errors.length) return;
    stopFailure = new AggregateError(errors, 'Copilot runtime graceful stop returned errors');
    clog.warn('CopilotClient graceful stop failed; escalating to forceStop', {
      key,
      errors: errors.map(errorMessage),
    });
  } catch (err) {
    stopFailure = err;
    clog.warn('CopilotClient graceful stop threw; escalating to forceStop', {
      key,
      err: errorMessage(err),
    });
  }

  try {
    await client.forceStop();
  } catch (forceErr) {
    clog.error('CopilotClient forceStop failed', {
      key,
      err: errorMessage(forceErr),
      gracefulStopErr: errorMessage(stopFailure),
    });
    throw new AggregateError([stopFailure, forceErr], 'Copilot runtime shutdown failed');
  }

  if (child && child.exitCode == null && child.signalCode == null
    && typeof child.pid === 'number' && isAlive(child.pid)) {
    const aliveErr = new Error(`Copilot CLI subprocess (pid ${child.pid}) remained alive after forceStop`);
    clog.error('CopilotClient subprocess remained alive after forceStop', { key, cliPid: child.pid });
    throw new AggregateError([stopFailure, aliveErr], 'Copilot runtime shutdown failed');
  }

  clog.warn('CopilotClient forceStop succeeded after graceful stop failure', { key });
}

/**
 * Best-effort shutdown — disconnect the SDK client (terminates the `copilot`
 * CLI subprocess). Live `CopilotSession` references should be disconnected
 * first by their owners (the workers); this only tears down the shared
 * client itself.
 */
export async function disposeCopilotClient(strict = false): Promise<void> {
  const directEntry = _clientPromise;
  if (!directEntry) return;
  let directDisposed = false;
  _statusTracker.beginDispose();
  try {
    let client: CopilotClient | undefined;
    try {
      client = await directEntry;
    } catch (startErr) {
      if (_clientPromise === directEntry) throw startErr;
      directDisposed = true;
      return;
    }
    try {
      await stopManagedCopilotClient(client, 'direct');
    } finally {
      _liveManagedClients.delete(client);
      resetDiscoveredCliMcpServers();
    }
    directDisposed = true;
    if (_clientPromise === directEntry) _clientPromise = null;
    clog.info('CopilotClient stopped');
  } catch (err) {
    clog.warn('CopilotClient stop threw', { err: (err as Error).message });
    if (strict) throw err;
  } finally {
    if (directDisposed) {
      if (_clientPromise === directEntry) _clientPromise = null;
      _statusTracker.finishDispose();
    } else {
      _statusTracker.cancelDispose();
    }
  }
}
