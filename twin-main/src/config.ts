// Per-instance config loaded from data/config.json (port-keyed via --data flag).
//
// Source: either (a) user imports a twin-bundle.zip via /onboard, or (b) user
// edits the JSON directly (advanced). The bundle import is the supported path.

import { promises as fs, statSync } from 'node:fs';
import { randomUUID } from 'node:crypto';
import { resolve } from 'node:path';
import { cwd } from 'node:process';
import { userInfo, hostname } from 'node:os';
import { log } from './log.js';
import {
  DEFAULT_WORKING_HOURS,
  resolveWorkingHoursConfig,
  validateWorkingHoursConfig,
  type ResolvedWorkingHoursConfig,
  type WorkingHoursConfig,
  type WorkingHoursOverride,
} from './working-hours.js';
export {
  DEFAULT_WORKING_HOURS,
  resolveWorkingHoursConfig,
  validateWorkingHoursConfig,
  type ResolvedWorkingHoursConfig,
  type WorkingHoursConfig,
  type WorkingHoursOverride,
} from './working-hours.js';
import JSZip from 'jszip';
import { z } from 'zod';
import type { TwinConfigManifestInput } from '../../protocol/twin-config.js';
import type { StoredMessageCheckConfig } from './agent/message-checks.js';
import {
  resolveSandboxPolicy,
  validateSandboxOverride,
  type ResolvedSandboxPolicy,
  type SandboxConversationOverride,
  type SandboxOverride,
} from './agent/sandbox.js';
export {
  resolveSandboxPolicy,
  validateSandboxOverride,
  type ResolvedSandboxPolicy,
  type SandboxConversationOverride,
  type SandboxOverride,
} from './agent/sandbox.js';

/**
 * Root directory for runtime data (sqlite db, logs, sdk-events, etc.).
 *
 * Defaults to `<cwd>/data` and is overwritten by `configureRepoDataDir()`
 * during boot once the `--data` CLI flag is parsed. Consumers that need
 * a derived path (e.g. `<REPO_DATA_DIR>/sdk-events`) should compute it
 * via a getter function rather than caching the result at module load.
 */
export let REPO_DATA_DIR = resolve(cwd(), 'data');

export function configureRepoDataDir(dir: string): void {
  REPO_DATA_DIR = resolve(dir);
}

/** Persisted on disk as `data/config.json`. */
export interface AgentConfig {
  version: 1;
  /** AAD object id of the bot owner — must match the OID the user signs in as. */
  ownerOid: string;
  /** UPN of the bot owner, for display only. */
  ownerUpn: string;
  /** Human-friendly bot name shown in /portal. */
  displayName: string;
  /** AAD app id of the Bot Framework registration (NOT the portal app reg). */
  botAppId: string;
  /** Relay base URL — ws(s) scheme. e.g. wss://my-twin-relay.azurewebsites.net */
  relayUrl: string;
  /** HTTPS base URL of the shared-relay portal (for opening the portal). */
  relayPublicBaseUrl: string;
  /** AAD tenant the owner belongs to. */
  aadTenantId: string;
  /** The shared app reg client id (used for portal sign-in AND relay token). */
  aadAudience: string;
  /** Resource scope to request from AAD for the WS token. */
  aadScope: string;
  /** When the bundle was issued (ms since epoch). */
  createdAt: number;
  /** OID of the user who downloaded the bundle (for audit). */
  issuedTo?: string;
  /** When this agent imported the bundle (ms since epoch). */
  importedAt: number;

  // -------- Optional runtime fields (NOT in bundle; default values at load) -----
  /** Default Copilot model alias. Optional in agent frontmatter. */
  model?: string;
  /** Per-bot channel defaults, loaded only from local-overrides.json. */
  channelAgentDefaults?: Record<string, string>;
  /** Optional terminus hub for sub-agent dispatch. */
  terminus?: TerminusConfig;
  /** Bot-global non-owner risk detection and block enforcement. */
  riskProtection?: RiskProtectionOverride;
  memberRefresh?: MemberRefreshOverride;
}

export interface MemberRefreshOverride {
  ownerOnlyRetryHours?: number;
  refreshIntervalHours?: number;
}

export interface TerminusConfig {
  enabled: boolean;
  /** Terminus hub base URL, e.g. http://localhost:9000. */
  httpBase: string;
  /** userId sent in the socket.io auth payload. */
  userId: string;
}

/**
 * Built-in terminus defaults so a single-user laptop works out of the box
 * with NO `local-overrides.json`. The common case is a terminus hub running
 * locally (`terminus-agent serve` → port 9000) for the same OS user, so we
 * default to that and treat the override file as purely optional.
 *
 * `userId`: the hub's `/web` handshake rejects an empty userId, but for a
 * single-tenant local hub the value is arbitrary — it's used only for
 * browser room-joining (skipped for `role:'mcp-host'`) and logging, and the
 * hub returns ALL machines regardless of user. So we derive a stable
 * non-empty id from the OS user; the owner never has to supply their email.
 */
export const DEFAULT_TERMINUS_HTTP_BASE = 'http://localhost:9000';

export function defaultTerminusUserId(): string {
  try {
    const u = userInfo().username?.trim();
    if (u) return u;
  } catch { /* userInfo can throw on exotic environments — fall through */ }
  return hostname() || 'twin';
}

/**
 * Fill a (possibly partial / absent) terminus config with the built-in
 * defaults. Lets an override specify just the field it cares about — e.g.
 * `{ "terminus": { "httpBase": "http://other-host:9000" } }`, or
 * `{ "terminus": { "enabled": false } }` to opt out — while everything
 * unspecified falls back to the local-hub defaults.
 */
export function resolveTerminusConfig(partial?: Partial<TerminusConfig>): TerminusConfig {
  return {
    enabled: partial?.enabled ?? true,
    httpBase: partial?.httpBase?.trim() || DEFAULT_TERMINUS_HTTP_BASE,
    userId: partial?.userId?.trim() || defaultTerminusUserId(),
  };
}

export interface ConfigPaths {
  /** `<dataDir>/config.json` */
  configPath: string;
  /** `<dataDir>/bot-icon.png` — color icon imported from the bot bundle. */
  botIconPath: string;
  /** `<dataDir>/local-overrides.json` — per-laptop fields that the bundle
   *  intentionally omits (terminus URL, model override). Owner-managed.
   *  Survives `/api/reset` and bundle re-import. */
  overridesPath: string;
  /** `<dataDir>/token-cache.json` */
  tokenCachePath: string;
  /** `<dataDir>/twin.db` — sqlite database path. */
  dbPath: string;
  /** `<dataDir>/logs` — JSONL log dir. */
  logsDir: string;
  /** `<dataDir>/custom-main-prompt.md` — owner-editable overlay appended to
   *  the (read-only) default Twin persona at compose time. Per-bot (per data
   *  dir), survives bundle re-import. Empty/missing → no overlay section. */
  customMainPromptPath: string;
  /** Directory itself (created if missing). */
  dataDir: string;
}

export function resolveConfigPaths(dataDir: string): ConfigPaths {
  return {
    dataDir,
    configPath: resolve(dataDir, 'config.json'),
    botIconPath: resolve(dataDir, 'bot-icon.png'),
    overridesPath: resolve(dataDir, 'local-overrides.json'),
    tokenCachePath: resolve(dataDir, 'token-cache.json'),
    dbPath: resolve(dataDir, 'twin.db'),
    logsDir: resolve(dataDir, 'logs'),
    customMainPromptPath: resolve(dataDir, 'custom-main-prompt.md'),
  };
}

/**
 * Fields the laptop owner may layer on top of the bundle-issued config.
 * Bundles MUST stay portable across machines — they cannot embed a laptop's
 * terminus URL, so the owner drops `local-overrides.json` into the data dir
 * once and the file persists across `/api/reset` and bundle re-imports.
 *
 * Schema: a shallow `Partial<AgentConfig>` restricted to the keys below.
 * Anything else in the file is logged + ignored.
 */
export interface LocalOverrides {
  /** Baseline for the main agent on a freshly onboarded client. */
  mainAgentDefaultMode?: 'interactive';
  /** Start this bot when the user signs in to Windows. Read by `twin autostart`,
   *  which is launched from a single Startup-folder shortcut. Absent means the
   *  user has not decided yet and the default (on) applies; an explicit `false`
   *  is an opt-out we must never silently undo. */
  autoStart?: boolean;
  /** Explicit per-laptop opt-in/out. Off by default; never carried in an identity bundle. */
  autoUpdate?: boolean;
  autoUpdateChannel?: 'stable' | 'preview';
  /** Preferred Local Console landing tab when opening the bare Console root. */
  consoleHomeTab?: ConsoleHomeRoute;
  /** Preferred Local Console theme (mode + accent) shared across browsers. */
  consoleTheme?: ConsoleThemeConfig;
  /** Latest Teams app package version (manifest.json version) the owner has confirmed uploaded. */
  acknowledgedTeamsAppVersion?: string;
  /** Latest Teams app package version for which the owner dismissed the Console banner. */
  dismissedTeamsAppVersion?: string;
  /** When shortcuts were first created for this bot. Its presence — not the
   *  shortcuts' — is what stops us re-creating them, so a user who deletes a
   *  shortcut does not get it back on the next boot. */
  shortcutsBootstrappedAt?: number;
  /** Partial terminus override — any unspecified field falls back to the
   *  built-in defaults via `resolveTerminusConfig`. */
  terminus?: Partial<TerminusConfig>;
  model?: string;
  /** Bare Teams channel id -> pre-defined Copilot agent name. */
  channelAgentDefaults?: Record<string, string>;
  /** Per-laptop "keep this Dev Box awake" toggle. When enabled, twin-main runs
   *  an in-process keep-warm loop against the DevCenter dataplane on boot. */
  keepWarm?: KeepWarmOverride;
  /** When true, new conversations automatically get a webhook token
   *  generated (enabled) on first message. */
  autoGuildWebhook?: boolean;
  /** List of builtin MCP server IDs to auto-enable on new conversations.
   *  E.g. ["workiq"]. Defaults to [] (opt-in). */
  autoEnabledBuiltinMcp?: string[];
  /** Global default for the per-chat "Track Twin sub-agents in Teams" toggle.
   *  `on`/`off` OVERRIDE every chat; `per-conv` falls back to each chat's own
   *  toggle. Defaults to `per-conv` (see resolveSubagentTrackerMode). Set via the
   *  console Settings page or `PUT /api/twin/subagent-tracker/config`. */
  subagentTracker?: SubagentTrackerOverride;
  /** Independent global tracker for Copilot built-in/native child agents. */
  copilotSubagentTracker?: CopilotSubagentTrackerOverride;
  /** Main-turn task cards. Unset follows the update-channel default. */
  mainAgentTracker?: MainAgentTrackerOverride;
  /** Global message-processing policy. `sequential`/`steering` override every
   *  chat; `per-conv` uses each chat's persisted setting. */
  messageProcessing?: GlobalMessageProcessingOverride;
  messageChecks?: StoredMessageCheckConfig;
  /** Global "message editing" toggle. When `enabled: true`, the response-format
   *  edit instructions are appended so the agent may revise its earlier Teams
   *  messages; when off (default) it only sends new messages. Set via the
   *  console status page or `PUT /api/twin/message-editing/config`. */
  messageEditing?: MessageEditingOverride;
  /** Bot-wide product feedback, enabled unless explicitly turned off by the owner. */
  feedback?: { enabled?: boolean };
  /** Bot-wide first-mention Guardrail Setup Card prompt for new non-1:1 chats/channels. Enabled by default. */
  guardrailSetupPrompt?: { enabled?: boolean };
  /** Global personal 1:1 handoff route. Off by default. */
  personalFork?: PersonalForkOverride;
  /** Thread owner 1:1 messages into independent Teams/Copilot sessions. Off by default. */
  personalThreads?: PersonalThreadsOverride;
  /** Global suggested replies (default AI); mentions are group/channel-only. */
  mentionCompose?: MentionComposeOverride;
  /** Bot-global Twin Peer Network opt-in. Missing/false preserves the
   * pre-Peer Teams and Twin Fleet behavior. */
  twinPeerNetwork?: TwinPeerNetworkOverride;
  /** Local experimental session collaboration. Default off; restart to apply. */
  twinPeerV2?: { enabled?: boolean };
  autoMemory?: { enabled?: boolean; captureEnabled?: boolean; dreamEnabled?: boolean };
  workspace?: { enabled?: boolean; captureEnabled?: boolean; dreamEnabled?: boolean };
  /** Local history folder metadata and guidance. Unset follows the update-channel default. */
  localHistory?: { enabled?: boolean };
  /** Global "monologue filter" toggle. The main agent's raw
   *  assistant.message text sometimes carries LLM monologue / process
   *  narration as plain prose instead of (or interleaved with) a validated
   *  JSON response envelope. When `enabled` is anything but explicit
   *  `false` (i.e. unset/absent → DEFAULT ON), an assistant.message that
   *  never resolves to a valid JSON envelope ANYWHERE in it (pure
   *  monologue / process prose, no envelope at all) is filtered out
   *  — never sent to Teams / test chats — instead of being posted verbatim.
   *  Any message that DOES contain one or more valid JSON envelopes is
   *  always delivered, regardless of this toggle (surrounding prose around
   *  a valid envelope is — and always was — dropped independent of this
   *  toggle; that part is not new). Explicit `{ enabled: false }` restores
   *  the legacy prose fallback for compatibility/debugging: plain-text-only
   *  replies are posted as-is. Set via the console status page or
   *  `PUT /api/twin/monologue-filter/config`. */
  monologueFilter?: MonologueFilterOverride;
  /** Global stale local-`copilot --ui-server` reaper. When `enabled` (default
   *  TRUE), a periodic sweep closes attended sub-agent ui-server windows that
   *  have been idle longer than `maxIdleHours` (default 24) — releasing twin's
   *  hold, terminating the detached copilot process, and pruning its
   *  `local_ui_servers` row. Set via the console status page or
   *  `PUT /api/twin/ui-server-reaper/config`. */
  uiServerReaper?: UiServerReaperOverride;
  /** Per-laptop local sub-agent launch mode. Absent fields keep the attended
   * default and Twin's bundled Copilot CLI shim; this never belongs in a
   * portable bundle. */
  localSubagent?: LocalSubagentOverride;
  /** Main-session launch defaults; new runtimes read these, existing ones retain their mode. */
  mainSession?: LocalSubagentOverride;
  /** Optional Agency wrapper for local headless Copilot runtimes. */
  localAgentRuntime?: {
    agencyTargets?: 'off' | 'main' | 'subagents' | 'both';
    agencyExecutable?: string;
  };
  /** Global "reaction acknowledge" toggle (reaction-ack feature). When a NEW
   *  inbound Teams user message arrives, twin-main can immediately add an emoji
   *  reaction to THAT message as a lightweight, pure-code ack — independent of
   *  and BEFORE the LLM/agent turn. `mode` gates where it fires:
   *    - 'always'  → ack in both chats AND channels (DEFAULT; unknown/empty → this)
   *    - 'off'     → never ack
   *    - 'chat'    → ack only in 1:1 / group chats
   *    - 'channel' → ack only in channels
   *  `emoji` selects which reaction: a connector reaction-type from the curated
   *  REACTION_CATALOG (see agent/reaction-ack.ts) or 'random' to pick uniformly
   *  from the whole catalog on each ack (DEFAULT 'random'). Set via the console
   *  status page or `PUT /api/twin/reaction-ack/config` — persisted here and
   *  applied live (no restart), mirroring the monologue-filter global default. */
  reactionAck?: ReactionAckOverride;
  /** Master switch and auto-block threshold for global user risk
   *  protection. One explicit `enabled:false` disables prompt detection,
   *  counting, automatic blocking, and block interception together. */
  riskProtection?: RiskProtectionOverride;
  /** Message-triggered roster intervals; each defaults to 24 hours. */
  memberRefresh?: MemberRefreshOverride;
  /** Automatically disable inactive chats/channels; applies live from Settings. */
  inactiveConversations?: Partial<InactiveConversationsConfig>;
  /** Automatically evict idle conversation workers from RAM/CLI; applies live from Settings. */
  idleWorkerEviction?: Partial<IdleWorkerEvictionConfig>;
  /** Working hours with 24/7 exceptions for named people and bots (#552). */
  workingHours?: WorkingHoursOverride;
  /** Copilot SDK native OS-level command & MCP sandbox configuration (MXC / Seatbelt / bwrap). */
  sandbox?: SandboxOverride;
}

export const DEFAULT_IDLE_WORKER_EVICTION = {
  enabled: true,
  maxLoadedWorkers: 20,
} as const;

export const idleWorkerEvictionConfigSchema = z.object({
  enabled: z.boolean(),
  maxLoadedWorkers: z.number().int().min(1).max(500),
}).strict();
export type IdleWorkerEvictionConfig = z.infer<typeof idleWorkerEvictionConfigSchema>;

export function resolveIdleWorkerEvictionConfig(
  raw?: Partial<IdleWorkerEvictionConfig> | null,
): IdleWorkerEvictionConfig {
  const input = raw && typeof raw === 'object' ? raw as Record<string, unknown> : {};
  const enabled = idleWorkerEvictionConfigSchema.shape.enabled.safeParse(input.enabled);
  const maxLoadedWorkers = idleWorkerEvictionConfigSchema.shape.maxLoadedWorkers.safeParse(input.maxLoadedWorkers);
  return {
    enabled: enabled.success ? enabled.data : DEFAULT_IDLE_WORKER_EVICTION.enabled,
    maxLoadedWorkers: maxLoadedWorkers.success ? maxLoadedWorkers.data : DEFAULT_IDLE_WORKER_EVICTION.maxLoadedWorkers,
  };
}

export async function patchLocalOverridesIdleWorkerEviction(
  paths: ConfigPaths,
  patch: Partial<IdleWorkerEvictionConfig>,
  beforeWrite?: () => void,
): Promise<IdleWorkerEvictionConfig> {
  const parsed = idleWorkerEvictionConfigSchema.partial().parse(patch);
  let resolved: IdleWorkerEvictionConfig = resolveIdleWorkerEvictionConfig(parsed);
  await updateConsoleOverrides(paths, existing => {
    resolved = resolveIdleWorkerEvictionConfig({ ...existing.idleWorkerEviction, ...parsed });
    return { idleWorkerEviction: resolved };
  }, beforeWrite);
  log.info('[config] idle worker eviction patched', { path: paths.overridesPath, ...resolved });
  return resolved;
}

export const inactiveConversationsConfigSchema = z.object({
  enabled: z.boolean(),
  idleDays: z.number().int().min(1).max(3650),
}).strict();
export type InactiveConversationsConfig = z.infer<typeof inactiveConversationsConfigSchema>;

export async function patchLocalOverridesInactiveConversations(
  paths: ConfigPaths,
  config: InactiveConversationsConfig,
  beforeWrite?: () => void,
): Promise<InactiveConversationsConfig> {
  const resolved = inactiveConversationsConfigSchema.parse(config);
  await updateConsoleOverrides(paths,
    existing => ({ inactiveConversations: { ...existing.inactiveConversations, ...resolved } }), beforeWrite);
  log.info('[config] inactive conversations patched', { path: paths.overridesPath, ...resolved });
  return resolved;
}

export interface KeepWarmOverride {
  enabled?: boolean;
}

export type SuggestedActionsMode = 'off' | 'at' | 'ai';
export interface MentionComposeOverride {
  mode?: SuggestedActionsMode;
  /** Compatibility with the original fixed-button opt-in. */
  enabled?: boolean;
}

export interface TwinPeerNetworkOverride {
  enabled?: boolean;
  /** Last successful Relay eligibility response, not the user's preference. */
  eligible?: boolean;
}

const twinPeerNetworkSchema = z.object({
  enabled: z.boolean().optional(),
  eligible: z.boolean().optional(),
}).passthrough().optional();

export function resolveSuggestedActionsMode(override?: MentionComposeOverride): SuggestedActionsMode {
  if (override?.mode === 'off' || override?.mode === 'at' || override?.mode === 'ai') return override.mode;
  if (override?.enabled === false) return 'off';
  if (override?.enabled === true) return 'at';
  return 'ai';
}

export async function patchLocalOverridesSuggestedActions(
  paths: ConfigPaths,
  mode: SuggestedActionsMode,
  beforeWrite?: () => void,
): Promise<void> {
  await updateConsoleOverrides(paths, existing => {
    const { enabled: _legacy, ...rest } = existing.mentionCompose ?? {};
    return { mentionCompose: { ...rest, mode } };
  }, beforeWrite);
  log.info('[config] suggested actions patched', { path: paths.overridesPath, mode });
}

/** Global sub-agent tracker default. `on`/`off` win over every chat's per-chat
 *  toggle; `per-conv` defers to it. Default: `per-conv`. */
export type SubagentTrackerMode = 'on' | 'off' | 'per-conv';
export const DEFAULT_SUBAGENT_TRACKER_MODE: SubagentTrackerMode = 'per-conv';
export const ProgressVisibilitySchema = z.enum(['owner', 'public']);
export type ProgressVisibility = z.infer<typeof ProgressVisibilitySchema>;
export type ProgressTrackerSetting = 'main-agent-tracker' | 'subagent-tracker' | 'copilot-subagent-tracker';
export interface MainAgentTrackerOverride {
  enabled?: boolean;
  visibility?: ProgressVisibility;
}
export interface SubagentTrackerOverride {
  mode?: SubagentTrackerMode;
  visibility?: ProgressVisibility;
}

/** Copilot built-in sub-agent cards are a separate, bot-wide opt-in. */
export type CopilotSubagentTrackerMode = 'on' | 'off';
export const DEFAULT_COPILOT_SUBAGENT_TRACKER_MODE: CopilotSubagentTrackerMode = 'off';
export interface CopilotSubagentTrackerOverride {
  mode?: CopilotSubagentTrackerMode;
  visibility?: ProgressVisibility;
}

export function resolveProgressVisibility(visibility: ProgressVisibility | undefined): ProgressVisibility {
  return ProgressVisibilitySchema.optional().parse(visibility) ?? 'owner';
}

/** `steering` keeps the old behavior of inheriting each chat's steering profile. */
export type GlobalMessageProcessingMode =
  | 'sequential' | 'steering-open' | 'steering-guarded' | 'per-conv' | 'steering';
export const DEFAULT_GLOBAL_MESSAGE_PROCESSING_MODE: GlobalMessageProcessingMode = 'steering-guarded';
export interface GlobalMessageProcessingOverride {
  mode?: GlobalMessageProcessingMode;
}

/** Global message-editing default. Off by default: the agent only sends new
 *  messages (never edits earlier ones) unless the owner turns this on. */
export const DEFAULT_MESSAGE_EDITING_ENABLED = false;
export interface MessageEditingOverride {
  enabled?: boolean;
}

/** Personal handoff routing and fresh Copilot session creation are opt-in. */
export const DEFAULT_PERSONAL_FORK_CREATE_COPILOT_SESSION = false;
export interface PersonalForkOverride {
  enabled?: boolean;
  createCopilotSession?: boolean;
}

/** Owner 1:1 messages use one Teams reply thread and Copilot session per root. */
export interface PersonalThreadsOverride {
  enabled?: boolean;
}

/** Global monologue-filter default. ON by default: a reply that never
 *  resolves to a valid JSON response envelope (pure monologue /
 *  process prose) is filtered out instead of posted. Explicit `enabled:
 *  false` restores the legacy prose fallback (plain-text delivered as-is)
 *  for compatibility/debugging. */
export const DEFAULT_MONOLOGUE_FILTER_ENABLED = true;

/** Tri-state global monologue mode (supersedes the legacy on/off boolean):
 *   - `on` (DEFAULT) — filter interim bare-prose monologue; deliver only the
 *     turn's final block. Byte-identical to the legacy `enabled:true`.
 *   - `off` — post every bare-prose block as-is and keep it. Byte-identical to
 *     the legacy `enabled:false`.
 *   - `auto-delete` — post interim monologue live (like `off`) so the user sees
 *     the progress trail, then best-effort DELETE those interim messages once
 *     the turn's real reply lands (or at turn end if none did). The real reply
 *     itself is delivered by the exact same path as `on`/`off` — never edited,
 *     held, or consumed by the sweep. */
export type MonologueFilterMode = 'on' | 'off' | 'auto-delete';
export const DEFAULT_MONOLOGUE_FILTER_MODE: MonologueFilterMode = 'on';
export interface MonologueFilterOverride {
  /** Legacy on/off boolean, kept for backward compatibility with overrides
   *  files written before the tri-state existed (true→'on', false→'off').
   *  Superseded by `mode` when a valid `mode` is present. */
  enabled?: boolean;
  /** Tri-state mode (`on` | `off` | `auto-delete`). When present + valid it
   *  wins over the legacy `enabled` boolean. */
  mode?: MonologueFilterMode;
}

/** Global default for the stale local ui-server reaper. Default ON: idle
 *  attended sub-agent windows are closed after `maxIdleHours` so they don't
 *  accumulate. This is the deliberate exception to "twin never auto-closes a
 *  session" — it only reaps ones UNTOUCHED for > maxIdleHours (a just-finished
 *  session stays resumable for the whole window). */
export interface UiServerReaperConfig {
  enabled: boolean;
  maxIdleHours: number;
  intervalMinutes: number;
}
export const DEFAULT_UI_SERVER_REAPER: UiServerReaperConfig = {
  enabled: true,
  maxIdleHours: 24,
  intervalMinutes: 60,
};
export interface UiServerReaperOverride {
  enabled?: boolean;
  maxIdleHours?: number;
  intervalMinutes?: number;
}

/** Local sub-agents open an attended `copilot --ui-server` by default. An
 * explicit false runs the shared headless SDK runtime instead. `command` is
 * executable/path only (kept for persisted-settings compatibility);
 * `additionalArgs` is a separate argument string parsed by the launch resolver. */
export interface LocalSubagentOverride {
  attended?: boolean;
  command?: string;
  additionalArgs?: string;
}

export interface LocalSubagentConfig {
  attended: boolean;
  command?: string;
  additionalArgs?: string;
  /** Hand-edited local-overrides can be malformed. Keep that visible to the
   * launch resolver rather than treating it as an absent/default setting. */
  error?: string;
}

export const DEFAULT_LOCAL_SUBAGENT_ATTENDED = true;

export const LocalAgentRuntimeSchema = z.object({
  agencyTargets: z.enum(['off', 'main', 'subagents', 'both']).default('off'),
  agencyExecutable: z.string().trim().optional(),
});

/** Fill absent local-sub-agent fields without writing defaults to disk. */
export function resolveLocalSubagentConfig(
  override: LocalSubagentOverride | undefined,
  defaultAttended = DEFAULT_LOCAL_SUBAGENT_ATTENDED,
): LocalSubagentConfig {
  const errors: string[] = [];
  if (override?.attended !== undefined && typeof override.attended !== 'boolean') {
    errors.push('attended must be a boolean');
  }
  if (override?.command !== undefined && typeof override.command !== 'string') {
    errors.push('command must be a string');
  }
  if (override?.additionalArgs !== undefined && typeof override.additionalArgs !== 'string') {
    errors.push('additionalArgs must be a string');
  }
  const command = typeof override?.command === 'string' ? override.command.trim() : '';
  const additionalArgs = typeof override?.additionalArgs === 'string' ? override.additionalArgs.trim() : '';
  return {
    attended: typeof override?.attended === 'boolean' ? override.attended : defaultAttended,
    ...(command ? { command } : {}),
    ...(additionalArgs ? { additionalArgs } : {}),
    ...(errors.length ? { error: `LOCAL_SUBAGENT_CONFIG_INVALID: ${errors.join('; ')}` } : {}),
  };
}

/** Global "reaction acknowledge" mode (reaction-ack feature). Controls whether
 *  twin-main auto-reacts to inbound Teams messages, and where. DEFAULT 'always';
 *  any unknown/empty value resolves to 'always' (see resolveReactionAckMode). */
export type ReactionAckMode = 'always' | 'off' | 'chat' | 'channel';
export const DEFAULT_REACTION_ACK_MODE: ReactionAckMode = 'always';

/** Default emoji setting for the auto-ack: 'random' picks uniformly from the
 *  whole curated catalog on each ack. May instead be a specific connector
 *  reaction-type from REACTION_CATALOG (see agent/reaction-ack.ts). */
export const DEFAULT_REACTION_ACK_EMOJI = 'random';

export interface ReactionAckOverride {
  /** Where to ack: always | off | chat | channel. Default 'always'. */
  mode?: ReactionAckMode;
  /** A catalog reaction-type or 'random'. Default 'random'. */
  emoji?: string;
}

export interface RiskProtectionConfig {
  enabled: boolean;
  threshold: number;
}

export interface RiskProtectionOverride {
  enabled?: boolean;
  threshold?: number;
}

export const MAX_RISK_THRESHOLD = 1000;
export const RISK_BLOCK_THRESHOLD = 30;

export const DEFAULT_RISK_PROTECTION: RiskProtectionConfig = {
  enabled: true,
  threshold: RISK_BLOCK_THRESHOLD,
};

export function resolveRiskProtectionConfig(
  override: RiskProtectionOverride | undefined,
): RiskProtectionConfig {
  const threshold = override?.threshold ?? RISK_BLOCK_THRESHOLD;
  if (!Number.isInteger(threshold) || threshold < 1 || threshold > MAX_RISK_THRESHOLD) {
    throw new Error(`Risk threshold must be an integer between 1 and ${MAX_RISK_THRESHOLD}`);
  }
  return {
    enabled: override?.enabled !== false,
    threshold,
  };
}

export async function readRiskProtectionConfig(paths: ConfigPaths): Promise<RiskProtectionConfig> {
  const existing = await readLocalOverrides(paths);
  return resolveRiskProtectionConfig(existing?.riskProtection);
}

export async function patchLocalOverridesRiskProtection(
  paths: ConfigPaths,
  patch: RiskProtectionOverride,
): Promise<RiskProtectionConfig> {
  const existing = (await readLocalOverrides(paths)) ?? {};
  const riskProtection: RiskProtectionOverride = {
    ...(existing.riskProtection ?? {}),
    ...patch,
  };
  const resolved = resolveRiskProtectionConfig(riskProtection);
  const next: LocalOverrides = { ...existing, riskProtection: resolved };
  await fs.mkdir(paths.dataDir, { recursive: true });
  await fs.writeFile(paths.overridesPath, JSON.stringify(next, null, 2) + '\n', 'utf8');
  log.info('[config] local-overrides riskProtection patched', {
    path: paths.overridesPath,
    enabled: resolved.enabled,
    threshold: resolved.threshold,
  });
  return resolved;
}

export async function readWorkingHoursConfig(paths: ConfigPaths): Promise<ResolvedWorkingHoursConfig> {
  const existing = await readLocalOverrides(paths);
  return resolveWorkingHoursConfig(existing?.workingHours);
}

export async function patchLocalOverridesWorkingHours(
  paths: ConfigPaths,
  config: WorkingHoursConfig | ((existing: WorkingHoursOverride | undefined) => WorkingHoursConfig),
  beforeWrite?: () => void,
): Promise<WorkingHoursConfig> {
  if (typeof config !== 'function') {
    const validated = validateWorkingHoursConfig(config);
    await updateConsoleOverrides(paths, () => ({ workingHours: validated }), beforeWrite);
    log.info('[config] local-overrides workingHours patched', {
      path: paths.overridesPath,
      enabled: validated.enabled,
      timeZone: validated.timeZone,
      days: validated.days,
      start: validated.start,
      end: validated.end,
      allowedPeople: validated.allowedPeople.length,
      allowedBots: validated.allowedBots.length,
    });
    return validated;
  }
  const saved = await updateConsoleOverrides(paths, existing => {
    const validated = validateWorkingHoursConfig(config(existing.workingHours));
    return { workingHours: validated };
  }, beforeWrite);
  const validated = saved.workingHours;
  log.info('[config] local-overrides workingHours patched', {
    path: paths.overridesPath,
    enabled: validated.enabled,
    timeZone: validated.timeZone,
    days: validated.days,
    start: validated.start,
    end: validated.end,
    allowedPeople: validated.allowedPeople.length,
    allowedBots: validated.allowedBots.length,
  });
  return validated;
}

export const OVERRIDE_KEYS: ReadonlyArray<keyof LocalOverrides> = ['mainAgentDefaultMode', 'autoStart', 'autoUpdate', 'autoUpdateChannel', 'consoleHomeTab', 'consoleTheme', 'acknowledgedTeamsAppVersion', 'dismissedTeamsAppVersion', 'shortcutsBootstrappedAt', 'terminus', 'model', 'channelAgentDefaults', 'keepWarm', 'autoGuildWebhook', 'autoEnabledBuiltinMcp', 'subagentTracker', 'copilotSubagentTracker', 'mainAgentTracker', 'messageProcessing', 'messageChecks', 'messageEditing', 'feedback', 'guardrailSetupPrompt', 'personalFork', 'personalThreads', 'mentionCompose', 'twinPeerNetwork', 'twinPeerV2', 'autoMemory', 'workspace', 'localHistory', 'monologueFilter', 'uiServerReaper', 'localSubagent', 'mainSession', 'localAgentRuntime', 'reactionAck', 'riskProtection', 'memberRefresh', 'inactiveConversations', 'idleWorkerEviction', 'workingHours', 'sandbox'];

export async function readLocalOverrides(paths: ConfigPaths, strict = false): Promise<LocalOverrides | null> {
  try {
    const raw = await fs.readFile(paths.overridesPath, 'utf8');
    const parsed = JSON.parse(raw) as Record<string, unknown>;
    if (strict && (!parsed || typeof parsed !== 'object' || Array.isArray(parsed))) {
      throw new Error('local-overrides.json must contain a JSON object');
    }
    const overrides: LocalOverrides = {};
    const accepted: string[] = [];
    const ignored: string[] = [];
    for (const k of Object.keys(parsed)) {
      if ((OVERRIDE_KEYS as readonly string[]).includes(k)) {
        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        (overrides as any)[k] = parsed[k];
        accepted.push(k);
      } else {
        ignored.push(k);
      }
    }
    log.info('[config] local-overrides loaded', { path: paths.overridesPath, accepted, ignored });
    return overrides;
  } catch (err) {
    const code = (err as NodeJS.ErrnoException).code;
    if (code === 'ENOENT') {
      log.info('[config] no local-overrides.json (optional)', { path: paths.overridesPath });
      return null;
    }
    log.warn('[config] local-overrides read failed', { err: (err as Error).message, path: paths.overridesPath });
    if (strict) throw err;
    return null;
  }
}

export async function patchLocalOverridesWorkiqDefault(
  paths: ConfigPaths,
  enabled: boolean,
  beforeWrite?: () => void,
): Promise<string[]> {
  const saved = await updateConsoleOverrides(paths, existing => {
    const parsed = z.array(z.string()).safeParse(existing.autoEnabledBuiltinMcp ?? []);
    if (!parsed.success) throw new Error('The saved default MCP selection must be an array of strings.');
    const ids = new Set(parsed.data);
    if (enabled) ids.add('workiq');
    else ids.delete('workiq');
    return { autoEnabledBuiltinMcp: [...ids] };
  }, beforeWrite);
  log.info('[config] WorkIQ default patched', { enabled });
  return saved.autoEnabledBuiltinMcp;
}

export async function patchLocalOverridesChannelAgentDefaults(
  paths: ConfigPaths,
  changes: Record<string, string | null>,
): Promise<Record<string, string>> {
  let existing: LocalOverrides = {};
  try {
    const parsed: unknown = JSON.parse(await fs.readFile(paths.overridesPath, 'utf8'));
    if (!parsed || typeof parsed !== 'object' || Array.isArray(parsed)) {
      throw new Error('local-overrides.json must contain a JSON object');
    }
    existing = parsed as LocalOverrides;
  } catch (err) {
    if ((err as NodeJS.ErrnoException).code !== 'ENOENT') throw err;
  }
  if (existing.channelAgentDefaults !== undefined
    && (!existing.channelAgentDefaults || typeof existing.channelAgentDefaults !== 'object'
      || Array.isArray(existing.channelAgentDefaults))) {
    throw new Error('Existing channelAgentDefaults must be a JSON object');
  }
  const defaults = { ...existing.channelAgentDefaults };
  for (const [id, name] of Object.entries(changes)) {
    if (!/^19:[^;]+@thread\.tacv2$/.test(id) || name !== null && (typeof name !== 'string' || !name.trim())) {
      throw new Error(`Invalid channel agent default for ${id}`);
    }
    if (name === null) delete defaults[id];
    else defaults[id] = name.trim();
  }
  for (const [id, name] of Object.entries(defaults)) {
    if (!/^19:[^;]+@thread\.tacv2$/.test(id) || typeof name !== 'string' || !name.trim()) {
      throw new Error(`Invalid existing channel agent default for ${id}`);
    }
  }
  await fs.mkdir(paths.dataDir, { recursive: true });
  await fs.writeFile(paths.overridesPath, JSON.stringify({ ...existing, channelAgentDefaults: defaults }, null, 2) + '\n', 'utf8');
  log.info('[config] local-overrides channelAgentDefaults patched', {
    path: paths.overridesPath, channels: Object.keys(defaults).length,
  });
  return defaults;
}

/**
 * Patch the `terminus` block of `local-overrides.json`, preserving any other
 * allowlisted keys (e.g. `model`). This is the ONLY writer of that file — it
 * lets the Machines UI flip terminus on/off without the owner hand-editing
 * JSON. Returns the resulting (partial) terminus override that was persisted.
 * Changes take effect on the next twin-main restart (the terminus client is
 * wired at boot).
 */
export async function patchLocalOverridesTerminus(
  paths: ConfigPaths,
  patch: Partial<TerminusConfig>,
): Promise<Partial<TerminusConfig>> {
  const existing = (await readLocalOverrides(paths)) ?? {};
  const terminus: Partial<TerminusConfig> = { ...(existing.terminus ?? {}), ...patch };
  const next: LocalOverrides = { ...existing, terminus };
  await fs.mkdir(paths.dataDir, { recursive: true });
  await fs.writeFile(paths.overridesPath, JSON.stringify(next, null, 2) + '\n', 'utf8');
  log.info('[config] local-overrides terminus patched', { path: paths.overridesPath, patch });
  return terminus;
}

/** Start-at-sign-in is on by default; only an explicit `false` turns it off.
 *  The key is therefore never deleted — absence and opt-out must stay distinct. */
export async function readAutoStart(paths: ConfigPaths): Promise<boolean> {
  return (await readLocalOverrides(paths))?.autoStart !== false;
}

export async function readAutoUpdate(paths: ConfigPaths): Promise<boolean> {
  const value = (await readLocalOverrides(paths, true))?.autoUpdate;
  if (value !== undefined && typeof value !== 'boolean') throw new Error('autoUpdate must be a boolean');
  return value ?? false;
}

export async function readAutoUpdateChannel(paths: ConfigPaths): Promise<'stable' | 'preview'> {
  const channel = (await readLocalOverrides(paths, true))?.autoUpdateChannel;
  if (channel !== undefined && channel !== 'stable' && channel !== 'preview') throw new Error('autoUpdateChannel must be stable or preview');
  return channel ?? 'stable';
}

export const CONSOLE_HOME_ROUTES = [
  'conversations', 'super-session', 'tasks', 'users', 'agents',
  'local-subs', 'schedules', 'settings',
] as const;
export type ConsoleHomeRoute = (typeof CONSOLE_HOME_ROUTES)[number];
export const ConsoleHomeRouteSchema = z.enum(CONSOLE_HOME_ROUTES);

export async function readConsoleHomeTab(paths: ConfigPaths): Promise<ConsoleHomeRoute | null> {
  const value: unknown = (await readLocalOverrides(paths, true))?.consoleHomeTab;
  if (value === 'test-chats' || value === 'machines') return 'conversations';
  if (value === undefined || value === null) return null;
  return ConsoleHomeRouteSchema.parse(value);
}

export async function patchLocalOverridesConsoleHomeTab(
  paths: ConfigPaths,
  route: ConsoleHomeRoute | null,
): Promise<ConsoleHomeRoute | null> {
  const next = route === null ? null : ConsoleHomeRouteSchema.parse(route);
  await updateConsoleOverrides(paths, existing => {
    if (next === null) {
      delete existing.consoleHomeTab;
      return {};
    }
    return { consoleHomeTab: next };
  });
  log.info('[config] local-overrides consoleHomeTab patched', { path: paths.overridesPath, route: next });
  return next;
}

export const ConsoleThemeSchema = z.object({
  mode: z.enum(['dark', 'light']),
  accent: z.string().regex(/^#[0-9a-f]{6}$/i).transform(s => s.toLowerCase()).nullable(),
}).strict();
export type ConsoleThemeConfig = z.infer<typeof ConsoleThemeSchema>;

export async function readConsoleTheme(paths: ConfigPaths): Promise<ConsoleThemeConfig | null> {
  const value = (await readLocalOverrides(paths, true))?.consoleTheme;
  if (value === undefined || value === null) return null;
  return ConsoleThemeSchema.parse(value);
}

export async function patchLocalOverridesConsoleTheme(
  paths: ConfigPaths,
  theme: ConsoleThemeConfig | null,
): Promise<ConsoleThemeConfig | null> {
  const next = theme === null ? null : ConsoleThemeSchema.parse(theme);
  await updateConsoleOverrides(paths, existing => {
    if (next === null) {
      delete existing.consoleTheme;
      return {};
    }
    return { consoleTheme: next };
  });
  log.info('[config] local-overrides consoleTheme patched', { path: paths.overridesPath, theme: next });
  return next;
}

export const TEAMS_APP_VERSION_RE = /^\d+\.\d+\.\d+$/;

export function isValidTeamsAppVersion(value: unknown): value is string {
  return typeof value === 'string' && TEAMS_APP_VERSION_RE.test(value.trim());
}

export function compareTeamsAppVersions(a: string, b: string): number {
  const pa = a.split('.').map(Number);
  const pb = b.split('.').map(Number);
  for (let i = 0; i < 3; i++) {
    const diff = (pa[i] ?? 0) - (pb[i] ?? 0);
    if (diff !== 0) return diff;
  }
  return 0;
}

export async function patchTeamsAppVersion(
  paths: ConfigPaths,
  key: 'acknowledgedTeamsAppVersion' | 'dismissedTeamsAppVersion',
  version: string,
): Promise<string> {
  if (!isValidTeamsAppVersion(version)) {
    throw new Error('Teams app version must have the form 1.2.3');
  }
  const normalized = version.trim();
  await updateConsoleOverrides(paths, () => key === 'acknowledgedTeamsAppVersion'
    ? { acknowledgedTeamsAppVersion: normalized }
    : { dismissedTeamsAppVersion: normalized });
  log.info('[config] local-overrides Teams app version patched', { path: paths.overridesPath, key, version: normalized });
  return normalized;
}

export async function patchLocalOverridesAutoUpdate(
  paths: ConfigPaths,
  enabled: boolean,
  channel?: 'stable' | 'preview',
  beforeWrite?: () => void,
): Promise<void> {
  await updateConsoleOverrides(paths, () => ({ autoUpdate: enabled,
    ...(channel ? { autoUpdateChannel: channel } : {}) }), beforeWrite);
  log.info('[config] local-overrides autoUpdate patched', { path: paths.overridesPath, enabled, channel });
}

export async function patchLocalOverridesAutoUpdateChannel(
  paths: ConfigPaths,
  channel: 'stable' | 'preview',
  beforeWrite?: () => void,
): Promise<void> {
  if (channel !== 'stable' && channel !== 'preview') throw new Error('autoUpdateChannel must be stable or preview');
  await updateConsoleOverrides(paths, () => ({ autoUpdateChannel: channel }), beforeWrite);
  log.info('[config] local-overrides autoUpdateChannel patched', { path: paths.overridesPath, channel });
}

export async function patchLocalOverridesAutoStart(
  paths: ConfigPaths,
  enabled: boolean,
): Promise<boolean> {
  const existing = (await readLocalOverrides(paths)) ?? {};
  const next: LocalOverrides = { ...existing, autoStart: enabled };
  await fs.writeFile(paths.overridesPath, `${JSON.stringify(next, null, 2)}\n`, 'utf8');
  log.info('[config] local-overrides autoStart patched', { path: paths.overridesPath, enabled });
  return enabled;
}

export async function readShortcutsBootstrapped(paths: ConfigPaths): Promise<boolean> {
  return typeof (await readLocalOverrides(paths))?.shortcutsBootstrappedAt === 'number';
}

export async function markShortcutsBootstrapped(paths: ConfigPaths): Promise<void> {
  const existing = (await readLocalOverrides(paths)) ?? {};
  if (typeof existing.shortcutsBootstrappedAt === 'number') return;
  const next: LocalOverrides = { ...existing, shortcutsBootstrappedAt: Date.now() };
  await fs.writeFile(paths.overridesPath, `${JSON.stringify(next, null, 2)}\n`, 'utf8');
  log.info('[config] local-overrides shortcuts bootstrap recorded', { path: paths.overridesPath });
}

const consoleOverrideWrites = new Map<string, Promise<void>>();

async function updateConsoleOverrides<T extends Partial<LocalOverrides>>(
  paths: ConfigPaths,
  patch: (existing: LocalOverrides) => T,
  beforeWrite?: () => void,
): Promise<T> {
  const key = resolve(paths.overridesPath);
  const write = (consoleOverrideWrites.get(key) ?? Promise.resolve()).then(async () => {
    let raw: unknown = {};
    try { raw = JSON.parse(await fs.readFile(paths.overridesPath, 'utf8')); }
    catch (error) {
      if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error;
    }
    const existing = z.object({}).passthrough().safeParse(raw);
    if (!existing.success) throw new Error('Local overrides must be a JSON object.');
    const changes = patch(existing.data);
    await fs.mkdir(paths.dataDir, { recursive: true });
    beforeWrite?.();
    await fs.writeFile(paths.overridesPath, JSON.stringify({ ...existing.data, ...changes }, null, 2) + '\n', 'utf8');
    return changes;
  });
  // A failed save must not poison later saves; its caller still receives the rejection.
  const settled = write.then(() => {}, () => {});
  consoleOverrideWrites.set(key, settled);
  void settled.then(() => {
    if (consoleOverrideWrites.get(key) === settled) consoleOverrideWrites.delete(key);
  });
  return write;
}

/**
 * Patch the `keepWarm` block of `local-overrides.json`, preserving any other
 * allowlisted keys. Mirrors `patchLocalOverridesTerminus`. Unlike terminus, the
 * keep-warm loop is started/stopped live in-process, so the toggle takes effect
 * immediately — but it is persisted here so it also survives a restart.
 */
export async function patchLocalOverridesKeepWarm(
  paths: ConfigPaths,
  patch: KeepWarmOverride,
): Promise<KeepWarmOverride> {
  const existing = (await readLocalOverrides(paths)) ?? {};
  const keepWarm: KeepWarmOverride = { ...(existing.keepWarm ?? {}), ...patch };
  const next: LocalOverrides = { ...existing, keepWarm };
  await fs.mkdir(paths.dataDir, { recursive: true });
  await fs.writeFile(paths.overridesPath, JSON.stringify(next, null, 2) + '\n', 'utf8');
  log.info('[config] local-overrides keepWarm patched', { path: paths.overridesPath, patch });
  return keepWarm;
}

/** Read just the persisted keep-warm enabled flag (defaults to false). */
export async function readKeepWarmEnabled(paths: ConfigPaths): Promise<boolean> {
  const existing = await readLocalOverrides(paths);
  return !!existing?.keepWarm?.enabled;
}

/**
 * Patch the `subagentTracker` block of `local-overrides.json`, preserving any
 * other allowlisted keys. Mirrors `patchLocalOverridesKeepWarm`. The mode is
 * read live by the orchestrator, so the change applies to the next dispatch
 * without a restart (and survives one via this file).
 */
async function patchLocalOverridesTracker<K extends 'subagentTracker' | 'copilotSubagentTracker'>(
  paths: ConfigPaths,
  key: K,
  patch: NonNullable<LocalOverrides[K]>,
  beforeWrite?: () => void,
): Promise<NonNullable<LocalOverrides[K]>> {
  const saved = await updateConsoleOverrides(paths,
    existing => ({ [key]: { ...(existing[key] ?? {}), ...patch } }), beforeWrite);
  log.info('[config] local-overrides tracker patched', { path: paths.overridesPath, key, patch });
  return saved[key] as NonNullable<LocalOverrides[K]>;
}

export function patchLocalOverridesSubagentTracker(
  paths: ConfigPaths, patch: SubagentTrackerOverride, beforeWrite?: () => void,
): Promise<SubagentTrackerOverride> {
  return patchLocalOverridesTracker(paths, 'subagentTracker', patch, beforeWrite);
}

export function patchLocalOverridesCopilotSubagentTracker(
  paths: ConfigPaths, patch: CopilotSubagentTrackerOverride, beforeWrite?: () => void,
): Promise<CopilotSubagentTrackerOverride> {
  return patchLocalOverridesTracker(paths, 'copilotSubagentTracker', patch, beforeWrite);
}

/** Resolve the global sub-agent tracker mode (defaults to `per-conv`). */
export function resolveSubagentTrackerMode(mode: SubagentTrackerMode | undefined): SubagentTrackerMode {
  return mode === 'on' || mode === 'off' || mode === 'per-conv' ? mode : DEFAULT_SUBAGENT_TRACKER_MODE;
}

export function resolveCopilotSubagentTrackerMode(
  mode: CopilotSubagentTrackerMode | undefined,
): CopilotSubagentTrackerMode {
  return mode === 'on' ? mode : DEFAULT_COPILOT_SUBAGENT_TRACKER_MODE;
}

/** Read just the persisted global sub-agent tracker mode (defaults to `per-conv`). */
export async function readSubagentTrackerMode(paths: ConfigPaths): Promise<SubagentTrackerMode> {
  const existing = await readLocalOverrides(paths);
  return resolveSubagentTrackerMode(existing?.subagentTracker?.mode);
}

export function resolveGlobalMessageProcessingMode(
  mode: GlobalMessageProcessingMode | string | undefined,
): GlobalMessageProcessingMode {
  return mode === 'sequential' || mode === 'steering' || mode === 'steering-open'
    || mode === 'steering-guarded' || mode === 'per-conv'
    ? mode
    : DEFAULT_GLOBAL_MESSAGE_PROCESSING_MODE;
}

export function resolveEffectiveMessageProcessingMode(
  globalMode: GlobalMessageProcessingMode | string | undefined,
  conversationMode: 'sequential' | 'steering' | undefined,
): 'sequential' | 'steering' {
  const resolved = resolveGlobalMessageProcessingMode(globalMode);
  if (resolved === 'steering-open' || resolved === 'steering-guarded') return 'steering';
  if (resolved !== 'per-conv') return resolved;
  return conversationMode === 'steering' ? 'steering' : 'sequential';
}

export function resolveEffectiveSteeringProfile(
  globalMode: GlobalMessageProcessingMode | string | undefined,
  conversationProfile: 'open' | 'guarded' | undefined,
): 'open' | 'guarded' {
  const resolved = resolveGlobalMessageProcessingMode(globalMode);
  if (resolved === 'steering-open') return 'open';
  if (resolved === 'steering-guarded') return 'guarded';
  return conversationProfile === 'guarded' ? 'guarded' : 'open';
}

export async function patchLocalOverridesMessageChecks(
  paths: ConfigPaths,
  messageChecks: StoredMessageCheckConfig,
): Promise<void> {
  const existing = (await readLocalOverrides(paths, true)) ?? {};
  await fs.mkdir(paths.dataDir, { recursive: true });
  await fs.writeFile(paths.overridesPath, JSON.stringify({ ...existing, messageChecks }, null, 2) + '\n', 'utf8');
  log.info('[config] local-overrides messageChecks saved', { path: paths.overridesPath });
}

export async function patchLocalOverridesMessageProcessing(
  paths: ConfigPaths,
  patch: GlobalMessageProcessingOverride,
  beforeWrite?: () => void,
): Promise<GlobalMessageProcessingOverride> {
  const { messageProcessing } = await updateConsoleOverrides(paths,
    existing => ({ messageProcessing: { ...existing.messageProcessing, ...patch } }), beforeWrite);
  log.info('[config] local-overrides messageProcessing patched', { path: paths.overridesPath, patch });
  return messageProcessing;
}

export async function readGlobalMessageProcessingMode(
  paths: ConfigPaths,
): Promise<GlobalMessageProcessingMode> {
  const existing = await readLocalOverrides(paths);
  return resolveGlobalMessageProcessingMode(existing?.messageProcessing?.mode);
}

/**
 * Patch the `messageEditing` block of `local-overrides.json`, preserving any
 * other allowlisted keys. Read live by the orchestrator, so the change applies
 * to the next worker rebuild without a restart (and survives one via this file).
 */
export async function patchLocalOverridesMessageEditing(
  paths: ConfigPaths,
  patch: MessageEditingOverride,
  beforeWrite?: () => void,
): Promise<MessageEditingOverride> {
  const saved = await updateConsoleOverrides(paths,
    existing => ({ messageEditing: { ...(existing.messageEditing ?? {}), ...patch } }), beforeWrite);
  log.info('[config] local-overrides messageEditing patched', { path: paths.overridesPath, patch });
  return saved.messageEditing;
}

export async function patchLocalOverridesFeedback(
  paths: ConfigPaths,
  enabled: boolean,
  beforeWrite?: () => void,
): Promise<void> {
  await updateConsoleOverrides(paths, () => ({ feedback: { enabled } }), beforeWrite);
  log.info('[config] product feedback patched', { path: paths.overridesPath, enabled });
}

export function resolveGuardrailSetupPromptEnabled(override?: { enabled?: boolean }): boolean {
  return override?.enabled !== false;
}

export async function patchLocalOverridesGuardrailSetupPrompt(
  paths: ConfigPaths,
  enabled: boolean,
  beforeWrite?: () => void,
): Promise<void> {
  await updateConsoleOverrides(paths, () => ({ guardrailSetupPrompt: { enabled } }), beforeWrite);
  log.info('[config] guardrail setup prompt patched', { path: paths.overridesPath, enabled });
}

export function resolveTwinPeerNetworkEnabled(enabled: boolean | undefined): boolean {
  return enabled === true;
}

/** Read the preference and eligibility cache without refreshing or writing. */
export async function readTwinPeerNetworkConfig(paths: ConfigPaths): Promise<TwinPeerNetworkOverride> {
  const overrides = await readLocalOverrides(paths, true);
  return twinPeerNetworkSchema.parse(overrides?.twinPeerNetwork) ?? {};
}

export async function readTwinPeerV2Enabled(paths: ConfigPaths): Promise<boolean> {
  const overrides = await readLocalOverrides(paths, true);
  const setting = overrides?.twinPeerV2;
  if (setting !== undefined && (!setting || typeof setting !== 'object' || Array.isArray(setting)))
    throw new Error('Twin Peer 2.0 setting must be an object');
  const enabled = setting?.enabled;
  if (enabled !== undefined && typeof enabled !== 'boolean')
    throw new Error('Twin Peer 2.0 enabled must be a boolean');
  return enabled === true;
}

export const AutoMemorySettingsSchema = z.object({
  enabled: z.boolean().optional(),
  captureEnabled: z.boolean().optional(),
  dreamEnabled: z.boolean().optional(),
}).strict();
export const AutoMemoryUpdateSchema = AutoMemorySettingsSchema.refine(
  value => Object.values(value).some(entry => entry !== undefined), 'Provide a memory setting.');

export async function readAutoMemorySettings(paths: ConfigPaths) {
  const overrides = await readLocalOverrides(paths, true);
  const saved = AutoMemorySettingsSchema.optional().parse(overrides?.autoMemory) ?? {};
  return {
    enabled: saved.enabled ?? await readAutoUpdateChannel(paths) === 'preview',
    captureEnabled: saved.captureEnabled ?? true,
    dreamEnabled: saved.dreamEnabled ?? true,
  };
}

export async function readAutoMemoryEnabled(paths: ConfigPaths): Promise<boolean> {
  return (await readAutoMemorySettings(paths)).enabled;
}

export async function patchLocalOverridesAutoMemory(
  paths: ConfigPaths, input: boolean | z.infer<typeof AutoMemoryUpdateSchema>, beforeWrite?: () => void,
): Promise<void> {
  const patch = AutoMemoryUpdateSchema.parse(typeof input === 'boolean' ? { enabled: input } : input);
  await updateConsoleOverrides(paths, saved => ({
    autoMemory: { ...AutoMemorySettingsSchema.optional().parse(saved.autoMemory),
      ...Object.fromEntries(Object.entries(patch).filter(([, value]) => value !== undefined)) },
  }), beforeWrite);
  log.info('[config] memory patched', patch);
}

export const WorkspaceUpdateSchema = AutoMemorySettingsSchema.refine(
  value => Object.values(value).some(entry => entry !== undefined), 'Provide a workspace setting.');

export async function readWorkspaceSettings(paths: ConfigPaths) {
  const overrides = await readLocalOverrides(paths, true);
  const saved = AutoMemorySettingsSchema.optional().parse(overrides?.workspace) ?? {};
  return {
    enabled: saved.enabled ?? await readAutoUpdateChannel(paths) === 'preview',
    captureEnabled: saved.captureEnabled ?? true,
    dreamEnabled: saved.dreamEnabled ?? true,
  };
}

export async function patchLocalOverridesWorkspace(
  paths: ConfigPaths, input: z.infer<typeof WorkspaceUpdateSchema>, beforeWrite?: () => void,
): Promise<void> {
  const patch = WorkspaceUpdateSchema.parse(input);
  await updateConsoleOverrides(paths, saved => ({
    workspace: { ...AutoMemorySettingsSchema.optional().parse(saved.workspace),
      ...Object.fromEntries(Object.entries(patch).filter(([, value]) => value !== undefined)) },
  }), beforeWrite);
  log.info('[config] workspace patched', patch);
}

export function resolveLocalHistoryEnabled(config: LocalOverrides['localHistory'], preview: boolean): boolean {
  return z.object({ enabled: z.boolean().optional() }).strict().optional().parse(config)?.enabled ?? preview;
}

export async function readLocalHistoryEnabled(paths: ConfigPaths, preview?: boolean): Promise<boolean> {
  const overrides = await readLocalOverrides(paths, true);
  return resolveLocalHistoryEnabled(overrides?.localHistory, preview ?? await readAutoUpdateChannel(paths) === 'preview');
}

export async function patchLocalOverridesLocalHistory(
  paths: ConfigPaths, enabled: boolean | null, beforeWrite?: () => void,
): Promise<void> {
  z.boolean().nullable().parse(enabled);
  await updateConsoleOverrides(paths, () => ({ localHistory: enabled === null ? {} : { enabled } }), beforeWrite);
  log.info('[config] local history patched', { enabled });
}

export function resolveMainAgentTrackerEnabled(config: LocalOverrides['mainAgentTracker'], preview: boolean): boolean {
  return z.object({ enabled: z.boolean().optional(), visibility: ProgressVisibilitySchema.optional() })
    .strict().optional().parse(config)?.enabled ?? preview;
}

export async function readMainAgentTrackerEnabled(paths: ConfigPaths): Promise<boolean> {
  const overrides = await readLocalOverrides(paths, true);
  return resolveMainAgentTrackerEnabled(overrides?.mainAgentTracker, await readAutoUpdateChannel(paths) === 'preview');
}

export async function patchLocalOverridesMainAgentTracker(
  paths: ConfigPaths, patch: { enabled?: boolean | null; visibility?: ProgressVisibility }, beforeWrite?: () => void,
): Promise<void> {
  const parsed = z.object({ enabled: z.boolean().nullable().optional(), visibility: ProgressVisibilitySchema.optional() })
    .strict().refine(value => value.enabled !== undefined || value.visibility !== undefined, 'Provide a progress setting.').parse(patch);
  await updateConsoleOverrides(paths, existing => {
    const next: MainAgentTrackerOverride = { ...existing.mainAgentTracker };
    if (parsed.enabled === null) delete next.enabled;
    else if (parsed.enabled !== undefined) next.enabled = parsed.enabled;
    if (parsed.visibility !== undefined) next.visibility = parsed.visibility;
    return { mainAgentTracker: next };
  }, beforeWrite);
  log.info('[config] main agent tracker patched', parsed);
}

export async function patchLocalOverridesTwinPeerV2(
  paths: ConfigPaths, enabled: boolean, beforeWrite?: () => void,
): Promise<void> {
  await updateConsoleOverrides(paths,
    existing => ({ twinPeerV2: { ...existing.twinPeerV2, enabled } }), beforeWrite);
  log.info('[config] Twin Peer 2.0 patched', { path: paths.overridesPath, enabled });
}

export async function patchLocalOverridesTwinPeerNetwork(
  paths: ConfigPaths,
  enabled: boolean,
  beforeWrite?: () => void,
): Promise<void> {
  z.boolean().parse(enabled);
  await updateConsoleOverrides(paths,
    existing => ({ twinPeerNetwork: { ...twinPeerNetworkSchema.parse(existing.twinPeerNetwork), enabled } }), beforeWrite);
  log.info('[config] Twin Peer Network patched', { path: paths.overridesPath, enabled });
}

export async function initializeTwinPeerNetwork(
  paths: ConfigPaths,
  eligible: boolean,
): Promise<boolean> {
  z.boolean().parse(eligible);
  const saved = await updateConsoleOverrides(paths, existing => {
    const config = twinPeerNetworkSchema.parse(existing.twinPeerNetwork) ?? {};
    return { twinPeerNetwork: { ...config, eligible,
      ...(eligible && config.enabled === undefined ? { enabled: true } : {}) } };
  });
  log.info('[config] Twin Peer Network eligibility cached', { eligible });
  return eligible && saved.twinPeerNetwork.enabled === true;
}

/** Resolve whether message editing is enabled (defaults to false). */
export function resolveMessageEditingEnabled(enabled: boolean | undefined): boolean {
  return enabled === true;
}

/** Read just the persisted message-editing flag (defaults to false). */
export async function readMessageEditingEnabled(paths: ConfigPaths): Promise<boolean> {
  const existing = await readLocalOverrides(paths);
  return resolveMessageEditingEnabled(existing?.messageEditing?.enabled);
}

export function resolvePersonalForkEnabled(enabled: boolean | undefined): boolean {
  return enabled === true;
}

export function resolvePersonalForkCreateCopilotSession(enabled: boolean | undefined): boolean {
  return enabled ?? DEFAULT_PERSONAL_FORK_CREATE_COPILOT_SESSION;
}

export function resolvePersonalThreadsEnabled(enabled: boolean | undefined): boolean {
  return enabled === true;
}

export async function patchLocalOverridesPersonalFork(
  paths: ConfigPaths,
  patch: PersonalForkOverride,
  beforeWrite?: () => void,
): Promise<PersonalForkOverride> {
  const clean = Object.fromEntries(Object.entries(patch).filter(([, value]) => value !== undefined)) as PersonalForkOverride;
  const saved = await updateConsoleOverrides(paths,
    existing => ({ personalFork: { ...(existing.personalFork ?? {}), ...clean } }), beforeWrite);
  log.info('[config] local-overrides personalFork patched', { path: paths.overridesPath, patch: clean });
  return saved.personalFork;
}

export async function patchLocalOverridesPersonalThreads(
  paths: ConfigPaths,
  patch: PersonalThreadsOverride,
  beforeWrite?: () => void,
): Promise<PersonalThreadsOverride> {
  const clean = Object.fromEntries(Object.entries(patch).filter(([, value]) => value !== undefined)) as PersonalThreadsOverride;
  const saved = await updateConsoleOverrides(paths,
    existing => ({ personalThreads: { ...(existing.personalThreads ?? {}), ...clean } }), beforeWrite);
  log.info('[config] local-overrides personalThreads patched', { path: paths.overridesPath, patch: clean });
  return saved.personalThreads;
}

/**
 * Patch the `monologueFilter` block of `local-overrides.json`,
 * preserving any other allowlisted keys. Read live by the orchestrator (and
 * test chats via the orchestrator getter), so the change applies to the next
 * assistant message without a restart (and survives one via this file).
 */
export async function patchLocalOverridesMonologueFilter(
  paths: ConfigPaths,
  patch: MonologueFilterOverride,
  beforeWrite?: () => void,
): Promise<MonologueFilterOverride> {
  const { monologueFilter } = await updateConsoleOverrides(paths,
    existing => ({ monologueFilter: { ...existing.monologueFilter, ...patch } }), beforeWrite);
  log.info('[config] local-overrides monologueFilter patched', { path: paths.overridesPath, patch });
  return monologueFilter;
}

/** Resolve whether the monologue filter is enabled. DEFAULT ON: only
 *  an explicit `false` turns it off (restoring the legacy prose fallback);
 *  `undefined` (key absent — fresh config / pre-upgrade overrides file with
 *  no `monologueFilter` key) resolves to `true`. */
export function resolveMonologueFilterEnabled(enabled: boolean | undefined): boolean {
  return enabled !== false;
}

/** Read just the persisted monologue-filter flag (defaults to true —
 *  see `resolveMonologueFilterEnabled`). */
export async function readMonologueFilterEnabled(paths: ConfigPaths): Promise<boolean> {
  const existing = await readLocalOverrides(paths);
  return resolveMonologueFilterEnabled(existing?.monologueFilter?.enabled);
}

/** Resolve the tri-state monologue mode from a persisted override. Precedence:
 *  an explicit valid `mode` wins; otherwise fall back to the legacy `enabled`
 *  boolean (`false` → 'off', anything else → 'on'); a wholly absent override
 *  resolves to the DEFAULT 'on'. Guarantees `on`/`off` remain byte-identical to
 *  the pre-tri-state behavior for old overrides files. */
export function resolveMonologueFilterMode(ov: MonologueFilterOverride | undefined): MonologueFilterMode {
  if (ov?.mode === 'on' || ov?.mode === 'off' || ov?.mode === 'auto-delete') return ov.mode;
  return resolveMonologueFilterEnabled(ov?.enabled) ? 'on' : 'off';
}

/** Read the persisted tri-state monologue mode (defaults to 'on' — see
 *  `resolveMonologueFilterMode`). */
export async function readMonologueFilterMode(paths: ConfigPaths): Promise<MonologueFilterMode> {
  const existing = await readLocalOverrides(paths);
  return resolveMonologueFilterMode(existing?.monologueFilter);
}

/** Resolve the reaction-ack mode from a persisted override. Any unknown/empty
 *  value resolves to the DEFAULT 'always' so a typo can never silently disable
 *  (or unexpectedly narrow) acks — it just uses the documented default. */
export function resolveReactionAckMode(mode: ReactionAckMode | string | undefined): ReactionAckMode {
  return mode === 'always' || mode === 'off' || mode === 'chat' || mode === 'channel'
    ? mode
    : DEFAULT_REACTION_ACK_MODE;
}

/** Resolve the reaction-ack emoji setting. A non-empty string (a catalog type
 *  or 'random') is kept as-is; empty/absent → DEFAULT 'random'. Whether the
 *  string names a real catalog type is validated at pick time in
 *  agent/reaction-ack.ts (an unknown type falls back to a safe default there),
 *  so config stays decoupled from the catalog. */
export function resolveReactionAckEmoji(emoji: string | undefined): string {
  const v = (emoji ?? '').trim();
  return v.length > 0 ? v : DEFAULT_REACTION_ACK_EMOJI;
}

/** Resolve a full reaction-ack config ({mode, emoji}) from a persisted override,
 *  applying the documented defaults (mode 'always', emoji 'random'). */
export function resolveReactionAckConfig(ov: ReactionAckOverride | undefined): { mode: ReactionAckMode; emoji: string } {
  return {
    mode: resolveReactionAckMode(ov?.mode),
    emoji: resolveReactionAckEmoji(ov?.emoji),
  };
}

/** Read the persisted reaction-ack config (defaults: mode 'always', emoji
 *  'random'). */
export async function readReactionAckConfig(paths: ConfigPaths): Promise<{ mode: ReactionAckMode; emoji: string }> {
  const existing = await readLocalOverrides(paths);
  return resolveReactionAckConfig(existing?.reactionAck);
}

/**
 * Patch the `reactionAck` block of `local-overrides.json`, preserving any other
 * allowlisted keys. Read live by the orchestrator getter, so the change applies
 * to the next inbound message without a restart (and survives one via this
 * file) — mirrors {@link patchLocalOverridesMonologueFilter}.
 */
export async function patchLocalOverridesReactionAck(
  paths: ConfigPaths,
  patch: ReactionAckOverride,
  beforeWrite?: () => void,
): Promise<ReactionAckOverride> {
  const { reactionAck } = await updateConsoleOverrides(paths,
    existing => ({ reactionAck: { ...existing.reactionAck, ...patch } }), beforeWrite);
  log.info('[config] local-overrides reactionAck patched', { path: paths.overridesPath, patch });
  return reactionAck;
}

/**
 * Patch the `uiServerReaper` block of `local-overrides.json`, preserving any
 * other allowlisted keys. Read live by the reaper timer + status endpoint, so
 * a change applies without a restart (interval changes take effect on the next
 * tick's reschedule; enabled/maxIdleHours apply immediately).
 */
export async function patchLocalOverridesUiServerReaper(
  paths: ConfigPaths,
  patch: UiServerReaperOverride,
): Promise<UiServerReaperOverride> {
  const existing = (await readLocalOverrides(paths)) ?? {};
  const uiServerReaper: UiServerReaperOverride = { ...(existing.uiServerReaper ?? {}), ...patch };
  const next: LocalOverrides = { ...existing, uiServerReaper };
  await fs.mkdir(paths.dataDir, { recursive: true });
  await fs.writeFile(paths.overridesPath, JSON.stringify(next, null, 2) + '\n', 'utf8');
  log.info('[config] local-overrides uiServerReaper patched', { path: paths.overridesPath, patch });
  return uiServerReaper;
}

/** Resolve the reaper config, filling each field independently from the
 *  built-in defaults (enabled ON, 24h idle, hourly). A partial override is
 *  fine; a zero/negative number falls back to the default. */
export function resolveUiServerReaperConfig(o: UiServerReaperOverride | undefined): UiServerReaperConfig {
  return {
    enabled: typeof o?.enabled === 'boolean' ? o.enabled : DEFAULT_UI_SERVER_REAPER.enabled,
    maxIdleHours:
      typeof o?.maxIdleHours === 'number' && o.maxIdleHours > 0 ? o.maxIdleHours : DEFAULT_UI_SERVER_REAPER.maxIdleHours,
    intervalMinutes:
      typeof o?.intervalMinutes === 'number' && o.intervalMinutes > 0
        ? o.intervalMinutes
        : DEFAULT_UI_SERVER_REAPER.intervalMinutes,
  };
}

/** Read the resolved reaper config from local-overrides (defaults if absent). */
export async function readUiServerReaperConfig(paths: ConfigPaths): Promise<UiServerReaperConfig> {
  const existing = await readLocalOverrides(paths);
  return resolveUiServerReaperConfig(existing?.uiServerReaper);
}

/** Read the local sub-agent launch setting. Defaults remain implicit when no
 * local override exists. */
export async function readLocalSubagentConfig(
  paths: ConfigPaths,
  scope: 'localSubagent' | 'mainSession' = 'localSubagent',
): Promise<LocalSubagentConfig> {
  const existing = await readLocalOverrides(paths, scope === 'mainSession');
  if (scope === 'mainSession' && existing?.mainSession !== undefined
    && (!existing.mainSession || typeof existing.mainSession !== 'object' || Array.isArray(existing.mainSession))) {
    return { attended: false, error: 'MAIN_SESSION_CONFIG_INVALID: mainSession must be an object' };
  }
  const resolved = resolveLocalSubagentConfig(existing?.[scope], scope === 'mainSession' ? false : DEFAULT_LOCAL_SUBAGENT_ATTENDED);
  if (scope === 'mainSession' && resolved.error) {
    resolved.error = resolved.error.replace('LOCAL_SUBAGENT_CONFIG_INVALID', 'MAIN_SESSION_CONFIG_INVALID');
  }
  return resolved;
}

/** Patch local sub-agent launch settings while keeping default values absent.
 * Passing `attended: true` or an empty string removes that field, so a
 * portable/default install never accumulates redundant configuration. */
const localLaunchWrites = new Map<string, Promise<LocalSubagentConfig>>();

export async function patchLocalOverridesLocalSubagent(
  paths: ConfigPaths,
  patch: LocalSubagentOverride & { agencyEnabled?: boolean },
  scope: 'localSubagent' | 'mainSession' = 'localSubagent',
): Promise<LocalSubagentConfig> {
  const key = resolve(paths.overridesPath);
  const pending = (localLaunchWrites.get(key) ?? Promise.resolve())
    .catch(() => undefined).then(() => writeLocalLaunchSettings(paths, patch, scope));
  localLaunchWrites.set(key, pending);
  try { return await pending; }
  finally { if (localLaunchWrites.get(key) === pending) localLaunchWrites.delete(key); }
}

async function writeLocalLaunchSettings(
  paths: ConfigPaths,
  patch: LocalSubagentOverride & { agencyEnabled?: boolean },
  scope: 'localSubagent' | 'mainSession' = 'localSubagent',
): Promise<LocalSubagentConfig> {
  const existing = (await readLocalOverrides(paths, true)) ?? {};
  const defaultAttended = scope === 'mainSession' ? false : DEFAULT_LOCAL_SUBAGENT_ATTENDED;
  const localSubagent: LocalSubagentOverride = { ...(existing[scope] ?? {}) };
  if (patch.attended !== undefined) {
    if (patch.attended === defaultAttended) delete localSubagent.attended;
    else localSubagent.attended = patch.attended;
  }
  if (patch.command !== undefined) {
    const command = patch.command.trim();
    if (command) localSubagent.command = command;
    else delete localSubagent.command;
  }
  if (patch.additionalArgs !== undefined) {
    const additionalArgs = patch.additionalArgs.trim();
    if (additionalArgs) localSubagent.additionalArgs = additionalArgs;
    else delete localSubagent.additionalArgs;
  }
  const next: LocalOverrides = { ...existing };
  if (Object.keys(localSubagent).length) next[scope] = localSubagent;
  else delete next[scope];
  if (patch.agencyEnabled !== undefined || existing.localAgentRuntime !== undefined) {
    const parsed = LocalAgentRuntimeSchema.safeParse(existing.localAgentRuntime === undefined ? {} : existing.localAgentRuntime);
    if (!parsed.success) throw new Error(`AGENCY_CONFIG_INVALID: ${parsed.error.message}`);
    const runtime = parsed.data;
    const target = scope === 'mainSession' ? 'main' : 'subagents';
    const selected = new Set(runtime.agencyTargets === 'both'
      ? ['main', 'subagents'] : runtime.agencyTargets === 'off' ? [] : [runtime.agencyTargets]);
    if (patch.agencyEnabled === true) selected.add(target);
    if (patch.agencyEnabled === false) selected.delete(target);
    if (selected.has(target) && resolveLocalSubagentConfig(localSubagent, defaultAttended).attended) {
      throw new Error('AGENCY_ATTENDED_UNSUPPORTED: Agency requires Headless mode. Turn Agency off before selecting Attended.');
    }
    if (patch.agencyEnabled !== undefined) {
      const agencyTargets = selected.size === 2 ? 'both' : selected.has('main') ? 'main'
        : selected.has('subagents') ? 'subagents' : 'off';
      next.localAgentRuntime = { ...existing.localAgentRuntime, agencyTargets };
    }
  }
  if (Object.keys(next).length === 0) {
    await fs.rm(paths.overridesPath, { force: true });
  } else {
    await fs.mkdir(paths.dataDir, { recursive: true });
    await fs.writeFile(paths.overridesPath, JSON.stringify(next, null, 2) + '\n', 'utf8');
  }
  const resolved = resolveLocalSubagentConfig(next[scope], defaultAttended);
  log.info('[config] local-overrides localSubagent patched', {
    path: paths.overridesPath,
    scope,
    attended: resolved.attended,
    commandOverride: resolved.command ?? null,
    additionalArgsOverride: resolved.additionalArgs ?? null,
  });
  return resolved;
}

/** Default Copilot model alias if not set in config. */
export const DEFAULT_MODEL = 'claude-sonnet-4-6';

export async function readConfig(paths: ConfigPaths): Promise<AgentConfig | null> {
  try {
    const raw = await fs.readFile(paths.configPath, 'utf8');
    const parsed = JSON.parse(raw) as AgentConfig;
    if (parsed.version !== 1) {
      log.warn('[config] unknown version', { version: parsed.version });
    }
    if (parsed.channelAgentDefaults !== undefined) {
      log.warn('[config] ignoring channelAgentDefaults in portable bundle; use local-overrides.json');
    }
    // Merge per-laptop overrides (terminus URL, model). The bundle stays
    // portable across machines; overrides survive `/api/reset` because
    // they live in a separate file.
    const overrides = await readLocalOverrides(paths);
    // Always resolve terminus through the defaults so the feature works with
    // no override at all (local hub on :9000, OS-derived userId). Precedence:
    // built-in defaults < bundle config.json < local-overrides.json.
    const terminus = resolveTerminusConfig({ ...parsed.terminus, ...overrides?.terminus });
    if (overrides) {
      const merged: AgentConfig = { ...parsed, ...overrides, terminus,
        channelAgentDefaults: overrides.channelAgentDefaults };
      log.info('[config] merged local overrides', {
        bundleHasTerminus: !!parsed.terminus,
        overrideHasTerminus: !!overrides.terminus,
        finalTerminusEnabled: merged.terminus?.enabled,
        finalTerminusHttpBase: merged.terminus?.httpBase,
        bundleModel: parsed.model ?? null,
        overrideModel: overrides.model ?? null,
        finalModel: merged.model ?? null,
      });
      return merged;
    }
    const merged: AgentConfig = { ...parsed, terminus, channelAgentDefaults: undefined };
    log.info('[config] loaded (no overrides)', {
      bundleHasTerminus: !!parsed.terminus,
      finalTerminusEnabled: merged.terminus?.enabled,
      finalTerminusHttpBase: merged.terminus?.httpBase,
      bundleModel: parsed.model ?? null,
    });
    return merged;
  } catch (err) {
    const code = (err as NodeJS.ErrnoException).code;
    if (code === 'ENOENT') return null;
    log.warn('[config] read failed', { err: (err as Error).message });
    return null;
  }
}

export async function writeConfig(paths: ConfigPaths, cfg: AgentConfig): Promise<void> {
  await fs.mkdir(paths.dataDir, { recursive: true });
  const tmp = `${paths.configPath}.tmp-${process.pid}-${randomUUID()}`;
  try {
    await fs.writeFile(tmp, JSON.stringify(cfg, null, 2), 'utf8');
    await fs.rename(tmp, paths.configPath);
  } catch (err) {
    await fs.unlink(tmp).catch(() => {});
    throw err;
  }
  log.info('[config] wrote', { botAppId: cfg.botAppId.slice(0, 8), owner: cfg.ownerUpn });
}

function bundleFieldsOf(cfg: AgentConfig): AgentConfig {
  return {
    version: cfg.version,
    ownerOid: cfg.ownerOid,
    ownerUpn: cfg.ownerUpn,
    displayName: cfg.displayName,
    botAppId: cfg.botAppId,
    relayUrl: cfg.relayUrl,
    relayPublicBaseUrl: cfg.relayPublicBaseUrl,
    aadTenantId: cfg.aadTenantId,
    aadAudience: cfg.aadAudience,
    aadScope: cfg.aadScope,
    createdAt: cfg.createdAt,
    ...(cfg.issuedTo !== undefined ? { issuedTo: cfg.issuedTo } : {}),
    importedAt: cfg.importedAt,
  };
}

export async function syncBotProfileOnDisk(
  paths: ConfigPaths,
  current: AgentConfig,
  update: { displayName: string; iconColor?: Buffer },
): Promise<{ config: AgentConfig; changed: boolean; nameChanged: boolean; iconChanged: boolean }> {
  const displayName = update.displayName.trim();
  if (!displayName || displayName.length > 30) {
    throw new Error('Display name must be 1-30 characters');
  }
  const nameChanged = displayName !== current.displayName;
  let prevIcon: Buffer | null = null;
  if (update.iconColor) {
    try {
      prevIcon = await fs.readFile(paths.botIconPath);
    } catch (err) {
      if ((err as NodeJS.ErrnoException).code !== 'ENOENT') throw err;
    }
  }
  const iconChanged = Boolean(update.iconColor) && (!prevIcon || !prevIcon.equals(update.iconColor!));
  if (!nameChanged && !iconChanged) {
    return { config: current, changed: false, nameChanged: false, iconChanged: false };
  }

  // Read raw config.json from disk so merged local-overrides.json / terminus
  // runtime fields in `current` are never baked back into the bundle file.
  let rawDiskConfig: AgentConfig | null = null;
  if (nameChanged) {
    try {
      const parsed = JSON.parse(await fs.readFile(paths.configPath, 'utf8')) as Record<string, unknown>;
      rawDiskConfig = { ...(parsed as unknown as AgentConfig), displayName };
    } catch (err) {
      if ((err as NodeJS.ErrnoException).code === 'ENOENT') {
        rawDiskConfig = { ...bundleFieldsOf(current), displayName };
      } else {
        throw err;
      }
    }
  }

  await fs.mkdir(paths.dataDir, { recursive: true });
  const nextConfig: AgentConfig = nameChanged ? { ...current, displayName } : current;
  let wroteIcon = false;
  try {
    if (iconChanged && update.iconColor) {
      const iconTmp = `${paths.botIconPath}.tmp-${process.pid}-${randomUUID()}`;
      try {
        await fs.writeFile(iconTmp, update.iconColor);
        await fs.rename(iconTmp, paths.botIconPath);
      } catch (err) {
        await fs.unlink(iconTmp).catch(() => {});
        throw err;
      }
      wroteIcon = true;
    }
    if (nameChanged && rawDiskConfig) {
      await writeConfig(paths, rawDiskConfig);
    }
    return { config: nextConfig, changed: true, nameChanged, iconChanged };
  } catch (err) {
    if (wroteIcon) {
      try {
        if (prevIcon) await fs.writeFile(paths.botIconPath, prevIcon);
        else await fs.unlink(paths.botIconPath);
      } catch (rollbackErr) {
        log.warn('[config] bot icon rollback failed', { err: (rollbackErr as Error).message });
      }
    }
    throw err;
  }
}

export interface BundleWrite {
  config: AgentConfig;
  /** Bytes replace the icon, null removes it, and undefined preserves it. */
  icon?: Buffer | null;
}

export interface ImportedBundle extends BundleWrite {
  icon: Buffer | null;
}

export async function writeBundle(paths: ConfigPaths, bundle: BundleWrite): Promise<void> {
  // Forget removes config.json but keeps the database and saved preferences.
  if (!statSync(paths.configPath, { throwIfNoEntry: false }) && !statSync(paths.dbPath, { throwIfNoEntry: false })) {
    await updateConsoleOverrides(paths, () => ({ mainAgentDefaultMode: 'interactive' }));
  }
  await fs.mkdir(paths.dataDir, { recursive: true });
  if (bundle.icon) {
    await fs.writeFile(paths.botIconPath, bundle.icon);
  } else if (bundle.icon === null) {
    await fs.unlink(paths.botIconPath).catch((err: NodeJS.ErrnoException) => {
      if (err.code !== 'ENOENT') throw err;
    });
  }
  await writeConfig(paths, bundle.config);
}

/**
 * Parse a twin-bundle.zip and return its AgentConfig + color icon. The bundle is produced
 * by twin-relay `/portal/bots/:botAppId/teams-zip` after its confirmation
 * gate. The downloadable filename is the bot's normalized display name.
 */
export async function readBundle(zipBuffer: Buffer): Promise<ImportedBundle> {
  const zip = await JSZip.loadAsync(zipBuffer);
  const entry = zip.file('twin-config.json');
  if (!entry) throw new Error('bundle missing twin-config.json');
  const raw = await entry.async('string');
  const manifest = JSON.parse(raw) as TwinConfigManifestInput;
  if (manifest.version !== 1) {
    throw new Error(`bundle version ${manifest.version} unsupported (need 1)`);
  }
  for (const k of ['ownerOid', 'botAppId', 'relayUrl', 'aadTenantId', 'aadAudience', 'aadScope'] as const) {
    if (!manifest[k]) throw new Error(`bundle missing required field: ${k}`);
  }
  const config: AgentConfig = {
    version: 1,
    ownerOid: manifest.ownerOid,
    ownerUpn: manifest.ownerUpn,
    displayName: manifest.displayName,
    botAppId: manifest.botAppId,
    relayUrl: manifest.relayUrl,
    relayPublicBaseUrl: manifest.relayPublicBaseUrl,
    aadTenantId: manifest.aadTenantId,
    aadAudience: manifest.aadAudience,
    aadScope: manifest.aadScope,
    createdAt: manifest.createdAt,
    issuedTo: manifest.issuedTo,
    importedAt: Date.now(),
  };
  const iconEntry = zip.file('color.png');
  let icon: Buffer | null = null;
  if (iconEntry) {
    icon = await iconEntry.async('nodebuffer');
    const pngSignature = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);
    if (icon.length > 64 * 1024) throw new Error('bundle color.png exceeds 64 KiB');
    if (icon.length < pngSignature.length || !icon.subarray(0, pngSignature.length).equals(pngSignature)) {
      throw new Error('bundle color.png is not a PNG');
    }
  }
  return { config, icon };
}
