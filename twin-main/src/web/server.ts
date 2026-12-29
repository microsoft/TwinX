// Copyright (c) Microsoft Corporation.
// Licensed under the MIT License.

// Local HTTP server bound to 127.0.0.1.
//
// Endpoints (all under /api/twin):
//   POST   /trigger                          synth an inbound event
//   GET    /conversations                    list known chats
//   GET    /conversations/:id                snapshot
//   GET    /conversations/:id/events         recent event rows (default) or `?day=YYYY-MM-DD`
//   GET    /conversations/:id/event-days     UTC days with events + per-day counts (date picker)
//   PATCH  /conversations/:id                update conversation settings
//   PATCH  /conversations/:id/tab-name       rename local Portal thread tab
//   GET    /conversations/:id/subagent-calls invocation history (optional `?day=YYYY-MM-DD`)
//   GET    /subagent-calls/:id               single sub-agent call row
//   GET    /subagent-calls/:id/events        per-call ack/progress/done timeline (jsonl as JSON)
//   GET    /subagent-calls/:id/events/download  raw per-call JSONL file
//   GET    /status                           connectivity / db / relay snapshot
//   GET    /schedules                        list schedules
//   POST   /schedules                        create
//   PATCH  /schedules/:id                    edit
//   DELETE /schedules/:id                    delete
//   POST   /schedules/:id/test               fire now
//
//   GET    /agents/main                      list main agents
//   GET    /agents/main/:slug                read main agent file
//   PUT    /agents/main/:slug                upsert main agent file
//   GET    /agents/parts                     list shared prompt parts
//   GET    /agents/parts/:name               read a part
//   PUT    /agents/parts/:name               write a part
//   POST   /agents/main/:slug/preview        composed main prompt { composed, sections }
//   POST   /util/open-in-editor              spawn `code <path>`
//
//   GET    /stream/events                    SSE: event rows
//   GET    /stream/sdk                       SSE: SDK frames
//   GET    /stream/subagent-calls            SSE: sub-agent call rows
//   GET    /stream/subagent-events           SSE: sub-agent per-frame timeline (progress)
//
//   GET    /conversations/:id/sdk-snapshot       distilled state (model, mcp, skills, ctx, turn)
//   GET    /conversations/:id/sdk-events         tail of raw JSONL (?day&offset&limit)
//   GET    /conversations/:id/sdk-events/download  raw JSONL file (?day=YYYY-MM-DD)
//   GET    /test-chats/:id/sdk-snapshot
//   GET    /test-chats/:id/sdk-events
//   GET    /test-chats/:id/sdk-events/download
//   GET    /conversations/:id/transcript    native Copilot events.jsonl (?cursor|after&turns)
//   GET    /test-chats/:id/transcript       native Copilot events.jsonl (?cursor|after&turns)
//   GET    /sdk-cli-status                  process-wide Copilot CLI status
//   GET    /copilot-models                  runtime model catalog + capabilities
//
//   POST   /conversations/:id/restart-worker shutdown that conv's worker
//   POST   /scope-intents                    pre-register scope for a future conversation
//   GET    /scope-intents                    list pending scope intents
//   DELETE /scope-intents/:file              delete a pending scope intent
//   POST   /test-chats                       create a test chat (base = conv)
//   GET    /test-chats                       list all
//   GET    /conversations/:id/test-chats     list by base conv
//   GET    /test-chats/:id                   snapshot + base summary
//   GET    /test-chats/:id/events            transcript
//   POST   /test-chats/:id/turn              push a user message
//   POST   /test-chats/:id/restart           kill worker, next turn reloads
//   DELETE /test-chats/:id                   delete row + events + worker
//   GET    /stream/test-chat-events          SSE per test chat
//   GET    /stream/test-chat-sdk             SSE per test chat
//   GET    /stream/test-chat-subagent-calls  SSE per test chat
//   GET    /stream/test-chat-subagent-events SSE per test chat
//
// Loopback bind is the authorization layer.

import type { Express, RequestHandler } from 'express';
import type { TeamsAppUpdateStatus } from '../portal.js';
import { resolveLocalPath, resolveSafeChild } from '../safe-path.js';
import { splitMarkdownParts } from '../agent/markdown-images.js';
import { currentConversationContext, mockConversationContext } from '../conversation-context.js';
import express from 'express';
import { rateLimit } from 'express-rate-limit';
import { queryRaiFailureHistory, type RaiDailyDigestScheduler } from '../agent/rai-history.js';
import { z } from 'zod';
import { ExternalToolPolicySchema, ExternalToolSettingsSchema } from '../agent/external-tool-gate.js';
import { createHash, randomUUID, randomBytes } from 'node:crypto';
import { fileURLToPath } from 'node:url';
import { dirname, isAbsolute, join, relative, resolve as resolvePath, sep } from 'node:path';
import { createReadStream, existsSync, mkdirSync, writeFileSync, readdirSync, readFileSync, realpathSync, statSync, unlinkSync } from 'node:fs';
import { pipeline } from 'node:stream/promises';
import { diagnosticJsonlStream } from '../diagnostic-redaction.js';
import { readdir, stat } from 'node:fs/promises';
import { homedir, tmpdir } from 'node:os';
import { spawn } from 'node:child_process';
import type { InterruptedTurnOutcome, Orchestrator, WorkerRestartContext } from '../agent/orchestrator.js';
import { ConversationLifecycleError } from '../agent/session-lifecycle.js';
import { listBuiltinMcpServers, builtinMcpIds, builtinMcpToolsSchema, WORKIQ_MCP_ID } from '../agent/builtin-mcp.js';
import { getDiscoveredCliMcpServer } from '../agent/copilot-builtin-plugins.js';
import type { ConversationAgentMode, ConversationsRepo } from '../repo/conversations.js';
import type { SessionsRepo } from '../repo/sessions.js';
import {
  channelScopeId,
  memberConversationId,
  isChannelScopeId,
  isChannelThread,
  isConversationAgentMode,
  isPersonalChatScopeId,
  isPersonalTaskConversationId,
  isPendingChannelThread,
  personalMessageThreadParentId,
  threadTopicSnippet,
} from '../repo/conversations.js';
import type { EventsRepo } from '../repo/events.js';
import { ReplyResultError, type ReplyResultsRepo } from '../repo/reply-results.js';
import { isScheduleConfigCoalesceEligible, type SchedulesRepo } from '../schedule/repo.js';
import type { ScheduleScanner } from '../schedule/scanner.js';
import type { WorkingHoursQueueRepo } from '../repo/working-hours-queue.js';
import type { WorkingHoursScanner } from '../working-hours-scanner.js';
import { isWithinWorkingHours, validateWorkingHoursConfig } from '../working-hours.js';
import { computeNext, scheduleFireTarget } from '../schedule/scanner.js';
import { scheduleContentVersion, scheduleMutationCaller } from '../schedule/operations.js';
import { testChatConversationId } from '../repo/test-chats.js';
import type { SseBroker } from './sse-broker.js';
import { CommandRequestError, type TeamsCommands } from '../teams-commands.js';
import { personalTeamsChatId, teamsChatMessageUrl, teamsThreadConversationId } from '../teams-links.js';
import type { SdkEventLog } from './sdk-event-log.js';
import type { BotMessagesRepo } from '../repo/bot-messages.js';
import type { TestChatsRepo } from '../repo/test-chats.js';
import type { TestChatEventsRepo } from '../repo/test-chat-events.js';
import type { MainAgentOverridesRepo } from '../repo/main-agent-overrides.js';
import { AAD_OBJECT_ID_PATTERN, BOT_USER_ID_PATTERN, botUserId, UserRoleSchema, type GlobalUsersRepo } from '../repo/global-users.js';
import { creditsToNanoAiu, creditLimitPeriod } from '../repo/credit-limits.js';
import type { ConversationMembersRepo } from '../repo/conversation-members.js';
import type { ConversationRoster } from '../conversation-roster.js';
import type { ChannelMetadataHydrator } from '../connector-channel-metadata.js';
import { TestChatLifecycleError, type TestChatRegistry } from '../test-chats/registry.js';
import { REPO_DATA_DIR, type ConfigPaths } from '../config.js';
import { ConsoleSettings, ConsoleUpdateSchema, MessageProcessingSettingModes, MonologueSettingModes, ReactionAckSettingEmoji, ReactionAckSettingModes } from '../console-settings.js';
import {
  applySettingsPreset,
  computeSettingsPresetsStatus,
  SettingsPresetApplySchema,
  SettingsPresetConflictError,
  SettingsPresetConsentError,
  type SettingsPresetsHost,
} from '../settings-presets.js';
import { ConsoleHomeRouteSchema, ConsoleThemeSchema, patchLocalOverridesConsoleHomeTab, patchLocalOverridesConsoleTheme, readAutoUpdateChannel, readConsoleHomeTab, readConsoleTheme, readTwinPeerV2Enabled } from '../config.js';
import { patchLocalOverridesChannelAgentDefaults, patchLocalOverridesPersonalThreads, patchLocalOverridesTwinPeerNetwork, patchLocalOverridesRiskProtection, patchLocalOverridesWorkingHours } from '../config.js';
import { REACTION_CATALOG, RANDOM_EMOJI } from '../agent/reaction-ack.js';
import {
  getCopilotCliStatus,
  getCopilotModelCatalog,
  type CopilotModelCatalogEntry,
} from '../agent/copilot-client.js';
import {
  AGENTS_DIR,
  PART_REGISTRY,
  ReasoningEffortSchema,
  ContextTierSchema,
  resolveConversationModelConfig,
  type ContextTierLevel,
  type ReasoningEffortLevel,
  listMainAgents,
  listParts,
  loadMainAgent,
  applyMainOverrides,
  pickOverridableMainKeys,
  OVERRIDABLE_MAIN_KEYS,
  loadPart,
  writeMainAgent,
  writePart,
  loadBotPersona,
  loadCustomMainPrompt,
  writeCustomMainPrompt,
  composeMainPrompt,
} from '../agent-files/index.js';
import { NativeTranscriptReader, resolveNativeTranscriptPath } from './native-transcript.js';
import { buildWorkload } from './workload.js';
import type { CopilotRestartResult } from '../agent/restart-copilot.js';
import { getLogger } from '../log.js';
import type { InactiveConversations } from '../inactive-conversations.js';
import {
  idleWorkerEvictionConfigSchema,
  inactiveConversationsConfigSchema,
  patchLocalOverridesIdleWorkerEviction,
} from '../config.js';

const webRouteLog = getLogger('web-routes');

/** Normalise a repeatable express query param (`?k=a&k=b`) to a string[].
 *  Express gives `string | string[] | undefined` (or parsed objects); we keep
 *  only string values. Used by the workload probe's exclude* params. */
function queryList(v: unknown): string[] {
  if (typeof v === 'string') return v ? [v] : [];
  if (Array.isArray(v)) return v.filter((x): x is string => typeof x === 'string');
  return [];
}

/** Parse an integer query param, falling back to `def` on absent/NaN. */
function queryInt(v: unknown, def: number): number {
  const n = Number.parseInt(typeof v === 'string' ? v : '', 10);
  return Number.isFinite(n) ? n : def;
}

function withTimeout<T>(promise: Promise<T>, timeoutMs: number, message: string): Promise<T> {
  return new Promise<T>((resolve, reject) => {
    const timer = setTimeout(() => reject(new Error(message)), timeoutMs);
    promise.then(
      (value) => {
        clearTimeout(timer);
        resolve(value);
      },
      (err) => {
        clearTimeout(timer);
        reject(err);
      },
    );
  });
}

function messagePreview(message: {
  ts: number;
  actorKind: string;
  actorName: string | null;
  text: string | null;
} | undefined) {
  if (!message) return null;
  return {
    text: threadTopicSnippet(message.text) ?? 'No text message',
    ts: message.ts,
    actorKind: message.actorKind,
    actorName: message.actorName,
  };
}

export interface LocalServerOptions {
  inactiveConversations: InactiveConversations;
  commands?: TeamsCommands;
  channelMetadata?: ChannelMetadataHydrator;
  /** Owning express app (already listening). Routes are registered onto it. */
  app?: Express;
  /** Diagnostic-only; reported in /api/twin/status. The actual listener
   *  lives on the portal server.ts and binds this port. */
  port: number;
  ownerUpn: string;
  ownerAadId: string;
  botAppId: string;
  botDisplayName?: string;
  getBotDisplayName?: () => string | undefined;
  botPersonaPath?: string;
  /** Per-bot custom main-prompt overlay path (ConfigPaths.customMainPromptPath).
   *  Used by the GET/PUT overlay endpoints and the main-prompt preview. */
  customMainPromptPath?: string;
  orchestrator: Orchestrator;
  conversations: ConversationsRepo;
  sessions: SessionsRepo;
  events: EventsRepo;
  replyResults: ReplyResultsRepo;
  schedules: SchedulesRepo;
  scheduleScanner: ScheduleScanner;
  workingHoursQueue?: WorkingHoursQueueRepo;
  workingHoursScanner?: WorkingHoursScanner;
  raiDailyDigest?: Pick<RaiDailyDigestScheduler, 'listReports' | 'runManual'>;
  botMessages: BotMessagesRepo;
  testChats: TestChatsRepo;
  testChatEvents: TestChatEventsRepo;
  testChatRegistry: TestChatRegistry;
  restartCopilot?: () => Promise<CopilotRestartResult>;
  mainOverrides: MainAgentOverridesRepo;
  users: GlobalUsersRepo;
  members?: ConversationMembersRepo;
  roster?: ConversationRoster;
  configPaths: ConfigPaths;
  consoleSettings?: ConsoleSettings;
  relayPublicBaseUrl?: string;
  describeTeamsApp?: () => TeamsAppUpdateStatus;
  sseBroker: SseBroker;
  sdkEventLog: SdkEventLog;
  describeRelay: () => Promise<{ connected: boolean; reconnecting?: boolean; starting?: boolean; details: unknown }>;
  /** Test seam for the authenticated runtime model catalog. */
  listCopilotModels?: () => Promise<CopilotModelCatalogEntry[]>;
  /** Test-only override; production discovery fails after 10 seconds. */
  copilotModelTimeoutMs?: number;
  log?: (line: string) => void;
}

const TriggerBody = z.object({
  conversationId: z.string().min(1),
  text: z.string().min(1),
  sendAsUserId: z.string().regex(AAD_OBJECT_ID_PATTERN, 'sendAsUserId must be a stable AAD object ID').optional(),
  /** Legacy/internal fields remain available to schedule/subagent callers.
   *  Web UI requests must use sendAsUserId so identity is resolved server-side. */
  actorName: z.string().optional(),
  actorAadId: z.string().optional(),
  provenanceSource: z.enum(['web-ui', 'schedule', 'twin-subagent', 'subagent']).default('web-ui'),
  scenario: z.string().optional(),
  occurrenceId: z.string().min(1).max(512).optional(),
  activityId: z.string().min(1).max(512).optional(),
});

export function isOwnerConsoleAddress(address: string | undefined): boolean {
  return address === '127.0.0.1'
    || address === '::1'
    || address === '::ffff:127.0.0.1';
}
const UserBlockBody = z.object({
  blocked: z.boolean(),
  displayName: z.string().min(1).max(256).optional(),
  reason: z.string().min(1).max(500).optional(),
  applyOwnedBots: z.boolean().optional(),
}).strict();
const UserAllowBody = z.object({
  allowed: z.boolean(),
  displayName: z.string().trim().min(1).max(256).optional(),
  applyOwnedBots: z.boolean().optional(),
}).strict();
const UserAccessModeBody = z.object({ mode: z.enum(['open', 'allowlist']) }).strict();
const RiskProtectionConfigBody = z.object({
  enabled: z.boolean(),
  threshold: z.number().int().min(1).max(1000).optional(),
}).strict();

// Scan-based sub-agent discovery (schema v9) request bodies.
const SAFE_PROFILE_SLUG = /^[A-Za-z0-9._-]+$/;
const AgentWriteBody = z.object({
  machineId: z.string().min(1),
  cwd: z.string().min(1),
  slug: z.string().min(1).regex(SAFE_PROFILE_SLUG, 'slug must match [A-Za-z0-9._-]'),
  content: z.string().min(1),
});
const BindingCreateBody = z.object({
  name: z.string().min(1),
  machineId: z.string().min(1),
  workspaceDir: z.string().min(1),
  model: z.string().optional(),
  description: z.string().optional(),
  displayName: z.string().optional(),
  agentMode: z.enum(['interactive', 'plan', 'autopilot', 'shell']).optional(),
  contextTier: z.enum(['default', 'long_context']).optional(),
  runtime: z.enum(['local', 'remote']).optional(),
  skillDirectories: z.array(z.string()).optional(),
  enabled: z.boolean().optional(),
  defaultOn: z.boolean().optional(),
  allowAllPaths: z.boolean().optional(),
});
const BindingPatchBody = z.object({
  model: z.string().nullable().optional(),
  description: z.string().nullable().optional(),
  displayName: z.string().nullable().optional(),
  agentMode: z.enum(['interactive', 'plan', 'autopilot', 'shell']).nullable().optional(),
  contextTier: z.enum(['default', 'long_context']).nullable().optional(),
  runtime: z.enum(['local', 'remote']).nullable().optional(),
  skillDirectories: z.array(z.string()).optional(),
  // Ad-hoc body (sub-agent system prompt). Ignored for disk bindings.
  body: z.string().nullable().optional(),
  enabled: z.boolean().optional(),
  defaultOn: z.boolean().optional(),
  allowAllPaths: z.boolean().optional(),
});
// Create a Twin-authored ad-hoc sub-agent (no remote `.github/agents/*.md`).
// Multiple per folder are allowed; each gets a distinct generated `name` slug.
const AdhocCreateBody = z.object({
  machineId: z.string().min(1),
  workspaceDir: z.string().min(1),
  displayName: z.string().min(1),
  description: z.string().optional(),
  body: z.string().optional(),
  model: z.string().optional(),
  agentMode: z.enum(['interactive', 'plan', 'autopilot', 'shell']).optional(),
  contextTier: z.enum(['default', 'long_context']).optional(),
  runtime: z.enum(['local', 'remote']).optional(),
  skillDirectories: z.array(z.string()).optional(),
  enabled: z.boolean().optional(),
});
const WorkspaceDirBody = z.object({
  workspaceDir: z.string().min(1),
});

const TerminusConfigPutBody = z.object({
  enabled: z.boolean().optional(),
  httpBase: z.string().optional(),
  userId: z.string().optional(),
});
const LocalSubagentConfigPutBody = z.object({
  attended: z.boolean().optional(),
  agencyEnabled: z.boolean().optional(),
  command: z.string().optional(),
  additionalArgs: z.string().optional(),
}).refine((value) =>
  value.attended !== undefined || value.command !== undefined || value.additionalArgs !== undefined || value.agencyEnabled !== undefined, {
  message: 'provide attended, command, additionalArgs, and/or agencyEnabled',
});

const DebugSendRawBody = z.object({
  conversationId: z.string().min(1),
  activity: z.record(z.string(), z.unknown()),
  textPreview: z.string().optional(),
});
const OperatorMessageBody = z.object({
  id: z.string().trim().min(1).max(512),
  conversationId: z.string().min(1).max(512),
  botId: z.string().uuid().transform(value => value.toLowerCase()).optional(),
  text: z.string().min(1).max(16000).refine(value => value.trim().length > 0),
}).strict();

const ScheduleCreateBody = z.object({
  conversationId: z.string().min(1).refine(id => !isPersonalChatScopeId(id), 'Select a session, not Chat settings'),
  serviceUrl: z.string().min(1).optional(),
  tenantId: z.string().min(1).optional(),
  agentId: z.string().min(1).optional(),
  displayName: z.string().optional(),
  cron: z.string().min(1),
  prompt: z.string().min(1),
  // No .default() here: SchedulePatchBody = .partial() must leave an omitted
  // postMode as `undefined` (== "leave unchanged"), otherwise a partial PATCH
  // like the list's enable/disable toggle would silently reset a 'new_post'
  // schedule back to 'default'. create coerces undefined→'default' in the repo.
  postMode: z.enum(['default', 'new_post', 'new_thread']).optional(),
  chatPostMode: z.enum(['current', 'main', 'new_thread']).optional(),
  script: z.string().optional(),
  scriptRunner: z.string().default('local'),
  scriptCwd: z.string().optional(),
  scriptShell: z.string().default('pwsh'),
  scriptTimeoutMs: z.number().int().positive().max(15 * 60 * 1000).default(30_000),
  skipIfEmpty: z.boolean().default(true),
  skipIfFailed: z.boolean().default(true),
  coalesceLatest: z.boolean().optional(),
  enabled: z.boolean().default(true),
}).superRefine((body, ctx) => {
  if ((body.serviceUrl === undefined) !== (body.tenantId === undefined)) {
    ctx.addIssue({
      code: 'custom',
      message: 'serviceUrl and tenantId must be supplied together',
    });
  }
});

const SchedulePatchBody = z.object({
  toolAuthorizationVersion: z.string().regex(/^[a-f0-9]{64}$/).optional(),
  conversationId: z.string().min(1).refine(id => !isPersonalChatScopeId(id), 'Select a session, not Chat settings').optional(),
  serviceUrl: z.string().min(1).optional(),
  tenantId: z.string().min(1).optional(),
  agentId: z.string().min(1).optional(),
  displayName: z.string().optional(),
  cron: z.string().min(1).optional(),
  prompt: z.string().min(1).optional(),
  postMode: z.enum(['default', 'new_post', 'new_thread']).optional(),
  chatPostMode: z.enum(['current', 'main', 'new_thread']).optional(),
  script: z.string().optional(),
  scriptRunner: z.string().optional(),
  scriptCwd: z.string().optional(),
  scriptShell: z.string().optional(),
  scriptTimeoutMs: z.number().int().positive().max(15 * 60 * 1000).optional(),
  skipIfEmpty: z.boolean().optional(),
  skipIfFailed: z.boolean().optional(),
  coalesceLatest: z.boolean().optional(),
  enabled: z.boolean().optional(),
}).superRefine((body, ctx) => {
  if ((body.serviceUrl === undefined) !== (body.tenantId === undefined)) {
    ctx.addIssue({
      code: 'custom',
      message: 'serviceUrl and tenantId must be supplied together',
    });
  }
});

const PromptPutBody = z.object({ raw: z.string() });
const OpenInEditorBody = z.object({ path: z.string().min(1) });
const STATIC_HASH_RE = /^[a-f0-9]{16}$/;

/** Resolve an editor target strictly inside `agentsDir`, blocking sibling-prefix and symlink escapes. */
export function resolveOpenInEditorPath(rawPath: string, agentsDir: string): string | null {
  if (/[\r\n\0]/.test(rawPath)) return null;
  const lexicalRoot = resolvePath(agentsDir);
  const root = existsSync(agentsDir) ? realpathSync(agentsDir) : lexicalRoot;
  const rootPrefix = root.endsWith(sep) ? root : root + sep;
  const candidate = resolvePath(rawPath);
  const relFrom = (base: string) => (process.platform === 'win32'
    ? relative(base.toLowerCase(), candidate.toLowerCase())
    : relative(base, candidate));
  let relIn = relFrom(root);
  if (!relIn || relIn.startsWith('..') || isAbsolute(relIn)) {
    relIn = relFrom(lexicalRoot);
  }
  if (!relIn || relIn.startsWith('..') || isAbsolute(relIn)) return null;
  const abs = resolvePath(root, relIn);
  if (!abs.startsWith(rootPrefix)) return null;
  const target = existsSync(abs) ? realpathSync(abs) : abs;
  if (!target.startsWith(rootPrefix)) return null;
  return target;
}

/** Resolve a native editor executable so `spawn(..., { shell: false })` works without invoking a shell. */
export function resolveEditorExecutable(envEditor?: string): string {
  const editor = envEditor?.trim() || 'code';
  if (process.platform === 'win32' && editor.toLowerCase() === 'code') {
    const candidates = [
      process.env.LOCALAPPDATA ? join(process.env.LOCALAPPDATA, 'Programs', 'Microsoft VS Code', 'Code.exe') : '',
      process.env.ProgramFiles ? join(process.env.ProgramFiles, 'Microsoft VS Code', 'Code.exe') : '',
    ].filter(Boolean);
    for (const exe of candidates) {
      if (existsSync(exe)) return exe;
    }
  }
  return editor;
}

function computeStaticSnapshotHash(staticDir: string): string {
  const safeDir = resolveLocalPath(staticDir);
  if (!safeDir) throw new Error('invalid static directory');
  const hash = createHash('sha256');
  const files = readdirSync(safeDir, { recursive: true, withFileTypes: true })
    .filter((entry) => entry.isFile())
    .map((entry) => join(entry.parentPath, entry.name))
    .sort();
  for (const file of files) {
    hash.update(file.slice(safeDir.length + 1).replaceAll('\\', '/'));
    hash.update('\0');
    hash.update(readFileSync(file));
    hash.update('\0');
  }
  return hash.digest('hex').slice(0, 16);
}

export function resolveStaticBuild(candidates: string[]): { staticDir: string; assetHash: string } | null {
  for (const staticDir of candidates) {
    try {
      const manifest = JSON.parse(readFileSync(join(staticDir, 'asset-manifest.json'), 'utf8')) as {
        assetHash?: unknown;
      };
      if (typeof manifest.assetHash !== 'string' || !STATIC_HASH_RE.test(manifest.assetHash)) continue;
      const snapshotDir = join(staticDir, '_static', manifest.assetHash);
      if (computeStaticSnapshotHash(snapshotDir) !== manifest.assetHash) continue;
      const html = readFileSync(join(staticDir, 'index.html'), 'utf8');
      const references = [
        `_static/${manifest.assetHash}/app.js`,
        `_static/${manifest.assetHash}/styles-base.css`,
        `_static/${manifest.assetHash}/styles-shell.css`,
        `_static/${manifest.assetHash}/styles-pages.css`,
        `_static/${manifest.assetHash}/presentation.js`,
        `window.__twinStaticUrl('monaco-worker.js')`,
        `window.__twinStaticUrl('monaco/vs/loader.js')`,
        `window.__twinStaticBase = '/_static/${manifest.assetHash}'`,
        `window.__twinStaticUrl('monaco/vs')`,
      ];
      if (references.some((reference) => !html.includes(reference))) continue;
      return { staticDir, assetHash: manifest.assetHash };
    } catch {
      // Try the next candidate; an incomplete build must never get immutable headers.
    }
  }
  return null;
}

/**
 * Mount the SPA static assets onto an Express
 * app. Safe to call at boot — does NOT require the orchestrator bundle. The
 * full API surface (`registerWebRoutes`) is mounted later once the bundle is
 * up; until then the SPA still loads and shows the Settings page so the user
 * can onboard.
 *
 * Returns true if a static dir was found (and mounted); false if neither
 * dist/web/static/ nor src/web/static/ exists (dev edge-case).
 */
export function mountStaticUi(app: Express, log: (line: string) => void = console.log): boolean {
  const here = dirname(fileURLToPath(import.meta.url));
  const candidates = [
    join(here, '..', '..', 'dist', 'web', 'static'),
    join(here, 'static'),
  ];
  const build = resolveStaticBuild([...new Set(candidates)]);
  if (!build) {
    log(`[web] no static UI dir found (looked in ${candidates.join(', ')})`);
    return false;
  }
  const { staticDir } = build;
  const verifiedSnapshots = new Set<string>([build.assetHash]);
  const staticSnapshotRoot = resolvePath(staticDir, '_static');
  app.use(
    '/_static/:assetHash',
    (req, res, next) => {
      const assetHash = req.params.assetHash;
      const snapshotDir = STATIC_HASH_RE.test(assetHash) ? resolveSafeChild(staticSnapshotRoot, assetHash) : null;
      if (!snapshotDir || req.path === '/' || req.path.endsWith('.html')) {
        res.sendStatus(404);
        return;
      }
      if (!verifiedSnapshots.has(assetHash)) {
        try {
          if (computeStaticSnapshotHash(snapshotDir) !== assetHash) {
            res.sendStatus(404);
            return;
          }
          verifiedSnapshots.add(assetHash);
        } catch {
          res.sendStatus(404);
          return;
        }
      }
      express.static(snapshotDir, {
        immutable: true,
        index: false,
        maxAge: '1y',
      })(req, res, next);
    },
  );
  app.use(express.static(staticDir, {
    extensions: ['html'],
    setHeaders(res, filePath) {
      if (filePath === join(staticDir, 'index.html')) {
        res.setHeader('Cache-Control', 'private, no-cache');
      }
    },
  }));
  log(`[web] serving UI from ${staticDir}`);
  return true;
}

/**
 * Mount the full twin-main UI + API routes onto an existing Express app.
 *
 * Unlike twin-main's `startLocalServer` (which created its own app + called
 * `.listen()`), this just registers routes. The portal server.ts owns the
 * listener — both portal routes and these routes live on the same port,
 * which means one URL for the user and one AAD cookie domain.
 */
export function registerWebRoutes(app: Express, opts: LocalServerOptions): void {
  const log = opts.log ?? ((line) => console.log(line));
  const loadCopilotModels = () => {
    const timeoutMs = opts.copilotModelTimeoutMs ?? 10_000;
    return withTimeout(
      (opts.listCopilotModels ?? getCopilotModelCatalog)(),
      timeoutMs,
      `Copilot model discovery timed out after ${timeoutMs}ms`,
    );
  };
  const consoleSettings = opts.consoleSettings ?? new ConsoleSettings({
    botAppId: opts.botAppId, paths: opts.configPaths, conversations: opts.conversations, runtime: opts.orchestrator,
    inactiveConversations: opts.inactiveConversations,
    mainOverrides: opts.mainOverrides,
    onWorkingHoursChanged: () => { void opts.workingHoursScanner?.triggerScan('config-change'); },
  });
  const nativeTranscriptReader = new NativeTranscriptReader();
  const sendConversationLifecycleError = (res: express.Response, err: unknown): boolean => {
    if (!(err instanceof ConversationLifecycleError)) return false;
    res.status(409).json({ error: err.code, message: err.message });
    return true;
  };
  const sendTestChatLifecycleError = (res: express.Response, err: unknown): boolean => {
    if (!(err instanceof TestChatLifecycleError)) return false;
    res.status(409).json({ error: err.code, message: err.message });
    return true;
  };
  // express.json is registered on the host app already (server.ts).
  // Static UI is mounted at boot via `mountStaticUi`; we just register
  // the API endpoints here.

  // ---- conversations ----------------------------------------------------

  app.get('/api/twin/conversations', (_req, res) => {
    const rows = opts.conversations.list();
    const memberCounts = opts.members?.countsByConversation() ?? new Map<string, number>();
    const memberFetchTimes = new Map(rows.map((row) => [row.id, row.membersFetchedAt]));
    const threadCounts = new Map<string, number>();
    const latestByChannel = new Map<string, number>();
    for (const c of rows) {
      const scope = c.chatParentId ?? c.personalScopeId ?? channelScopeId(c.id);
      if (!scope || isPendingChannelThread(c.id)) continue;
      threadCounts.set(scope, (threadCounts.get(scope) ?? 0) + 1);
      latestByChannel.set(scope, Math.max(latestByChannel.get(scope) ?? 0, c.lastEventAt ?? 0));
    }
    const testChatCounts = new Map<string, number>();
    const latestByChat = new Map<string, number>();
    for (const testChat of opts.testChats.listAll()) {
      const baseId = opts.conversations.configScopeId(testChat.baseConversationId);
      testChatCounts.set(
        baseId,
        (testChatCounts.get(baseId) ?? 0) + 1,
      );
      latestByChat.set(
        baseId,
        Math.max(latestByChat.get(baseId) ?? 0, testChat.lastEventAt),
      );
    }
    res.json(
      rows.map((c, idx) => ({
        index: idx + 1,
        id: c.id,
        displayName: c.displayName,
        channelMetadata: c.channelMetadata,
        kind: c.kind,
        personalScopeId: c.personalScopeId,
        chatParentId: c.chatParentId ?? null,
        parentChatId: c.chatParentId ?? null,
        isChatSettings: isPersonalChatScopeId(c.id),
        firstSeenAt: c.firstSeenAt,
        lastEventAt: Math.max(
          c.lastEventAt ?? 0,
          latestByChannel.get(c.id) ?? 0,
          latestByChat.get(c.id) ?? 0,
        ) || null,
        enabled: opts.conversations.getEffective(c.id)?.enabled === 1,
        addedByName: c.addedByName,
        addedByOid: c.addedByOid,
        // Owner-added chats get an "owner" badge in the console. Compared
        // against the owner oid the laptop already knows (cfg.ownerOid).
        addedByIsOwner:
          !!opts.ownerAadId && c.addedByOid != null && c.addedByOid === opts.ownerAadId,
        eventCount: opts.events.countByConversation(c.id),
        inboundUserMessageCount: opts.events.countInboundTeamsUserMessages(c.id),
        memberCount: memberCounts.get(memberConversationId(c.id)) ?? 0,
        membersFetchedAt: memberFetchTimes.get(memberConversationId(c.id)) ?? null,
        pendingDepth: opts.orchestrator.describe(c.id).pendingDepth,
        // Channel-scope grouping: a THREAD (`…;messageid=…`) is hidden from the
        // top list and shown inside its channel's detail. childCount is the
        // table's "Threads / Chats" total: Channel Threads + channel sandboxes,
        // or Production Chat + Test chats for a personal/group Chat.
        isThread: !!c.chatParentId || isChannelThread(c.id),
        parentChannelId: channelScopeId(c.id),
        threadCount: threadCounts.get(c.id) ?? 0,
        testChatCount: testChatCounts.get(c.id) ?? 0,
        childCount: c.kind === 'channel' || isPersonalChatScopeId(c.id)
          ? (threadCounts.get(c.id) ?? 0) + (testChatCounts.get(c.id) ?? 0)
          : 1 + (threadCounts.get(c.id) ?? 0) + (testChatCounts.get(c.id) ?? 0),
      })),
    );
  });

  // Threads under a channel scope. Schedule occurrences surface immediately
  // with a null threadId, then retain their placeholder key when Teams binds
  // them to a real thread.
  app.get('/api/twin/conversations/:id/threads', (req, res) => {
    const rootId = req.params.id;
    const threads = isPersonalChatScopeId(rootId)
      ? opts.conversations.listPersonalSessions(rootId)
      : opts.conversations.listThreads(rootId);
    const threadById = new Map(threads.map((thread) => [thread.id, thread]));
    const latestByThread = new Map(
      (opts.events.latestMessages?.(threads.map((thread) => thread.id)) ?? [])
        .map((message) => [message.conversationId, message]),
    );
    const consumedThreadIds = new Set<string>();
    const scheduleById = new Map(opts.schedules.list().map((schedule) => [schedule.id, schedule]));
    const occurrenceRows = opts.schedules.listOccurrences(rootId)
      .filter((occurrence) => occurrence.scheduleId !== null)
      .map((occurrence) => {
        const schedule = occurrence.scheduleId ? scheduleById.get(occurrence.scheduleId) : undefined;
        const thread = occurrence.threadId ? threadById.get(occurrence.threadId) : undefined;
        if (occurrence.threadId) consumedThreadIds.add(occurrence.threadId);
        return {
          key: occurrence.id,
          placeholderKey: occurrence.id,
          occurrenceId: occurrence.id,
          scheduleId: occurrence.scheduleId,
          id: occurrence.threadId,
          threadId: occurrence.threadId,
          displayName:
            thread?.portalDisplayName
            ?? schedule?.displayName
            ?? thread?.displayName
            ?? occurrence.scheduleId
            ?? 'Scheduled run',
          kind: 'schedule-occurrence',
          createdAt: occurrence.createdAt,
          lastEventAt: thread?.lastEventAt ?? occurrence.createdAt,
          enabled: thread ? thread.enabled === 1 : true,
          eventCount: thread ? opts.events.countByConversation(thread.id) : 0,
          pendingDepth: thread ? opts.orchestrator.describe(thread.id).pendingDepth : 0,
          hasSession: thread?.hasSession ?? false,
          latestMessage: thread ? messagePreview(latestByThread.get(thread.id)) : null,
        };
      });
    const ordinaryRows = threads
      .filter((thread) => !consumedThreadIds.has(thread.id))
      .map((thread) => ({
        key: thread.id,
        placeholderKey: null,
        occurrenceId: null,
        scheduleId: null,
        id: thread.id,
        chatParentId: thread.chatParentId ?? null,
        parentChatId: thread.chatParentId ?? null,
        threadId: thread.id,
        displayName: thread.portalDisplayName ?? thread.displayName,
        kind: thread.kind,
        createdAt: thread.firstSeenAt,
        lastEventAt: thread.lastEventAt,
        enabled: thread.enabled === 1,
        eventCount: opts.events.countByConversation(thread.id),
        pendingDepth: opts.orchestrator.describe(thread.id).pendingDepth,
        hasSession: thread.hasSession,
        latestMessage: messagePreview(latestByThread.get(thread.id)),
        collaborationParentId: thread.collaborationPeerId ? thread.collaborationParentId : null,
        collaborationPeerId: thread.collaborationPeerId ?? null,
        collaborationPeerName: thread.collaborationPeerId
          ? opts.members?.getByMri(rootId, `28:${thread.collaborationPeerId}`)?.displayName ?? null : null,
      }));
    res.json(
      [...occurrenceRows, ...ordinaryRows]
        .sort((a, b) => (b.lastEventAt ?? b.createdAt) - (a.lastEventAt ?? a.createdAt)),
    );
  });

  const localApiRateLimit = rateLimit({
    windowMs: 60_000,
    limit: 1200,
    standardHeaders: true,
    legacyHeaders: false,
  });

  app.get('/api/twin/conversations/:id', localApiRateLimit, (req, res) => {
    // getEffective overlays the channel-scope config onto a channel THREAD
    // (identity-preserving) so the detail page shows the inherited values the
    // agent actually runs with. For 1:1 / group / channel-root it's identical
    // to get().
    const conv = opts.conversations.getEffective(String(req.params.id));
    if (!conv) {
      res.status(404).json({ error: 'NOT_FOUND' });
      return;
    }
    const stats = opts.orchestrator.describe(conv.id);
    const latestMessage = opts.events.latestMessages?.([conv.id])?.[0];
    const isOwnerPersonal = conv.kind === 'personal'
      && !!conv.tenantId
      && AAD_OBJECT_ID_PATTERN.test(conv.tenantId)
      && AAD_OBJECT_ID_PATTERN.test(opts.botAppId)
      && AAD_OBJECT_ID_PATTERN.test(opts.ownerAadId)
      && opts.conversations.hasPersonalIdentity?.(
        { tenantId: conv.tenantId, botAppId: opts.botAppId, userId: opts.ownerAadId },
        conv.id,
      ) === true;
    const resolvedChatId = conv.teamsChatId
      ?? (isOwnerPersonal ? personalTeamsChatId(opts.ownerAadId, opts.botAppId) ?? null : null);
    const legacyPersonalRoot = conv.kind === 'personal' && !conv.chatParentId && personalMessageThreadParentId(conv.id)
      ? conv.id.slice(conv.id.indexOf(';messageid=') + ';messageid='.length)
      : null;
    const teamsThreadId = resolvedChatId && legacyPersonalRoot
      ? teamsThreadConversationId(resolvedChatId, legacyPersonalRoot)
      : undefined;
    const teamsContext = currentConversationContext(
      resolvedChatId && resolvedChatId !== conv.teamsChatId ? { ...conv, teamsChatId: resolvedChatId } : conv,
      { botAppId: opts.botAppId, ...(teamsThreadId ? { teamsThreadId } : {}) },
    );
    const effectiveModelConfig = resolveConversationModelConfig(botMainFrontmatter(), conv);
    const effectiveAgentMode = conv.agentMode ?? botMainFrontmatter().agentMode;
    const ownerPersonalChat = opts.conversations.isOwnerPersonalChat?.(conv.id, {
      tenantId: conv.tenantId ?? undefined,
      botAppId: opts.botAppId,
      ownerAadId: opts.ownerAadId,
    }) === true;
    res.json({
      ...conv,
      effectiveModel: effectiveModelConfig.model ?? null,
      effectiveReasoningEffort: effectiveModelConfig.reasoningEffort ?? null,
      effectiveContextTier: effectiveModelConfig.contextTier ?? null,
      effectiveAgentMode,
      isOwnerPersonal: ownerPersonalChat,
      botMainAgentTrackerEnabled: opts.orchestrator?.getMainAgentTrackerEnabled?.() ?? false,
      botMainAgentTrackerVisibility: opts.orchestrator?.getProgressVisibility?.('main-agent-tracker') ?? 'owner',
      effectiveMainAgentTrackerEnabled: opts.orchestrator?.getMainAgentTrackerEnabled?.(conv.id) ?? false,
      effectiveMainAgentTrackerVisibility: opts.orchestrator?.getProgressVisibility?.('main-agent-tracker', conv.id) ?? 'owner',
      parentChatId: conv.chatParentId ?? null,
      teams: teamsContext.teams,
      teamsThreadUrl: teamsContext.teamsThreadUrl,
      teamsThreadUrlUnavailableReason: teamsContext.teamsThreadUrlUnavailableReason,
      effectiveAgentName: opts.conversations.effectiveAgentName(conv),
      authorizationLedgerCheck: opts.orchestrator.authorizationCheckingEligible?.(conv.id) === false
        ? 'legacy-session-skipped' : 'eligible',
      isChatSettings: isPersonalChatScopeId(conv.id),
      eventCount: opts.events.countByConversation(conv.id),
      pendingDepth: stats.pendingDepth,
      hasSession: conv.hasSession,
      latestMessage: messagePreview(latestMessage),
    });
  });

  const availableCopilotAgents = async (workspaceDir: string) => {
    const readDirAgents = (dir: string | null, source: 'workspace' | 'user') => {
      if (!dir || !existsSync(dir)) return [] as Array<{ name: string; source: 'workspace' | 'user'; toolsSetting: undefined }>;
      try {
        return readdirSync(dir)
          .filter(f => f.endsWith('.md'))
          .map(f => ({ name: f.slice(0, -3), source, toolsSetting: undefined }));
      } catch {
        return [];
      }
    };
    const safeWorkspace = resolveLocalPath(workspaceDir);
    const workspaceAgentsDir = safeWorkspace ? resolveSafeChild(safeWorkspace, join('.github', 'agents')) : null;
    const workspace = readDirAgents(workspaceAgentsDir, 'workspace');
    const global = readDirAgents(join(homedir(), '.copilot', 'agents'), 'user');
    return [...workspace, ...global.filter(a => !workspace.some(w => w.name === a.name))];
  };
  const botMainFrontmatter = () => {
    const overrides = typeof opts.mainOverrides?.getEffective === 'function'
      ? opts.mainOverrides.getEffective('default')
      : opts.mainOverrides?.getAll?.('default') ?? {};
    return applyMainOverrides(loadMainAgent('default'), overrides).frontmatter;
  };
  const botWorkspaceDir = () => botMainFrontmatter().workspaceDir;
  const markScopeConfiguredModelChanged = (conversationId: string) => {
    if (!opts.sessions?.markConfiguredModelChanged) return;
    const scopeId = opts.conversations.configScopeId(conversationId);
    const targets = new Set<string>([scopeId]);
    for (const row of opts.conversations.list()) {
      if (opts.conversations.configScopeId(row.id) === scopeId) targets.add(row.id);
    }
    for (const targetId of targets) opts.sessions.markConfiguredModelChanged(targetId);
  };

  const ChannelDefaultsBody = z.object({
    changes: z.record(z.string(), z.string().trim().min(1).nullable()),
  }).strict();

  app.get('/api/twin/channel-agent-defaults/config', (_req, res) => {
    res.json({ channelAgentDefaults: opts.conversations.getChannelAgentDefaults() });
  });
  app.put('/api/twin/channel-agent-defaults/config', async (req, res) => {
    const parsed = ChannelDefaultsBody.safeParse(req.body);
    if (!parsed.success || Object.keys(parsed.data.changes).some((id) => !/^19:[^;]+@thread\.tacv2$/.test(id))) {
      res.status(400).json({ error: 'INVALID_CHANNEL_AGENT_DEFAULTS',
        issues: parsed.success ? [] : parsed.error.issues });
      return;
    }
    try {
      for (const [id, name] of Object.entries(parsed.data.changes)) {
        if (!name) continue;
        const conv = opts.conversations.getEffective(id);
        const workspace = conv?.workspaceDir ?? botWorkspaceDir();
        if (!(await availableCopilotAgents(workspace)).some((agent) => agent.name === name)) {
          res.status(400).json({ error: 'AGENT_NOT_FOUND',
            message: `Copilot agent '${name}' is not available in ${workspace} or the user agent directory.` });
          return;
        }
      }
      const defaults = await patchLocalOverridesChannelAgentDefaults(opts.configPaths, parsed.data.changes);
      opts.conversations.setChannelAgentDefaults(defaults);
      res.json({ channelAgentDefaults: defaults });
    } catch (err) {
      webRouteLog.error('channel agent defaults update failed', { err: (err as Error).message,
        stack: (err as Error).stack });
      res.status(500).json({ error: 'CHANNEL_AGENT_DEFAULTS_FAILED', message: (err as Error).message });
    }
  });

  app.get('/api/twin/folders', localApiRateLimit, async (req, res) => {
    const requested = req.query.path;
    const validLocalPath = typeof requested === 'string' && (
      process.platform === 'win32'
        ? /^[a-z]:[\\/]/i.test(requested)
        : requested.startsWith('/') && !requested.startsWith('//')
    );
    const path = validLocalPath ? resolveLocalPath(requested) : null;
    if (!path) {
      res.status(400).json({ error: 'INVALID_PATH', message: 'Choose an absolute local path.' });
      return;
    }
    try {
      if (!(await stat(path)).isDirectory()) {
        res.status(400).json({ error: 'NOT_DIRECTORY', message: 'The selected path is not a folder.' });
        return;
      }
      const folders = (await readdir(path, { withFileTypes: true }))
        .filter((entry) => entry.isDirectory())
        .map((entry) => ({ name: entry.name, path: join(path, entry.name) }))
        .sort((a, b) => a.name.localeCompare(b.name));
      const parent = dirname(path);
      res.json({ path, parent: parent === path ? null : parent, folders });
    } catch (err) {
      const code = (err as NodeJS.ErrnoException).code;
      const status = code === 'ENOENT' || code === 'ENOTDIR' ? 404
        : code === 'EACCES' || code === 'EPERM' ? 403 : 500;
      res.status(status).json({ error: 'FOLDER_BROWSE_FAILED', message: (err as Error).message });
    }
  });

  app.get('/api/twin/conversations/:id/agents', async (req, res) => {
    const conv = opts.conversations.getEffective(req.params.id);
    if (!conv) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    try {
      const workspaceDir = conv.workspaceDir ?? botWorkspaceDir();
      const scope = opts.conversations.get(opts.conversations.configScopeId(conv.id));
      res.json({ name: conv.agentName, configuredName: scope?.agentName ?? null,
        inherited: scope?.agentName === null && conv.agentName !== null,
        defaultName: opts.conversations.getChannelAgentDefaults()[opts.conversations.configScopeId(conv.id)] ?? null,
        workspaceDir, agents: await availableCopilotAgents(workspaceDir) });
    } catch (err) {
      res.status(500).json({ error: 'LIST_FAILED', message: (err as Error).message });
    }
  });

  const SessionAgentBody = z.object({
    agentName: z.union([z.string(), z.null()]),
  }).strict();

  app.put('/api/twin/conversations/:id/session-agent', async (req, res) => {
    const conv = opts.conversations.get(req.params.id);
    if (!conv) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    if (conv.kind !== 'channel' || !isChannelThread(conv.id) || isPendingChannelThread(conv.id)) {
      res.status(400).json({ error: 'NOT_A_CHANNEL_SESSION' });
      return;
    }
    const parsed = SessionAgentBody.safeParse(req.body);
    if (!parsed.success || parsed.data.agentName !== null
      && parsed.data.agentName !== '' && parsed.data.agentName.trim() !== parsed.data.agentName) {
      res.status(400).json({ error: 'INVALID_SESSION_AGENT', issues: parsed.success ? [] : parsed.error.issues });
      return;
    }
    const value = parsed.data.agentName;
    try {
      const effective = opts.conversations.getEffective(conv.id)!;
      const selected = value === null ? effective.agentName : value || null;
      if (selected && !(await availableCopilotAgents(effective.workspaceDir ?? botWorkspaceDir()))
        .some((agent) => agent.name === selected)) {
        res.status(400).json({ error: 'AGENT_NOT_FOUND', message: `Copilot agent '${selected}' is not available in this workspace.` });
        return;
      }
      const appliedLive = await opts.orchestrator.setSessionAgentName(conv.id, value);
      const updated = opts.conversations.getEffective(conv.id)!;
      res.json({ agentName: updated.sessionAgentName, effectiveAgentName: opts.conversations.effectiveAgentName(updated), appliedLive });
    } catch (err) {
      if (sendConversationLifecycleError(res, err)) return;
      webRouteLog.error('session agent selection failed', { conversationId: conv.id,
        err: (err as Error).message, stack: (err as Error).stack });
      res.status(502).json({ error: 'SESSION_AGENT_SELECT_FAILED', message: (err as Error).message });
    }
  });

  app.post('/api/twin/conversations/:id/metadata/refresh', async (req, res) => {
    const conv = opts.conversations.get(req.params.id);
    if (!conv) { res.status(404).json({ error: 'Conversation not found' }); return; }
    if (conv.kind !== 'channel') { res.status(400).json({ error: 'Only channel metadata can be refreshed' }); return; }
    if (!opts.channelMetadata) { res.status(503).json({ error: 'Channel metadata reader is unavailable' }); return; }
    const result = await opts.channelMetadata.refresh(conv.id, 'manual');
    if (!result.ok) {
      res.status(502).json({ error: result.error?.message ?? 'Metadata lookup failed', code: result.error?.code });
      return;
    }
    const channelId = channelScopeId(conv.id) ?? conv.id;
    const channelName = opts.conversations.get(channelId)?.channelMetadata?.channelName;
    if (channelName) opts.conversations.setDisplayName(channelId, channelName);
    const threads = channelScopeId(conv.id) ? [conv] : opts.conversations.listThreads(conv.id);
    for (const thread of threads) opts.conversations.refreshObservedThreadTitle(thread.id);
    res.json({ ok: true, conversation: opts.conversations.getEffective(conv.id) });
  });

  app.get('/api/twin/conversations/:id/events', (req, res) => {
    const conv = opts.conversations.get(req.params.id);
    if (!conv) {
      res.status(404).json({ error: 'NOT_FOUND' });
      return;
    }
    const occurrence = typeof req.query.occurrence === 'string' && req.query.occurrence.length <= 512
      ? req.query.occurrence
      : null;
    if (occurrence) {
      res.json(opts.events.byOccurrence(conv.id, occurrence));
      return;
    }
    // Three read modes:
    //  - `?occurrence=<id>` → one durable schedule fire, chronological.
    //  - `?day=YYYY-MM-DD` → all events on that UTC day, chronological.
    //    Used by the conversation detail page's "go back to any date" view.
    //  - default → most recent N events (recent() is newest-first; reverse
    //    for chronological display, matching pre-existing UI expectations).
    const day = typeof req.query.day === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(req.query.day)
      ? req.query.day
      : null;
    if (day) {
      res.json(opts.events.byDay(conv.id, day));
      return;
    }
    const limit = Math.min(Math.max(parseInt(String(req.query.limit ?? '100'), 10) || 100, 1), 500);
    const rows = opts.events.recent(conv.id, limit).reverse();
    res.json(rows);
  });

  // List of UTC calendar days that contain any event for this conv +
  // per-day event count. Powers the date strip / picker in the detail
  // page. Cheap GROUP BY — capped only by the total events table size.
  app.get('/api/twin/conversations/:id/event-days', (req, res) => {
    const conv = opts.conversations.get(req.params.id);
    if (!conv) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    res.json(opts.events.daysWithEvents(conv.id));
  });

  // Registry of curated built-in MCP servers (issue #43) the per-chat toggle
  // UI renders. Metadata and tool names only — never the raw
  // `mcp` config block.
  app.get('/api/twin/builtin-mcp', (_req, res) => {
    res.json({ servers: listBuiltinMcpServers() });
  });
  app.get('/api/twin/workiq/config', (_req, res) => {
    res.json({
      enabled: opts.conversations.getAutoEnabledBuiltinMcp().includes(WORKIQ_MCP_ID),
      externalSource: getDiscoveredCliMcpServer(WORKIQ_MCP_ID) ?? null,
    });
  });
  app.put('/api/twin/workiq/config', async (req, res) => {
    const parsed = z.object({ enabled: z.boolean() }).strict().safeParse(req.body);
    if (!parsed.success) {
      res.status(400).json({ error: 'INVALID_CONFIG', message: 'Provide enabled as a boolean' });
      return;
    }
    try {
      await consoleSettings.update({ setting: 'workiq-default', enabled: parsed.data.enabled });
      res.json({ enabled: parsed.data.enabled });
    } catch (err) {
      webRouteLog.error('WorkIQ default update failed', { err: (err as Error).message });
      res.status(500).json({ error: 'WORKIQ_CONFIG_FAILED', message: (err as Error).message });
    }
  });

  app.patch('/api/twin/conversations/:id', localApiRateLimit, async (req, res) => {
    const conv = opts.conversations.get(String(req.params.id));
    if (!conv) {
      res.status(404).json({ error: 'NOT_FOUND' });
      return;
    }
    const rawBody = req.body && typeof req.body === 'object' && !Array.isArray(req.body)
      ? req.body as Record<string, unknown>
      : {};
    const definedKeys = Object.keys(rawBody).filter(k => rawBody[k] !== undefined);
    const isMainAgentTrackerOnly = definedKeys.length > 0
      && definedKeys.every(k => k === 'mainAgentTrackerEnabled' || k === 'mainAgentTrackerVisibility');
    if (conv.personalScopeId && !isMainAgentTrackerOnly) {
      res.status(409).json({ error: 'INHERITED_CHAT_SETTINGS', configScopeId: conv.personalScopeId,
        message: 'Edit the shared Chat settings, not an individual session.' });
      return;
    }
    if (conv.chatParentId && !isMainAgentTrackerOnly) {
      res.status(409).json({ error: 'INHERITED_CHAT_SETTINGS', configScopeId: opts.conversations.configScopeId(conv.id),
        message: 'Edit the parent chat settings, not an individual message thread.' });
      return;
    }
    const body = req.body as {
      displayName?: string | null;
      contextPrompt?: string | null;
      workspaceDir?: unknown;
      model?: unknown;
      reasoningEffort?: unknown;
      contextTier?: unknown;
      agentMode?: unknown;
      agentName?: unknown;
      allowedSubAgents?: string[] | null;
      enabledBuiltinMcp?: string[] | null;
      enabledBuiltinMcpTools?: Record<string, string[]> | null;
      copilotConnectorsEnabled?: boolean | null;
      subagentTracker?: boolean;
      mainAgentTrackerEnabled?: boolean | null;
      mainAgentTrackerVisibility?: 'owner' | 'public' | null;
      channelWorkspaceEnabled?: boolean | null;
      channelMemoryEnabled?: boolean | null;
      enabled?: boolean;
      messageProcessingMode?: 'sequential' | 'steering';
      steeringProfile?: 'open' | 'guarded';
      outboundRaiEnabled?: boolean;
      acknowledgeProcessingAndCost?: boolean;
    };
    if (body.mainAgentTrackerEnabled !== undefined || body.mainAgentTrackerVisibility !== undefined) {
      if (!requireOwnerConsoleMutation(req, res)) return;
      if (body.mainAgentTrackerEnabled !== undefined
        && body.mainAgentTrackerEnabled !== null
        && typeof body.mainAgentTrackerEnabled !== 'boolean') {
        res.status(400).json({ error: 'INVALID_MAIN_AGENT_TRACKER_ENABLED' }); return;
      }
      if (body.mainAgentTrackerVisibility !== undefined
        && body.mainAgentTrackerVisibility !== null
        && body.mainAgentTrackerVisibility !== 'owner'
        && body.mainAgentTrackerVisibility !== 'public') {
        res.status(400).json({ error: 'INVALID_MAIN_AGENT_TRACKER_VISIBILITY' }); return;
      }
      if (body.mainAgentTrackerVisibility === 'public'
        && opts.conversations.isOwnerPersonalChat?.(conv.id, {
          tenantId: conv.tenantId ?? undefined,
          botAppId: opts.botAppId,
          ownerAadId: opts.ownerAadId,
        }) === true) {
        res.status(400).json({
          error: 'OWNER_PERSONAL_VISIBILITY_FIXED',
          message: 'Owner 1:1 chats always use owner-only visibility.',
        }); return;
      }
    }
    if (body.outboundRaiEnabled !== undefined) {
      if (!requireOwnerConsoleRequest(req, res)) return;
      const site = req.get('sec-fetch-site');
      if (site && site !== 'same-origin' && site !== 'none') {
        res.status(403).json({ error: 'OWNER_CONSOLE_ONLY' }); return;
      }
      if (typeof body.outboundRaiEnabled !== 'boolean') {
        res.status(400).json({ error: 'INVALID_OUTBOUND_RAI_ENABLED' }); return;
      }
      if (isChannelThread(conv.id)) {
        res.status(409).json({ error: 'INHERITED_CHANNEL_SETTINGS',
          configScopeId: opts.conversations.configScopeId(conv.id) }); return;
      }
      if (body.outboundRaiEnabled && body.acknowledgeProcessingAndCost !== true) {
        res.status(400).json({ error: 'PROCESSING_AND_COST_CONSENT_REQUIRED' }); return;
      }
    }
    if (body.channelMemoryEnabled !== undefined) {
      if (!requireOwnerConsoleRequest(req, res)) return;
      const site = req.get('sec-fetch-site');
      if (site && site !== 'same-origin' && site !== 'none') {
        res.status(403).json({ error: 'OWNER_CONSOLE_ONLY' }); return;
      }
      if ((body.channelMemoryEnabled !== null && typeof body.channelMemoryEnabled !== 'boolean') || conv.kind !== 'channel') {
        res.status(400).json({ error: 'INVALID_CHANNEL_MEMORY_SETTING' }); return;
      }
      if (isChannelThread(conv.id)) {
        res.status(409).json({ error: 'INHERITED_CHANNEL_SETTINGS',
          configScopeId: opts.conversations.configScopeId(conv.id) }); return;
      }
    }
    if (body.channelWorkspaceEnabled !== undefined) {
      if ((body.channelWorkspaceEnabled !== null && typeof body.channelWorkspaceEnabled !== 'boolean') || conv.kind !== 'channel') {
        res.status(400).json({ error: 'INVALID_CHANNEL_WORKSPACE_ENABLED' });
        return;
      }
      if (conv.kind !== 'channel') {
        res.status(400).json({ error: 'CHANNEL_WORKSPACE_REQUIRES_CHANNEL' });
        return;
      }
      if (isChannelThread(conv.id)) {
        res.status(409).json({ error: 'INHERITED_CHANNEL_SETTINGS',
          configScopeId: opts.conversations.configScopeId(conv.id),
          message: 'Edit Channel settings, not an individual thread.' });
        return;
      }
    }
    if (body.workspaceDir !== undefined && body.workspaceDir !== null) {
      const safeWorkspaceDir = typeof body.workspaceDir === 'string' && isAbsolute(body.workspaceDir)
        ? resolveLocalPath(body.workspaceDir)
        : null;
      if (!safeWorkspaceDir) {
        res.status(400).json({ error: 'INVALID_WORKSPACE_DIR', message: 'workspaceDir must be an absolute directory or null' });
        return;
      }
      try {
        if (!statSync(safeWorkspaceDir).isDirectory()) {
          res.status(400).json({ error: 'INVALID_WORKSPACE_DIR', message: 'workspaceDir must be a directory' });
          return;
        }
      } catch {
        res.status(400).json({ error: 'INVALID_WORKSPACE_DIR', message: 'workspaceDir does not exist or is not accessible' });
        return;
      }
      body.workspaceDir = safeWorkspaceDir;
    }
    const hasModelPatch = body.model !== undefined || body.reasoningEffort !== undefined || body.contextTier !== undefined;
    let normalizedModel: string | null | undefined;
    let normalizedEffort: ReasoningEffortLevel | null | undefined;
    let normalizedTier: ContextTierLevel | null | undefined;
    if (hasModelPatch) {
      if (isChannelThread(conv.id)) {
        res.status(409).json({
          error: 'INHERITED_CHANNEL_SETTINGS',
          configScopeId: opts.conversations.configScopeId(conv.id),
          message: 'Edit Channel settings, not an individual thread.',
        });
        return;
      }
      if (body.model !== undefined) {
        if (body.model === null) {
          normalizedModel = null;
        } else if (typeof body.model === 'string') {
          const trimmed = body.model.trim();
          if (!trimmed || trimmed.length > 128 || /[\s\x00-\x1f\x7f]/.test(trimmed)) {
            res.status(400).json({ error: 'INVALID_MODEL', message: 'model must be a non-empty model id or null' });
            return;
          }
          normalizedModel = trimmed;
        } else {
          res.status(400).json({ error: 'INVALID_MODEL', message: 'model must be a non-empty model id or null' });
          return;
        }
      }
      if (body.reasoningEffort !== undefined) {
        if (body.reasoningEffort === null) {
          normalizedEffort = null;
        } else {
          const parsed = ReasoningEffortSchema.safeParse(body.reasoningEffort);
          if (!parsed.success) {
            res.status(400).json({ error: 'INVALID_REASONING_EFFORT', message: 'reasoningEffort must be a valid effort id or null' });
            return;
          }
          normalizedEffort = parsed.data;
        }
      }
      if (body.contextTier !== undefined) {
        if (body.contextTier === null) {
          normalizedTier = null;
        } else {
          const parsed = ContextTierSchema.safeParse(body.contextTier);
          if (!parsed.success) {
            res.status(400).json({ error: 'INVALID_CONTEXT_TIER', message: 'contextTier must be default, long_context, or null' });
            return;
          }
          normalizedTier = parsed.data;
        }
      }
      const baseFm = botMainFrontmatter();
      const effectiveBefore = opts.conversations.getEffective(conv.id)!;
      const nextModel = normalizedModel !== undefined ? normalizedModel : effectiveBefore.model;
      const nextEffort = normalizedEffort !== undefined ? normalizedEffort : effectiveBefore.reasoningEffort;
      const nextTier = normalizedTier !== undefined ? normalizedTier : effectiveBefore.contextTier;
      const resolvedBefore = resolveConversationModelConfig(baseFm, effectiveBefore, { includeEnvContextTier: false });
      const resolvedAfter = resolveConversationModelConfig(baseFm, {
        model: nextModel,
        reasoningEffort: nextEffort,
        contextTier: nextTier,
      }, { includeEnvContextTier: false });
      const clearingAllOverrides = nextModel === null && nextEffort === null && nextTier === null;
      const modelChanged =
        effectiveBefore.model !== nextModel
        || effectiveBefore.reasoningEffort !== nextEffort
        || effectiveBefore.contextTier !== nextTier
        || resolvedBefore.model !== resolvedAfter.model
        || resolvedBefore.reasoningEffort !== resolvedAfter.reasoningEffort
        || resolvedBefore.contextTier !== resolvedAfter.contextTier;
      if (resolvedAfter.model === 'fusion' && (nextEffort !== null || nextTier !== null)) {
        res.status(400).json({
          error: 'INVALID_MODEL_CONFIG',
          message: 'Fusion manages reasoning effort and context tier automatically. Clear effort and context tier overrides first.',
        });
        return;
      }
      if (modelChanged && !clearingAllOverrides && resolvedAfter.model && resolvedAfter.model !== 'fusion'
        && (nextEffort !== null || nextTier !== null)) {
        let models: CopilotModelCatalogEntry[];
        try {
          models = await loadCopilotModels();
        } catch (err) {
          webRouteLog.error('Copilot model discovery failed before conversation model save', {
            conversationId: conv.id, err: (err as Error).message,
          });
          res.status(503).json({
            error: 'COPILOT_MODELS_UNAVAILABLE',
            message: `Settings were not saved because model capabilities could not be checked: ${(err as Error).message}`,
          });
          return;
        }
        const catalogModel = models.find(entry => entry.id === resolvedAfter.model);
        if (catalogModel) {
          if (nextEffort !== null && !catalogModel.reasoningEfforts.includes(nextEffort)) {
            res.status(400).json({
              error: 'INVALID_MODEL_CONFIG',
              message: `Reasoning effort ${nextEffort} is not supported by ${catalogModel.id}. Supported: ${catalogModel.reasoningEfforts.join(', ') || 'model default only'}.`,
            });
            return;
          }
          if (nextTier !== null && !catalogModel.contextTiers.some(tier => tier.id === nextTier)) {
            res.status(400).json({
              error: 'INVALID_MODEL_CONFIG',
              message: `Context tier ${nextTier} is not supported by ${catalogModel.id}. Supported: ${catalogModel.contextTiers.map(tier => tier.id).join(', ')}.`,
            });
            return;
          }
        }
      }
    }
    if (body.agentMode !== undefined) {
      if (isChannelThread(conv.id)) {
        res.status(409).json({
          error: 'INHERITED_CHANNEL_SETTINGS',
          configScopeId: opts.conversations.configScopeId(conv.id),
          message: 'Edit Channel settings, not an individual thread.',
        });
        return;
      }
      if (body.agentMode !== null && !isConversationAgentMode(body.agentMode)) {
        res.status(400).json({
          error: 'INVALID_AGENT_MODE',
          message: "agentMode must be 'interactive', 'autopilot', or null",
        });
        return;
      }
    }
    if (body.agentName !== undefined && body.agentName !== null
        && (typeof body.agentName !== 'string' || !body.agentName.trim())) {
      res.status(400).json({ error: 'INVALID_AGENT_NAME', message: 'agentName must be a listed agent name or null' });
      return;
    }
    if (body.agentName !== undefined || body.workspaceDir !== undefined) {
      try {
        const effective = opts.conversations.getEffective(conv.id)!;
        const workspaceDir = (body.workspaceDir === undefined ? effective.workspaceDir : body.workspaceDir)
          ?? botWorkspaceDir();
        const name = body.agentName === undefined ? effective.agentName : body.agentName;
        if (name && !(await availableCopilotAgents(workspaceDir as string)).some((agent) => agent.name === name)) {
          res.status(400).json({ error: 'AGENT_NOT_FOUND', message: `Copilot agent '${name}' is not available in ${workspaceDir} or the user agent directory.` });
          return;
        }
      } catch (err) {
        res.status(500).json({ error: 'AGENT_VALIDATION_FAILED', message: (err as Error).message });
        return;
      }
    }
    if (
      body.messageProcessingMode !== undefined
      && body.messageProcessingMode !== 'sequential'
      && body.messageProcessingMode !== 'steering'
    ) {
      res.status(400).json({ error: 'INVALID_MESSAGE_PROCESSING_MODE' });
      return;
    }
    if (
      body.steeringProfile !== undefined
      && body.steeringProfile !== 'open'
      && body.steeringProfile !== 'guarded'
    ) {
      res.status(400).json({ error: 'INVALID_STEERING_PROFILE' });
      return;
    }
    if (body.displayName !== undefined && body.displayName !== null && typeof body.displayName !== 'string') {
      res.status(400).json({ error: 'INVALID_DISPLAY_NAME' });
      return;
    }
    if (body.contextPrompt !== undefined && body.contextPrompt !== null && typeof body.contextPrompt !== 'string') {
      res.status(400).json({ error: 'INVALID_CONTEXT_PROMPT' });
      return;
    }
    if (body.enabledBuiltinMcp !== undefined) {
      // null = none enabled; an array (even
      // empty) is an explicit list of built-in MCP registry ids.
      if (body.enabledBuiltinMcp !== null && !Array.isArray(body.enabledBuiltinMcp)) {
        res.status(400).json({ error: 'INVALID_ENABLED_BUILTIN_MCP' });
        return;
      }
      if (Array.isArray(body.enabledBuiltinMcp)) {
        const knownIds = builtinMcpIds();
        for (const id of body.enabledBuiltinMcp) {
          if (typeof id !== 'string' || id.length === 0 || !knownIds.has(id)) {
            res.status(400).json({ error: 'INVALID_ENABLED_BUILTIN_MCP' });
            return;
          }
        }
      }
    }
    if (body.enabledBuiltinMcpTools != null && !builtinMcpToolsSchema.safeParse(body.enabledBuiltinMcpTools).success) {
      res.status(400).json({ error: 'INVALID_ENABLED_BUILTIN_MCP_TOOLS' });
      return;
    }
    if (body.copilotConnectorsEnabled !== undefined
      && body.copilotConnectorsEnabled !== null
      && typeof body.copilotConnectorsEnabled !== 'boolean') {
      res.status(400).json({ error: 'INVALID_COPILOT_CONNECTORS_ENABLED' });
      return;
    }
    if (body.enabled !== undefined && typeof body.enabled !== 'boolean') {
      res.status(400).json({ error: 'INVALID_ENABLED' });
      return;
    }

    // Apply only after every field and scope check has passed.
    if (body.displayName !== undefined) {
      opts.conversations.setDisplayName(conv.id, body.displayName ?? null);
    }
    if (body.contextPrompt !== undefined) {
      opts.conversations.setContextPrompt(conv.id, body.contextPrompt);
    }
    if (body.workspaceDir !== undefined) {
      opts.conversations.setWorkspaceDir(conv.id, body.workspaceDir as string | null);
    }
    if (hasModelPatch) {
      const baseFm = botMainFrontmatter();
      const beforeModel = resolveConversationModelConfig(baseFm, opts.conversations.getEffective(conv.id));
      opts.conversations.setModelConfig(conv.id, {
        ...(normalizedModel !== undefined ? { model: normalizedModel } : {}),
        ...(normalizedEffort !== undefined ? { reasoningEffort: normalizedEffort } : {}),
        ...(normalizedTier !== undefined ? { contextTier: normalizedTier } : {}),
      });
      const afterModel = resolveConversationModelConfig(baseFm, opts.conversations.getEffective(conv.id));
      if (
        beforeModel.model !== afterModel.model
        || beforeModel.reasoningEffort !== afterModel.reasoningEffort
        || beforeModel.contextTier !== afterModel.contextTier
      ) {
        markScopeConfiguredModelChanged(conv.id);
      }
    }
    if (body.agentMode !== undefined) {
      opts.conversations.setAgentMode(conv.id, body.agentMode as ConversationAgentMode | null);
    }
    if (body.agentName !== undefined) {
      opts.conversations.setAgentName(conv.id, body.agentName as string | null);
    }
    if (body.enabledBuiltinMcp !== undefined || body.enabledBuiltinMcpTools !== undefined) {
      opts.conversations.setEnabledBuiltinMcp(conv.id, body.enabledBuiltinMcp, body.enabledBuiltinMcpTools);
    }
    if (body.copilotConnectorsEnabled !== undefined) {
      opts.conversations.setCopilotConnectorsEnabled(conv.id, body.copilotConnectorsEnabled);
    }
    if (body.enabled !== undefined) {
      // Per-chat on/off switch (v18). Read fresh by the orchestrator each turn,
      // so it takes effect on the next message with no worker restart.
      opts.conversations.setEnabled(conv.id, body.enabled);
      if (body.enabled && conv.kind === 'personal') {
        void opts.orchestrator?.notifyOwnerPersonalSetupOnEnabled?.(conv.id, 'console_enable').catch(() => {});
      }
    }
    if (body.messageProcessingMode !== undefined) {
      opts.conversations.setMessageProcessingMode(conv.id, body.messageProcessingMode);
    }
    if (body.outboundRaiEnabled !== undefined) {
      opts.conversations.setOutboundRaiEnabled(conv.id, body.outboundRaiEnabled);
    }
    if (body.steeringProfile !== undefined) {
      opts.conversations.setSteeringProfile(conv.id, body.steeringProfile);
    }
    if (body.mainAgentTrackerEnabled !== undefined || body.mainAgentTrackerVisibility !== undefined) {
      opts.conversations.setMainAgentTracker(conv.id, {
        enabled: body.mainAgentTrackerEnabled,
        visibility: body.mainAgentTrackerVisibility,
      });
    }
    const updated = opts.conversations.getEffective(conv.id);
    const updatedModelConfig = resolveConversationModelConfig(botMainFrontmatter(), updated);
    const updatedEffectiveAgentMode = updated?.agentMode ?? botMainFrontmatter().agentMode;
    const updatedOwnerPersonal = updated ? opts.conversations.isOwnerPersonalChat?.(updated.id, {
      tenantId: updated.tenantId ?? undefined,
      botAppId: opts.botAppId,
      ownerAadId: opts.ownerAadId,
    }) === true : false;
    res.json({
      ...updated,
      effectiveModel: updatedModelConfig.model ?? null,
      effectiveReasoningEffort: updatedModelConfig.reasoningEffort ?? null,
      effectiveContextTier: updatedModelConfig.contextTier ?? null,
      effectiveAgentMode: updatedEffectiveAgentMode,
      isOwnerPersonal: updatedOwnerPersonal,
      botMainAgentTrackerEnabled: opts.orchestrator?.getMainAgentTrackerEnabled?.() ?? false,
      botMainAgentTrackerVisibility: opts.orchestrator?.getProgressVisibility?.('main-agent-tracker') ?? 'owner',
      effectiveMainAgentTrackerEnabled: opts.orchestrator?.getMainAgentTrackerEnabled?.(conv.id) ?? false,
      effectiveMainAgentTrackerVisibility: opts.orchestrator?.getProgressVisibility?.('main-agent-tracker', conv.id) ?? 'owner',
    });
  });

  const RenameTabBody = z.object({
    displayName: z.string().trim().min(1).max(120).nullable(),
  });

  app.patch('/api/twin/conversations/:id/tab-name', (req, res) => {
    const conv = opts.conversations.get(req.params.id);
    if (!conv) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    if ((!isChannelThread(conv.id) && !conv.personalScopeId && !conv.chatParentId) || isPendingChannelThread(conv.id)) {
      res.status(400).json({ error: 'NOT_A_RENAMEABLE_THREAD' });
      return;
    }
    const parse = RenameTabBody.safeParse(req.body);
    if (!parse.success) {
      res.status(400).json({ error: 'INVALID_BODY', issues: parse.error.issues });
      return;
    }
    opts.conversations.setPortalDisplayName(conv.id, parse.data.displayName);
    res.json(opts.conversations.get(conv.id));
  });

  app.post('/api/twin/conversations/:id/restart-worker', async (req, res) => {
    const conv = opts.conversations.get(req.params.id);
    if (!conv) {
      res.status(404).json({ error: 'NOT_FOUND' });
      return;
    }
    const channelWide = req.body?.channelWide;
    const scopeWide = req.body?.scopeWide;
    if (channelWide !== undefined && typeof channelWide !== 'boolean') {
      res.status(400).json({ error: 'INVALID_CHANNEL_RESTART', message: 'channelWide must be a boolean.' });
      return;
    }
    if (channelWide && (conv.kind !== 'channel' || isChannelThread(conv.id))) {
      res.status(400).json({ error: 'INVALID_CHANNEL_RESTART', message: 'Channel-wide restart requires Channel settings.' });
      return;
    }
    if (scopeWide !== undefined && typeof scopeWide !== 'boolean') {
      res.status(400).json({ error: 'INVALID_SCOPE_RESTART', message: 'scopeWide must be a boolean.' });
      return;
    }
    if (scopeWide && opts.conversations.configScopeId(conv.id) !== conv.id) {
      res.status(400).json({ error: 'INVALID_SCOPE_RESTART', message: 'Scope-wide restart requires the shared chat or channel settings owner.' });
      return;
    }
    try {
      const wide = channelWide || scopeWide;
      const scope: NonNullable<WorkerRestartContext['scope']> = isPersonalChatScopeId(conv.id)
        ? 'personal-scope'
        : channelWide
          ? 'channel-wide'
          : scopeWide
            ? 'scope-wide'
            : 'single';
      const targets = isPersonalChatScopeId(conv.id)
        ? opts.conversations.list()
          .filter(c => c.id !== conv.id && !isPersonalTaskConversationId(c.id) && opts.conversations.configScopeId(c.id) === conv.id)
          .map(c => c.id)
        : wide
          ? opts.conversations.list()
            .filter(c => opts.conversations.configScopeId(c.id) === conv.id && !isPersonalTaskConversationId(c.id))
            .map(c => c.id)
          : [conv.id];
      const restarted: string[] = [];
      const interrupted: InterruptedTurnOutcome[] = [];
      const hasDetailed = typeof opts.orchestrator.shutdownWorkerDetailed === 'function';
      for (const id of targets) {
        if (hasDetailed) {
          const outcome = await opts.orchestrator.shutdownWorkerDetailed(id, {
            reason: 'worker-restart',
            scope,
            route: 'POST /api/twin/conversations/:id/restart-worker',
            requestedConversationId: conv.id,
          });
          if (outcome.hadRunningWorker) restarted.push(id);
          if (outcome.interrupted) interrupted.push(outcome.interrupted);
        } else {
          if (await opts.orchestrator.shutdownWorker(id)) restarted.push(id);
        }
      }
      if (isPersonalChatScopeId(conv.id) || wide) {
        for (const tc of opts.testChats.listAll()) {
          if (opts.conversations.configScopeId(tc.baseConversationId) === conv.id) {
            if (await opts.testChatRegistry.restart(tc.id)) restarted.push(tc.id);
          }
        }
      }
      const killed = restarted.length > 0;
      if (!hasDetailed) {
        res.json({ ok: true, hadRunningWorker: killed });
        return;
      }
      res.json({
        ok: true,
        hadRunningWorker: killed,
        scope,
        restartedCount: restarted.length,
        interruptedCount: interrupted.length,
        interrupted,
      });
    } catch (err) {
      if (sendConversationLifecycleError(res, err)) return;
      webRouteLog.error('conversation restart-worker failed', {
        conversationId: conv.id,
        err: (err as Error).message,
        stack: (err as Error).stack,
      });
      res.status(500).json({ error: 'RESTART_WORKER_FAILED', message: (err as Error).message });
    }
  });

  app.post('/api/twin/conversations/:id/new-session', async (req, res) => {
    const conv = opts.conversations.get(req.params.id);
    if (!conv) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    if (isPersonalChatScopeId(conv.id) || (conv.kind === 'channel' && !isChannelThread(conv.id))) {
      res.status(409).json({
        error: 'NO_CONVERSATION_SESSION',
        message: 'Channel settings do not own a conversation session.',
      });
      return;
    }
    try {
      const result = await opts.orchestrator.startNewSession(conv.id);
      res.json({ ok: true, ...result });
    } catch (err) {
      if (sendConversationLifecycleError(res, err)) return;
      webRouteLog.error('conversation new-session failed', {
        conversationId: conv.id,
        err: (err as Error).message,
        stack: (err as Error).stack,
      });
      res.status(500).json({ error: 'NEW_SESSION_FAILED', message: (err as Error).message });
    }
  });

  // Manually compact the live worker's SDK session (summarize + trim history).
  // The SDK auto-compacts near the context limit; this button triggers it on
  // demand. 409 NO_WORKER when there's no live session to compact.
  app.post('/api/twin/conversations/:id/compact', async (req, res) => {
    const conv = opts.conversations.get(req.params.id);
    if (!conv) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    try {
      const result = await opts.orchestrator.compactWorker(conv.id);
      if (!result) { res.status(409).json({ error: 'NO_WORKER' }); return; }
      res.json({ ok: true, ...result });
    } catch (err) {
      if (sendConversationLifecycleError(res, err)) return;
      res.status(500).json({ error: 'COMPACT_FAILED', message: (err as Error).message });
    }
  });

  // Abort the in-flight turn of the live worker (keeps the session alive so the
  // next turn can proceed). `aborted:false` means nothing was running.
  app.post('/api/twin/conversations/:id/abort-turn', async (req, res) => {
    const conv = opts.conversations.get(req.params.id);
    if (!conv) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    try {
      const aborted = await opts.orchestrator.abortWorkerTurn(conv.id);
      res.json({ ok: true, aborted });
    } catch (err) {
      if (sendConversationLifecycleError(res, err)) return;
      res.status(500).json({ error: 'ABORT_FAILED', message: (err as Error).message });
    }
  });

  const decidePermissionBody = z.object({
    botAppId: z.string().trim().min(1).max(128),
    sessionId: z.string().trim().min(1).max(256),
    operationDigest: z.string().regex(/^[0-9a-f]{32}$/),
    decision: z.string().trim().min(1).max(64),
  }).strict();

  const handleConsolePermissionDecision = async (
    req: express.Request,
    res: express.Response,
    conversationId: string,
  ) => {
    const site = req.get('sec-fetch-site');
    if (site && site !== 'same-origin' && site !== 'none') {
      res.status(403).json({ ok: false, code: 'CROSS_SITE_FORBIDDEN', message: 'Cross-site permission decision rejected.' });
      return;
    }
    const parsed = decidePermissionBody.safeParse(req.body);
    if (!parsed.success) {
      res.status(400).json({ ok: false, code: 'INVALID_BODY', message: 'Missing or invalid permission decision payload.' });
      return;
    }
    const outcome = await opts.orchestrator.nativePermissions.submitDecision({
      botAppId: parsed.data.botAppId,
      conversationId,
      sessionId: parsed.data.sessionId,
      requestId: String(req.params.requestId ?? '').trim(),
      operationDigest: parsed.data.operationDigest,
      decision: parsed.data.decision,
      surface: 'console',
      principal: opts.ownerUpn || opts.ownerAadId || 'console-owner',
    });
    if (!outcome.ok) {
      const status = outcome.code === 'NOT_FOUND' ? 404
        : outcome.code === 'ALREADY_DECIDED' || outcome.code === 'ALREADY_RESOLVED' || outcome.code === 'SESSION_INACTIVE' ? 409
          : outcome.code === 'BOT_MISMATCH' || outcome.code === 'DIGEST_MISMATCH' ? 403
            : outcome.code === 'INVALID_DECISION' ? 400
              : 502;
      res.status(status).json(outcome);
      return;
    }
    res.json(outcome);
  };

  app.get('/api/twin/conversations/:id/pending-permissions', (req, res) => {
    const conv = opts.conversations.get(req.params.id);
    if (!conv) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    res.json({ items: opts.orchestrator.nativePermissions.listForConversation(conv.id) });
  });

  app.post('/api/twin/conversations/:id/pending-permissions/:requestId/decide', async (req, res) => {
    const conv = opts.conversations.get(req.params.id);
    if (!conv) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    await handleConsolePermissionDecision(req, res, conv.id);
  });

  const decideElicitationBody = z.object({
    botAppId: z.string().trim().min(1).max(128),
    sessionId: z.string().trim().min(1).max(256),
    promptDigest: z.string().regex(/^[0-9a-f]{32}$/),
    action: z.enum(['accept', 'decline', 'cancel']),
    content: z.record(z.string(), z.unknown()).optional(),
  }).strict();

  const handleConsoleElicitationDecision = async (
    req: express.Request,
    res: express.Response,
    conversationId: string,
  ) => {
    const site = req.get('sec-fetch-site');
    if (site && site !== 'same-origin' && site !== 'none') {
      res.status(403).json({ ok: false, code: 'CROSS_SITE_FORBIDDEN', message: 'Cross-site elicitation decision rejected.' });
      return;
    }
    const parsed = decideElicitationBody.safeParse(req.body);
    if (!parsed.success) {
      res.status(400).json({ ok: false, code: 'INVALID_BODY', message: 'Missing or invalid elicitation response payload.' });
      return;
    }
    const outcome = await opts.orchestrator.nativeElicitations.submitDecision({
      botAppId: parsed.data.botAppId,
      conversationId,
      sessionId: parsed.data.sessionId,
      requestId: String(req.params.requestId ?? '').trim(),
      promptDigest: parsed.data.promptDigest,
      action: parsed.data.action,
      content: parsed.data.content,
      surface: 'console',
      principal: opts.ownerUpn || opts.ownerAadId || 'console-owner',
    });
    if (!outcome.ok) {
      const status = outcome.code === 'NOT_FOUND' ? 404
        : outcome.code === 'ALREADY_DECIDED' || outcome.code === 'ALREADY_RESOLVED' || outcome.code === 'SESSION_INACTIVE' ? 409
          : outcome.code === 'BOT_MISMATCH' || outcome.code === 'DIGEST_MISMATCH' ? 403
            : outcome.code === 'INVALID_ACTION' || outcome.code === 'INVALID_CONTENT' ? 400
              : 502;
      res.status(status).json(outcome);
      return;
    }
    res.json(outcome);
  };

  app.get('/api/twin/conversations/:id/pending-elicitations', (req, res) => {
    const conv = opts.conversations.get(req.params.id);
    if (!conv) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    res.json({ items: opts.orchestrator.nativeElicitations.listForConversation(conv.id) });
  });

  app.post('/api/twin/conversations/:id/pending-elicitations/:requestId/decide', async (req, res) => {
    const conv = opts.conversations.get(req.params.id);
    if (!conv) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    await handleConsoleElicitationDecision(req, res, conv.id);
  });

  // ── Scope intents ──────────────────────────────────────────────────────
  // Pre-register a context_prompt for a conversation that doesn't exist
  // yet. The orchestrator consumes the intent file on the conversation's
  // first inbound message, so the very first turn is already scoped.

  const scopeIntentDir = join(homedir(), '.twin', 'scope-intents');

  app.post('/api/twin/scope-intents', localApiRateLimit, (req, res) => {
    const body = req.body as {
      conversationId?: string;
      contextPrompt?: string;
      displayName?: string;
    };
    if (!body.conversationId || !body.contextPrompt) {
      res.status(400).json({ error: 'MISSING_FIELDS', required: ['conversationId', 'contextPrompt'] });
      return;
    }
    mkdirSync(scopeIntentDir, { recursive: true });
    const fileName = `${Date.now()}-${randomUUID().slice(0, 8)}.json`;
    writeFileSync(join(scopeIntentDir, fileName), JSON.stringify(body, null, 2), 'utf8');
    res.json({ ok: true, file: fileName });
  });

  app.get('/api/twin/scope-intents', localApiRateLimit, (_req, res) => {
    if (!existsSync(scopeIntentDir)) { res.json([]); return; }
    const intents = readdirSync(scopeIntentDir)
      .filter((f) => f.endsWith('.json'))
      .map((f) => {
        try {
          return { file: f, ...JSON.parse(readFileSync(join(scopeIntentDir, f), 'utf8')) };
        } catch { return null; }
      })
      .filter(Boolean);
    res.json(intents);
  });

  app.delete('/api/twin/scope-intents/:file', localApiRateLimit, (req, res) => {
    const rawFile = typeof req.params.file === 'string' ? req.params.file : '';
    const resolvedRoot = resolvePath(scopeIntentDir);
    const rootPrefix = resolvedRoot.endsWith(sep) ? resolvedRoot : `${resolvedRoot}${sep}`;
    const filePath = /^[a-zA-Z0-9._-]+\.json$/.test(rawFile)
      ? resolvePath(resolvedRoot, rawFile)
      : null;
    if (!filePath || !filePath.startsWith(rootPrefix)) { res.status(400).json({ error: 'INVALID_FILE' }); return; }
    if (!existsSync(filePath)) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    unlinkSync(filePath);
    res.json({ ok: true });
  });

  app.get('/api/twin/status', async (_req, res) => {
    const [relay, updateChannel, consoleHomeTab, consoleTheme] = await Promise.all([
      opts.describeRelay().catch(() => ({ connected: false, details: 'describeRelay threw' })),
      readAutoUpdateChannel(opts.configPaths).catch(() => 'stable' as const),
      readConsoleHomeTab(opts.configPaths).catch(() => null),
      readConsoleTheme(opts.configPaths).catch(() => null),
    ]);
    res.json({
      owner: { upn: opts.ownerUpn, aadId: opts.ownerAadId },
      botAppId: opts.botAppId ?? null,
      relayPublicBaseUrl: opts.relayPublicBaseUrl ?? null,
      relay,
      updateChannel,
      consoleHomeTab,
      consoleTheme,
      conversationCount: opts.conversations.list().length,
      mainAgentCount: listMainAgents().length,
      scheduleCount: opts.schedules.list().length,
      ...(opts.describeTeamsApp ? { teamsApp: opts.describeTeamsApp() } : {}),
    });
  });

  app.put('/api/twin/console-home/config', async (req, res) => {
    res.set('Cache-Control', 'no-store');
    if (!requireOwnerConsoleRequest(req, res)) return;
    const site = req.get('sec-fetch-site');
    if (site && site !== 'same-origin' && site !== 'none') {
      res.status(403).json({ error: 'OWNER_CONSOLE_ONLY' });
      return;
    }
    const parsed = z.object({ route: ConsoleHomeRouteSchema.nullable() }).strict().safeParse(req.body);
    if (!parsed.success) {
      res.status(400).json({ error: 'INVALID_CONSOLE_HOME_CONFIG', issues: parsed.error.issues });
      return;
    }
    try {
      const route = await patchLocalOverridesConsoleHomeTab(opts.configPaths, parsed.data.route);
      res.json({ route });
    } catch (error) {
      webRouteLog.error('console home tab settings failed', { error: String(error) });
      res.status(500).json({ error: 'CONSOLE_HOME_SETTINGS_FAILED', message: (error as Error).message });
    }
  });

  app.put('/api/twin/console-theme/config', localApiRateLimit, async (req, res) => {
    res.set('Cache-Control', 'no-store');
    if (!requireOwnerConsoleRequest(req, res)) return;
    const site = req.get('sec-fetch-site');
    if (site && site !== 'same-origin' && site !== 'none') {
      res.status(403).json({ error: 'OWNER_CONSOLE_ONLY' });
      return;
    }
    const parsed = z.object({ theme: ConsoleThemeSchema.nullable() }).strict().safeParse(req.body);
    if (!parsed.success) {
      res.status(400).json({ error: 'INVALID_CONSOLE_THEME_CONFIG', issues: parsed.error.issues });
      return;
    }
    try {
      const theme = await patchLocalOverridesConsoleTheme(opts.configPaths, parsed.data.theme);
      res.json({ theme });
    } catch (error) {
      webRouteLog.error('console theme settings failed', { error: String(error) });
      res.status(500).json({ error: 'CONSOLE_THEME_SETTINGS_FAILED', message: (error as Error).message });
    }
  });

  // ---- trigger ----------------------------------------------------------

  const requireOwnerConsoleRequest = (req: express.Request, res: express.Response): boolean => {
    if (isOwnerConsoleAddress(req.socket.remoteAddress)) return true;
    res.status(403).json({
      error: 'OWNER_CONSOLE_ONLY',
      message: 'Global user management is available only through the owner console.',
    });
    return false;
  };

  const requireOwnerConsoleMutation = (req: express.Request, res: express.Response): boolean => {
    res.set('Cache-Control', 'no-store');
    if (!requireOwnerConsoleRequest(req, res)) return false;
    const site = req.get('sec-fetch-site');
    if (site && site !== 'same-origin' && site !== 'none') {
      res.status(403).json({ error: 'OWNER_CONSOLE_ONLY', message: 'Use the owner console for this action.' });
      return false;
    }
    return true;
  };
  const requireCommandConsole = (req: express.Request, res: express.Response): boolean => {
    if (!requireOwnerConsoleMutation(req, res)) return false;
    if (!opts.commands) {
      res.status(503).json({ error: 'COMMANDS_UNAVAILABLE' });
      return false;
    }
    return true;
  };
  const commandError = (res: express.Response, error: unknown): void => {
    if (error instanceof CommandRequestError) {
      res.status(error.status).json({ error: 'COMMAND_REJECTED', message: error.message });
    } else if (error instanceof z.ZodError) {
      res.status(400).json({ error: 'INVALID_COMMAND_REQUEST', message: 'Invalid command request or history filter.' });
    } else {
      getLogger('console-commands').error('command request failed', { error: error instanceof Error ? error.stack : String(error) });
      res.status(500).json({ error: 'COMMAND_FAILED', message: 'Command outcome unavailable. Check history before retrying.' });
    }
  };
  app.post('/api/twin/conversations/:id/commands', (req, res) => {
    if (!requireCommandConsole(req, res)) return;
    // JSON cannot be submitted by a cross-origin form; fetch requires a CORS preflight.
    if (!req.is('application/json')) { res.status(415).json({ error: 'JSON_REQUIRED' }); return; }
    try {
      const record = opts.commands!.submitConsole(req.params.id, req.body);
      res.status(record.status === 'running' ? 202 : 200).json(record);
    } catch (error) { commandError(res, error); }
  });
  app.post('/api/twin/conversations/:id/commands/:commandId/share', async (req, res) => {
    if (!requireCommandConsole(req, res)) return;
    if (!req.is('application/json')) { res.status(415).json({ error: 'JSON_REQUIRED' }); return; }
    try {
      opts.commands!.assertConversation(req.params.id);
      const record = opts.commands!.getRecord(req.params.commandId);
      if (!record || record.conversationId !== req.params.id) {
        res.status(404).json({ error: 'NOT_FOUND', message: 'Command record not found for this conversation.' });
        return;
      }
      const mode = req.body && typeof req.body === 'object' && (req.body.mode === 'answer' || req.body.mode === 'qa')
        ? req.body.mode as 'answer' | 'qa'
        : undefined;
      const result = await opts.commands!.shareOnce(record.id, fresh =>
        opts.orchestrator.shareCommandResultToConversation(req.params.id, fresh, mode),
      );
      if (!result.ok) {
        res.status(result.code === 'INVALID_SCOPE' || result.code === 'NOT_SHAREABLE' ? 400 : 502).json({
          error: result.code, message: result.message,
        });
        return;
      }
      res.json({
        ok: true,
        alreadyShared: !!result.alreadyShared,
        messageId: result.messageId ?? null,
        record: result.record ?? record,
      });
    } catch (error) { commandError(res, error); }
  });
  app.get('/api/twin/conversations/:id/commands', (req, res) => {
    if (!requireCommandConsole(req, res)) return;
    try { res.json(opts.commands!.history(req.params.id, req.query)); }
    catch (error) { commandError(res, error); }
  });
  app.get('/api/twin/stream/commands', (req, res) => {
    if (!requireCommandConsole(req, res)) return;
    if (typeof req.query.conv !== 'string' || !req.query.conv) {
      res.status(400).json({ error: 'CONVERSATION_REQUIRED' }); return;
    }
    try {
      opts.commands!.assertConversation(req.query.conv);
      const teardown = opts.sseBroker.subscribe(res, 'commands', req.query.conv);
      req.on('close', teardown);
    } catch (error) { commandError(res, error); }
  });

  // The service binds to 127.0.0.1. Keep an explicit loopback guard on the
  // global identity directory as defense in depth.
  app.get('/api/twin/users', (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    try {
      const quotaNow = Date.now();
      const period = creditLimitPeriod(quotaNow);
      const users = opts.users.list().map(user => ({
        ...user,
        creditUsage: opts.users.telemetry.get(user.userId, period),
        creditLimit: opts.users.creditLimits.get(user.userId, quotaNow),
      }));
      res.json({
        users, accessMode: opts.users.getAccessMode(), ownerUserId: opts.ownerAadId,
        externalCreditLimit: opts.users.creditLimits.getExternal(opts.ownerAadId, quotaNow),
      });
    } catch (err) {
      webRouteLog.error('users list failed', { error: (err as Error).stack });
      res.status(500).json({
        error: 'USERS_LIST_FAILED',
        message: (err as Error).message,
      });
    }
  });

  const creditLimitBody = z.object({
    limitCredits: z.string().max(32).regex(/^(0|[1-9]\d*)(\.\d{1,9})?$/).nullable(),
  }).strict();
  for (const route of ['/api/twin/users/:userId/credit-limit', '/api/twin/external-credit-limit']) {
    app.put(route, (req, res) => {
      if (!requireOwnerConsoleRequest(req, res)) return;
      const site = req.get('sec-fetch-site');
      if (site && site !== 'same-origin' && site !== 'none') {
        res.status(403).json({ error: 'OWNER_CONSOLE_ONLY', message: 'Edit credit limits in the owner console.' });
        return;
      }
      if (!req.is('application/json')) { res.status(415).json({ error: 'JSON_REQUIRED' }); return; }
      const body = creditLimitBody.safeParse(req.body);
      if (!body.success) { res.status(400).json({ error: 'INVALID_CREDIT_LIMIT', issues: body.error.issues }); return; }
      const userId = typeof req.params.userId === 'string' ? req.params.userId.toLowerCase() : undefined;
      if (userId && (!AAD_OBJECT_ID_PATTERN.test(userId) && !BOT_USER_ID_PATTERN.test(userId)
        || userId === opts.ownerAadId.toLowerCase())) {
        res.status(400).json({ error: 'INVALID_CREDIT_IDENTITY' }); return;
      }
      if (userId && !opts.users.getByStableId(userId)) { res.status(404).json({ error: 'USER_NOT_FOUND' }); return; }
      try { creditsToNanoAiu(body.data.limitCredits); } catch (error) {
        webRouteLog.warn('invalid credit limit', { userId, error: String(error) });
        res.status(400).json({ error: 'INVALID_CREDIT_LIMIT', message: String(error) }); return;
      }
      try {
        const result = userId
          ? opts.users.creditLimits.set(userId, body.data.limitCredits)
          : opts.users.creditLimits.setExternal(opts.ownerAadId, body.data.limitCredits);
        webRouteLog.info('credit limit updated', { userId: userId ?? 'external', limitNano: result.limitNano });
        res.json(result);
      } catch (error) {
        webRouteLog.error('credit limit write failed', { userId, error: String(error) });
        res.status(500).json({ error: 'CREDIT_LIMIT_WRITE_FAILED', message: String(error) });
      }
    });
  }

  app.put('/api/twin/users/:userId/role', (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    const site = req.get('sec-fetch-site');
    if (site && site !== 'same-origin' && site !== 'none') {
      res.status(403).json({ error: 'OWNER_CONSOLE_ONLY', message: 'Edit roles in the owner console.' });
      return;
    }
    if (!req.is('application/json')) { res.status(415).json({ error: 'JSON_REQUIRED' }); return; }
    const id = req.params.userId.toLowerCase();
    if (!AAD_OBJECT_ID_PATTERN.test(id) && !BOT_USER_ID_PATTERN.test(id)) {
      res.status(400).json({ error: 'INVALID_USER_ID', message: 'Roles require a stable person or bot identity.' });
      return;
    }
    if (id === opts.ownerAadId.toLowerCase()) {
      res.status(400).json({ error: 'OWNER_EXEMPT', message: 'The human owner does not need an assigned role.' });
      return;
    }
    const parsed = z.object({ role: UserRoleSchema.nullable() }).strict().safeParse(req.body);
    if (!parsed.success) {
      res.status(400).json({ error: 'INVALID_BODY', issues: parsed.error.issues });
      return;
    }
    try {
      if (!opts.users.getByStableId(id)) { res.status(404).json({ error: 'IDENTITY_NOT_FOUND' }); return; }
      const user = opts.users.setRole(id, parsed.data.role);
      webRouteLog.info('identity role updated', { userId: id, assigned: parsed.data.role !== null });
      res.json({ user });
    } catch (error) {
      webRouteLog.error('identity role update failed', { userId: id, error: (error as Error).stack });
      res.status(500).json({ error: 'USER_ROLE_UPDATE_FAILED', message: (error as Error).message });
    }
  });

  const creditQuerySchema = z.object({
    from: z.coerce.number().int().nonnegative().optional(),
    to: z.coerce.number().int().nonnegative().optional(),
    conversationId: z.string().trim().min(1).max(512).optional(),
  }).strict().refine(value => value.from === undefined || value.to === undefined || value.from < value.to,
    'from must precede the exclusive to boundary');
  const readCreditQuery = (req: express.Request, res: express.Response) => {
    const parsed = creditQuerySchema.safeParse(req.query);
    if (!parsed.success) {
      res.status(400).json({ error: 'INVALID_CREDIT_QUERY', message: parsed.error.message });
      return null;
    }
    return parsed.data;
  };

  app.get<{ userId: string }>('/api/twin/user-credit-usage/:userId', (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    if (!AAD_OBJECT_ID_PATTERN.test(req.params.userId) && !BOT_USER_ID_PATTERN.test(req.params.userId)) {
      res.status(400).json({ error: 'INVALID_USER_ID', message: 'Usage requires a stable person or bot identity.' });
      return;
    }
    const query = readCreditQuery(req, res);
    if (!query) return;
    try {
      res.json({
        ...opts.users.telemetry.get(req.params.userId, query),
        entries: opts.users.telemetry.list(req.params.userId, query).map(entry => {
          const conversation = opts.conversations.getEffective(entry.conversationId);
          return {
            ...entry,
            conversationName: conversation?.portalDisplayName ?? conversation?.threadTitle
              ?? conversation?.channelMetadata?.channelName ?? conversation?.displayName ?? null,
          };
        }),
      });
    } catch (err) {
      webRouteLog.error('user credit usage read failed', { userId: req.params.userId, error: (err as Error).stack });
      res.status(500).json({ error: 'CREDIT_USAGE_READ_FAILED', message: (err as Error).message });
    }
  });

  app.get('/api/twin/user-access/config', (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    try {
      res.json({ mode: opts.users.getAccessMode() });
    } catch (error) {
      webRouteLog.error('user access settings read failed', { error: (error as Error).stack });
      res.status(500).json({ error: 'USER_ACCESS_READ_FAILED', message: (error as Error).message });
    }
  });
  app.put('/api/twin/user-access/config', (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    const parsed = UserAccessModeBody.safeParse(req.body);
    if (!parsed.success) {
      res.status(400).json({ error: 'INVALID_BODY', issues: parsed.error.issues });
      return;
    }
    try {
      opts.users.setAccessMode(parsed.data.mode);
      webRouteLog.info('user access mode updated', { mode: parsed.data.mode });
      res.json({ mode: opts.users.getAccessMode() });
    } catch (error) {
      webRouteLog.error('user access settings update failed', { error: (error as Error).stack });
      res.status(500).json({ error: 'USER_ACCESS_UPDATE_FAILED', message: (error as Error).message });
    }
  });
  app.put('/api/twin/users/:userId/allowlist', (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    if (!AAD_OBJECT_ID_PATTERN.test(req.params.userId) && !BOT_USER_ID_PATTERN.test(req.params.userId)) {
      res.status(400).json({ error: 'INVALID_USER_ID', message: 'userId must be an AAD object ID or bot:<bot app ID>.' });
      return;
    }
    const parsed = UserAllowBody.safeParse(req.body);
    if (!parsed.success) {
      res.status(400).json({ error: 'INVALID_BODY', issues: parsed.error.issues });
      return;
    }
    try {
      const user = opts.users.setAllowed({ userId: req.params.userId, ...parsed.data });
      webRouteLog.info('user admission updated', {
        userId: user.userId, allowed: parsed.data.allowed, applyOwnedBots: parsed.data.applyOwnedBots ?? false,
      });
      res.json({ user });
    } catch (error) {
      webRouteLog.error('user admission update failed', { userId: req.params.userId, error: (error as Error).stack });
      res.status(500).json({ error: 'USER_ALLOW_UPDATE_FAILED', message: (error as Error).message });
    }
  });

  // Reading the view is cache-only. The separate POST is the manual refresh trigger.
  app.get('/api/twin/conversations/:id/members', (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    const conv = opts.conversations.get(req.params.id);
    if (!conv) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    if (!opts.members || !opts.roster) { res.status(503).json({ error: 'UNAVAILABLE' }); return; }
    const cacheId = memberConversationId(conv.id);
    const cacheConv = cacheId === conv.id ? conv : opts.conversations.get(cacheId);
    const scoped = opts.members.listForConversation(conv.id);
    const source = scoped.length ? 'conversation' : 'global';
    const global = opts.users.list();
    const policies = new Map(global.map((user) => [user.userId.toLowerCase(), user]));
    const members = source === 'conversation'
      ? scoped.map((member) => {
          const botId = member.mri.toLowerCase().startsWith('28:')
            && AAD_OBJECT_ID_PATTERN.test(member.mri.slice(3)) ? member.mri.slice(3).toLowerCase() : null;
          const identityId = botId ? botUserId(botId) : member.aadOid?.toLowerCase();
          const policy = identityId ? policies.get(identityId) : undefined;
          return {
            displayName: member.displayName, mri: member.mri, aadOid: botId ? null : member.aadOid,
            kind: botId ? 'bot' : 'user', botId,
            ownerUserId: policy?.ownerUserId ?? null, ownerDisplayName: policy?.ownerDisplayName ?? null,
            riskSubjectId: policy?.riskSubjectId ?? identityId ?? null,
            riskCount: policy?.riskCount ?? null,
            allowedAt: policy?.allowedAt ?? null,
            accessRequestedAt: policy?.accessRequestedAt ?? null,
            accessState: policy?.accessState,
            blocked: policy ? policy.accessState === 'blocked' : identityId ? opts.users.getAccessMode() === 'allowlist' : null,
          };
        })
      : global.map((user) => ({
          displayName: user.displayName, mri: user.botId ? `28:${user.botId}` : null,
          aadOid: user.botId ? null : user.userId, kind: user.kind, botId: user.botId,
          ownerUserId: user.ownerUserId, ownerDisplayName: user.ownerDisplayName,
          riskSubjectId: user.riskSubjectId, riskCount: user.riskCount,
          allowedAt: user.allowedAt, accessRequestedAt: user.accessRequestedAt,
          accessState: user.accessState,
          blocked: user.accessState === 'blocked',
        }));
    res.json({
      conversationId: conv.id, memberConversationId: cacheId, source, members,
      accessMode: opts.users.getAccessMode(), ownerUserId: opts.ownerAadId,
      fetchedAt: cacheConv?.membersFetchedAt ?? null, ...opts.roster.status(conv.id),
    });
  });

  app.post('/api/twin/conversations/:id/members/refresh', async (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    if (!opts.conversations.get(req.params.id)) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    if (!opts.roster) { res.status(503).json({ error: 'UNAVAILABLE' }); return; }
    const result = await opts.roster.refresh(req.params.id, 'manual');
    res.status(result.ok ? 200 : 502).json(result.ok ? result : {
      ...result, error: result.error?.code ?? 'REFRESH_FAILED', message: result.error?.message,
    });
  });

  app.get('/api/twin/send-as-users', (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    try {
      const allUsers = opts.users.list().filter((user) => user.kind === 'user');
      const owner = allUsers.find(
        (user) => user.userId.toLowerCase() === opts.ownerAadId.toLowerCase(),
      );
      res.json({
        users: [
          {
            userId: opts.ownerAadId,
            displayName: owner?.displayName || opts.ownerUpn,
            owner: true,
            blocked: false,
          },
          ...allUsers
            .filter((user) => user.userId.toLowerCase() !== opts.ownerAadId.toLowerCase())
            .map((user) => ({
              userId: user.userId,
              displayName: user.displayName,
              owner: false,
              blocked: user.accessState === 'blocked',
            })),
        ],
      });
    } catch (err) {
      res.status(500).json({
        error: 'SEND_AS_USERS_FAILED',
        message: (err as Error).message,
      });
    }
  });

  app.put('/api/twin/users/:userId/block', (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    if (!AAD_OBJECT_ID_PATTERN.test(req.params.userId) && !BOT_USER_ID_PATTERN.test(req.params.userId)) {
      res.status(400).json({
        error: 'INVALID_USER_ID',
        message: 'userId must be an AAD object ID or bot:<bot app ID>.',
      });
      return;
    }
    const parse = UserBlockBody.safeParse(req.body);
    if (!parse.success) {
      res.status(400).json({ error: 'INVALID_BODY', issues: parse.error.issues });
      return;
    }
    try {
      const user = opts.users.setBlocked({
        userId: req.params.userId,
        ...parse.data,
      });
      webRouteLog.info('user block updated', { userId: user.userId, ...parse.data });
      res.json({ user });
    } catch (err) {
      webRouteLog.error('user block update failed', { userId: req.params.userId, error: (err as Error).stack });
      res.status(400).json({ error: 'BLOCK_UPDATE_FAILED', message: (err as Error).message });
    }
  });

  app.post('/api/twin/users/:userId/risk-reset', (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    if (!AAD_OBJECT_ID_PATTERN.test(req.params.userId) && !BOT_USER_ID_PATTERN.test(req.params.userId)) {
      res.status(400).json({
        error: 'INVALID_USER_ID',
        message: 'userId must be an AAD object ID or bot:<bot app ID>.',
      });
      return;
    }
    try {
      res.json({ user: opts.users.resetRisk(req.params.userId) });
    } catch (err) {
      res.status(404).json({ error: 'USER_NOT_FOUND', message: (err as Error).message });
    }
  });

  app.get('/api/twin/risk-protection/status', (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    res.json(opts.orchestrator.getRiskProtectionConfig());
  });

  app.get('/api/twin/external-tools', (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    try { res.json(opts.orchestrator.getExternalToolConfig()); }
    catch (error) {
      webRouteLog.error('tool policy read failed', { error: String(error) });
      res.status(500).json({ error: 'TOOL_POLICY_READ_FAILED' });
    }
  });
  app.get('/api/twin/external-tools/catalog', async (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    try { res.json({ tools: await opts.orchestrator.getExternalToolCatalog() }); }
    catch (error) {
      webRouteLog.error('tool catalog read failed', { error: String(error) });
      res.status(503).json({ error: 'TOOL_CATALOG_UNAVAILABLE' });
    }
  });
  app.put('/api/twin/external-tools', async (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    const parsed = ExternalToolSettingsSchema.safeParse(req.body);
    if (!parsed.success) { res.status(400).json({ error: 'INVALID_BODY' }); return; }
    try {
      const result = await opts.orchestrator.setExternalToolMode(parsed.data.mode,
        parsed.data.mode === 'custom' ? parsed.data.tools : undefined, parsed.data.enabled);
      res.json({ ...opts.orchestrator.getExternalToolConfig(), ...result });
    } catch (error) {
      webRouteLog.error('tool policy save failed', { error: error instanceof Error ? error.stack : String(error) });
      res.status(500).json({ error: 'TOOL_POLICY_SAVE_FAILED' });
    }
  });

  const identityTools: RequestHandler<{ userId: string }> = (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    const id = req.params.userId.toLowerCase();
    if (!AAD_OBJECT_ID_PATTERN.test(id) && !BOT_USER_ID_PATTERN.test(id)) {
      res.status(400).json({ error: 'INVALID_USER_ID' }); return;
    }
    const parsed = req.method === 'PUT' ? ExternalToolPolicySchema.safeParse(req.body) : undefined;
    if (parsed && !parsed.success) { res.status(400).json({ error: 'INVALID_BODY' }); return; }
    try {
      const target = opts.users?.getByStableId(id);
      if (!target) { res.status(404).json({ error: 'IDENTITY_NOT_FOUND' }); return; }
      if ((target.kind === 'bot') !== BOT_USER_ID_PATTERN.test(id)) {
        res.status(400).json({ error: 'IDENTITY_KIND_MISMATCH' }); return;
      }
      const exempt = id === opts.ownerAadId?.toLowerCase();
      if (exempt && req.method !== 'GET') { res.status(400).json({ error: 'OWNER_EXEMPT' }); return; }
      if (parsed?.success) opts.orchestrator.setIdentityToolConfig(id, parsed.data);
      else if (req.method === 'DELETE') opts.orchestrator.setIdentityToolConfig(id, null);
      res.json(exempt ? { override: null, effective: { mode: 'all' }, exempt: true }
        : opts.orchestrator.getIdentityToolConfig(id));
    } catch (error) {
      webRouteLog.error('identity tool policy failed', { userId: id, error: String(error) });
      res.status(500).json({ error: 'IDENTITY_TOOL_POLICY_FAILED' });
    }
  };
  app.route('/api/twin/users/:userId/external-tools').get(identityTools).put(identityTools).delete(identityTools);

  app.put('/api/twin/risk-protection/config', async (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    const parse = RiskProtectionConfigBody.safeParse(req.body);
    if (!parse.success) {
      res.status(400).json({ error: 'INVALID_BODY', issues: parse.error.issues });
      return;
    }
    try {
      const config = await patchLocalOverridesRiskProtection(opts.configPaths, parse.data);
      const { restartedWorkers } = await opts.orchestrator.setRiskProtectionConfig(config);
      res.json({ ...config, restartedWorkers });
    } catch (err) {
      webRouteLog.error('risk protection update failed', { error: (err as Error).stack });
      res.status(500).json({
        error: 'RISK_PROTECTION_UPDATE_FAILED',
        message: (err as Error).message,
      });
    }
  });

  app.post('/api/twin/trigger', async (req, res) => {
    const parse = TriggerBody.safeParse(req.body);
    if (!parse.success) {
      res.status(400).json({ error: 'INVALID_BODY', issues: parse.error.issues });
      return;
    }
    const body = parse.data;
    if (isPersonalChatScopeId(body.conversationId)) {
      res.status(400).json({ error: 'NO_DELIVERY_TARGET', message: 'Select a personal session, not Chat settings.' });
      return;
    }
    let actorName = body.actorName ?? opts.ownerUpn;
    let actorAadId = body.actorAadId ?? opts.ownerAadId;
    if (body.provenanceSource === 'web-ui') {
      if (body.actorName !== undefined || body.actorAadId !== undefined) {
        res.status(400).json({
          error: 'INVALID_WEB_UI_ACTOR',
          message: 'Web UI identity must be selected by sendAsUserId.',
        });
        return;
      }
      const requestedUserId = body.sendAsUserId ?? opts.ownerAadId;
      if (requestedUserId.toLowerCase() === opts.ownerAadId.toLowerCase()) {
        actorName = opts.ownerUpn;
        actorAadId = opts.ownerAadId;
      } else {
        const selectedUser = opts.users.getByStableId(requestedUserId);
        if (!selectedUser) {
          res.status(400).json({
            error: 'UNKNOWN_SEND_AS_USER',
            message: 'Selected Send as user does not exist in the global user directory.',
          });
          return;
        }
        actorName = selectedUser.displayName ?? selectedUser.userId;
        actorAadId = selectedUser.userId;
      }
    } else if (body.sendAsUserId !== undefined) {
      res.status(400).json({
        error: 'INVALID_SEND_AS_SOURCE',
        message: 'sendAsUserId is available only for web-ui turns.',
      });
      return;
    }
    const conv = opts.conversations.get(body.conversationId);
    if (!conv) {
      res.status(404).json({
        error: 'UNKNOWN_CONVERSATION',
        message: `conversationId ${body.conversationId} not in registry — Twin must have seen a real Teams activity for it first.`,
      });
      return;
    }
    if (
      body.occurrenceId
      && !opts.schedules.listOccurrences(body.conversationId)
        .some((occurrence) => occurrence.id === body.occurrenceId)
    ) {
      res.status(404).json({
        error: 'UNKNOWN_OCCURRENCE',
        message: `occurrenceId ${body.occurrenceId} does not belong to conversation ${body.conversationId}.`,
      });
      return;
    }
    const provenanceSource = body.provenanceSource === 'subagent' ? 'twin-subagent' : body.provenanceSource;
    log(`[web] trigger conv=${shortId(body.conversationId)} source=${provenanceSource} text="${truncate(body.text, 60)}"`);
    try {
      await opts.orchestrator.handle({
        conversationId: body.conversationId,
        serviceUrl: conv.serviceUrl,
        tenantId: conv.tenantId ?? undefined,
        text: body.text,
        actorName,
        actorAadId,
        provenanceSource,
        eventSource:
          provenanceSource === 'schedule'
            ? 'schedule'
            : provenanceSource === 'twin-subagent'
              ? 'twin-subagent'
              : 'user',
        scenario: body.scenario,
        occurrenceId: body.occurrenceId,
        activityId: body.activityId,
        kind: conv.kind,
      });
    } catch (err) {
      res.status(500).json({ error: 'HANDLE_FAILED', message: (err as Error).message });
      return;
    }
    res.json({
      ok: true,
      conversationId: body.conversationId,
      source: provenanceSource,
      eventCount: opts.events.countByConversation(body.conversationId),
    });
  });

  app.post('/api/twin/operator-messages', async (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    const origin = req.get('origin');
    const relayOrigin = opts.relayPublicBaseUrl
      ? (() => { try { return new URL(opts.relayPublicBaseUrl).origin; } catch { return null; } })()
      : null;
    const allowedOrigins = [
      `http://${req.get('host')}`,
      ...(relayOrigin ? [relayOrigin] : []),
    ];
    if (!['localhost', '127.0.0.1', '[::1]'].includes(req.hostname)
      || (origin && !allowedOrigins.includes(origin))
      || (req.get('sec-fetch-site') && !['same-origin', 'none'].includes(req.get('sec-fetch-site')!))) {
      res.status(403).json({ error: 'OWNER_CONSOLE_ONLY' });
      return;
    }
    const parsed = OperatorMessageBody.safeParse(req.body);
    if (!parsed.success) { res.status(400).json({ error: 'INVALID_BODY', issues: parsed.error.issues }); return; }
    try {
      const result = await opts.orchestrator.sendOperatorMessage(parsed.data);
      res.status(result.error ? 409 : 200).json(result);
    } catch (error) {
      getLogger('channel-outbox').error('channel task failed', { error: error instanceof Error ? error.stack : String(error) });
      res.status(500).json({ error: { code: 'SEND_FAILED', message: 'Inspect the source thread before retrying this request.' } });
    }
  });

  // Diagnostic delivery probe — disabled by default in production builds.
  // Requires explicit TWIN_ENABLE_DELIVERY_PROBE=1, owner console access, and
  // restricts any local imagePath strictly inside os.tmpdir() after symlink resolution.
  if (process.env.TWIN_ENABLE_DELIVERY_PROBE === '1') {
    const allowedShapes = new Set(['text', 'image', 'both', 'card', 'complex', 'split']);
    const resolveProbeImagePath = (rawImagePath: unknown, opts?: { requireAbsolute?: boolean }): string | null => {
      if (typeof rawImagePath !== 'string') return null;
      const trimmed = rawImagePath.trim();
      if (!trimmed || trimmed.includes('\0')) return null;
      // Reject Windows UNC shares and device paths before touching the filesystem.
      if (trimmed.startsWith('\\\\') || trimmed.startsWith('//')) return null;
      if (opts?.requireAbsolute && !isAbsolute(trimmed)) return null;
      let canonicalTmp: string;
      try { canonicalTmp = realpathSync(tmpdir()); }
      catch { canonicalTmp = resolvePath(tmpdir()); }
      const rawTmp = resolvePath(tmpdir());
      const candidate = isAbsolute(trimmed)
        ? resolveLocalPath(trimmed)
        : resolveSafeChild(canonicalTmp, trimmed);
      if (!candidate) return null;
      // Require lexical containment inside tmpdir() (raw or canonical) before calling realpathSync.
      const inRoot = (root: string, target: string): boolean => {
        const rel = relative(root, target);
        return Boolean(rel) && rel !== '..' && !rel.startsWith(`..${sep}`) && !isAbsolute(rel);
      };
      if (!inRoot(canonicalTmp, candidate) && !inRoot(rawTmp, candidate)) return null;
      let canonicalTarget: string;
      try { canonicalTarget = realpathSync(candidate); }
      catch { return null; }
      if (!inRoot(canonicalTmp, canonicalTarget)) return null;
      try {
        if (!statSync(canonicalTarget).isFile()) return null;
      } catch {
        return null;
      }
      return canonicalTarget;
    };

    app.post('/api/twin/_probe/send', async (req, res) => {
      if (!requireOwnerConsoleRequest(req, res)) return;
      const { conversationId, shape, imagePath, imageUrl, content } = req.body ?? {};
      if (typeof conversationId !== 'string' || !conversationId || typeof shape !== 'string' || !allowedShapes.has(shape)) {
        res.status(400).json({ error: 'BODY_REQUIRED', message: 'valid conversationId and shape are required' });
        return;
      }
      if (content !== undefined && typeof content !== 'string') {
        res.status(400).json({ error: 'INVALID_PROBE_CONTENT', message: 'content must be a string' });
        return;
      }
      if (imageUrl !== undefined && (typeof imageUrl !== 'string' || !/^https?:\/\//i.test(imageUrl))) {
        res.status(400).json({ error: 'INVALID_PROBE_IMAGE_URL', message: 'imageUrl must be an http(s) URL' });
        return;
      }
      let safeImagePath: string | undefined;
      if (imagePath !== undefined) {
        const resolved = resolveProbeImagePath(imagePath);
        if (!resolved) {
          res.status(400).json({
            error: 'INVALID_PROBE_IMAGE_PATH',
            message: 'imagePath must resolve to an existing file inside the system temporary directory',
          });
          return;
        }
        safeImagePath = resolved;
      }
      if (content && (shape === 'split' || shape === 'complex')) {
        for (const part of splitMarkdownParts(content)) {
          if (part.kind === 'image' && part.image.path !== undefined && !resolveProbeImagePath(part.image.path, { requireAbsolute: true })) {
            res.status(400).json({
              error: 'INVALID_PROBE_IMAGE_PATH',
              message: 'embedded local image paths in content must be absolute paths to existing files inside the system temporary directory',
            });
            return;
          }
        }
      }
      try {
        const result = await opts.orchestrator.probeDelivery({
          conversationId,
          shape: shape as 'text' | 'image' | 'both' | 'card' | 'complex' | 'split',
          imagePath: safeImagePath,
          imageUrl,
          content,
        });
        res.json({ ok: true, shape, result });
      } catch (err) {
        res.status(500).json({ error: 'PROBE_FAILED', message: (err as Error).message });
      }
    });
  }

  // List the bot's own Teams messages for a conversation (most recent first),
  // with messageId + text + timestamps. Backs the conv-detail "Sent Teams
  // messages" panel and its per-message Delete button.
  app.get('/api/twin/conversations/:id/bot-messages', (req, res) => {
    const conv = opts.conversations.get(req.params.id);
    if (!conv) {
      res.status(404).json({ error: 'UNKNOWN_CONVERSATION' });
      return;
    }
    const limit = Math.min(Math.max(parseInt(String(req.query.limit ?? '50'), 10) || 50, 1), 200);
    const rows = opts.botMessages.recentForConversation(conv.id, limit).map((r) => ({
      messageId: r.messageId,
      replyEventId: r.replyEventId,
      text: r.text,
      sentAt: r.sentAt,
      editedAt: r.editedAt,
      editCount: r.editCount,
      reactions: r.reactions,
      ref: r.ref,
    }));
    res.json(rows);
  });

  // Delete a bot message from Teams (Teams only — removes the bot's own
  // message via the connector DELETE activity API). Resolves the conversation
  // from the stored bot_messages row; pass conversationId explicitly to delete
  // a message that isn't tracked locally. Local-only (127.0.0.1 bind).
  //
  // VERIFICATION DISCIPLINE: only exercise this against the owner's 1:1 chat
  // or a dedicated test group chat — never a shared/production group thread.
  app.post('/api/twin/messages/:messageId/delete', async (req, res) => {
    const messageId = req.params.messageId;
    if (!messageId) {
      res.status(400).json({ error: 'BAD_REQUEST', message: 'missing messageId' });
      return;
    }
    const conversationId =
      typeof req.body?.conversationId === 'string' ? req.body.conversationId : undefined;
    log(`[web] delete-message messageId=${shortId(messageId)} conv=${conversationId ? shortId(conversationId) : '(from-row)'}`);
    let result: Awaited<ReturnType<typeof opts.orchestrator.deleteTeamsMessage>>;
    try {
      result = await opts.orchestrator.deleteTeamsMessage(messageId, { conversationId });
    } catch (err) {
      res.status(500).json({ error: 'DELETE_FAILED', message: (err as Error).message });
      return;
    }
    if (!result.ok) {
      const status = result.error?.code === 'NOT_FOUND' ? 404 : 502;
      res.status(status).json({ error: result.error?.code ?? 'DELETE_FAILED', message: result.error?.message, conversationId: result.conversationId });
      return;
    }
    res.json({ ok: true, messageId: result.messageId, conversationId: result.conversationId });
  });

  // Debug — send a raw Bot Framework activity (Adaptive Card, etc.) to a known
  // conversation. Local-only (127.0.0.1 bind), used for demos / admin work.
  app.post('/api/twin/debug/send-raw', async (req, res) => {
    const parse = DebugSendRawBody.safeParse(req.body);
    if (!parse.success) {
      res.status(400).json({ error: 'INVALID_BODY', issues: parse.error.issues });
      return;
    }
    try {
      const result = await opts.orchestrator.debugSendRawActivity(parse.data);
      if (result.error) {
        res.status(502).json(result);
        return;
      }
      res.json(result);
    } catch (err) {
      res.status(500).json({ error: 'SEND_FAILED', message: (err as Error).message });
    }
  });

  // ---- agents (FS-backed) ----------------------------------------------

  app.get('/api/twin/agents/main', (_req, res) => {
    try {
      const rows = listMainAgents();
      res.json(rows.map((r) => ({
        slug: r.slug,
        filePath: r.filePath,
        displayName: r.frontmatter.displayName,
        model: r.frontmatter.model,
        workspaceDir: r.frontmatter.workspaceDir,
        allowedSubAgents: r.frontmatter.allowedSubAgents,
      })));
    } catch (err) {
      res.status(500).json({ error: 'LIST_FAILED', message: (err as Error).message });
    }
  });

  app.get('/api/twin/agents/main/:slug', (req, res) => {
    if (!isSafeSlug(req.params.slug)) { res.status(400).json({ error: 'INVALID_SLUG' }); return; }
    try {
      const def = loadMainAgent(req.params.slug);
      res.json({ slug: def.slug, filePath: def.filePath, raw: def.raw });
    } catch (err) {
      res.status(404).json({ error: 'NOT_FOUND', message: (err as Error).message });
    }
  });

  app.put('/api/twin/agents/main/:slug', (req, res) => {
    if (!isSafeSlug(req.params.slug)) { res.status(400).json({ error: 'INVALID_SLUG' }); return; }
    const parse = PromptPutBody.safeParse(req.body);
    if (!parse.success) { res.status(400).json({ error: 'INVALID_BODY', issues: parse.error.issues }); return; }
    try {
      const def = writeMainAgent(req.params.slug, parse.data.raw);
      res.json({ slug: def.slug, filePath: def.filePath, raw: def.raw });
    } catch (err) {
      res.status(400).json({ error: 'INVALID_FRONTMATTER', message: (err as Error).message });
    }
  });

  // Runtime override layer for the main agent. The .md frontmatter is the
  // DEFAULT; these endpoints read/write the per-slug sparse override set
  // (MainAgentOverridesRepo) the settings-page "Session config" form edits.
  // Only keys in OVERRIDABLE_MAIN_KEYS are honored. `defaults` are post-schema,
  // post-expand (e.g. workspaceDir "~" is shown expanded); `overrides` are the
  // raw stored values; `effective` is the merged result the worker would use.
  app.get('/api/twin/agents/main/:slug/overrides', (req, res) => {
    if (!isSafeSlug(req.params.slug)) { res.status(400).json({ error: 'INVALID_SLUG' }); return; }
    try {
      const def = loadMainAgent(req.params.slug);
      const overrides = opts.mainOverrides.getAll(req.params.slug);
      const defaults = applyMainOverrides(def, opts.mainOverrides.withClientDefaults(def.slug));
      const effective = applyMainOverrides(def, opts.mainOverrides.withClientDefaults(def.slug, overrides)).frontmatter;
      res.json({
        slug: def.slug,
        overridableKeys: OVERRIDABLE_MAIN_KEYS,
        defaults: defaults.frontmatter,
        overrides,
        effective,
      });
    } catch (err) {
      res.status(404).json({ error: 'NOT_FOUND', message: (err as Error).message });
    }
  });

  app.put('/api/twin/agents/main/:slug/overrides', async (req, res) => {
    if (!isSafeSlug(req.params.slug)) { res.status(400).json({ error: 'INVALID_SLUG' }); return; }
    const body = req.body as { overrides?: unknown };
    if (!body || typeof body.overrides !== 'object' || body.overrides === null || Array.isArray(body.overrides)) {
      res.status(400).json({ error: 'INVALID_BODY', message: 'expected { overrides: object }' });
      return;
    }
    try {
      // Keep only override-allowed keys (drops identity/unknown keys so they
      // can never be persisted), then validate by merging onto the file
      // defaults — a bad type throws here instead of reaching the SDK.
      const picked = pickOverridableMainKeys(body.overrides as Record<string, unknown>);
      const def = loadMainAgent(req.params.slug);
      const defaults = applyMainOverrides(def, opts.mainOverrides.withClientDefaults(def.slug));
      const previousOverrides = opts.mainOverrides.getEffective(def.slug);
      const previous = applyMainOverrides(def, previousOverrides).frontmatter;
      const effective = applyMainOverrides(def, opts.mainOverrides.withClientDefaults(def.slug, picked)).frontmatter;
      const modelSettingsChanged = (['model', 'reasoningEffort', 'contextTier'] as const)
        .some(key => previous[key] !== effective[key] || previousOverrides[key] !== picked[key]);
      if (modelSettingsChanged) {
        let models: CopilotModelCatalogEntry[];
        try {
          models = await loadCopilotModels();
        } catch (err) {
          webRouteLog.error('Copilot model discovery failed before settings save', { err: (err as Error).message });
          res.status(503).json({
            error: 'COPILOT_MODELS_UNAVAILABLE',
            message: `Settings were not saved because model capabilities could not be checked: ${(err as Error).message}`,
          });
          return;
        }
        const model = models.find(entry => entry.id === effective.model);
        if (model) {
          const inference = effective.model === 'fusion' ? picked : effective;
          if (inference.reasoningEffort !== undefined
            && (effective.model === 'fusion' || !model.reasoningEfforts.includes(String(inference.reasoningEffort)))) {
            throw new Error(`Reasoning effort ${inference.reasoningEffort} is not supported by ${model.id}. `
              + `Supported: ${model.reasoningEfforts.join(', ') || 'model default only'}.`);
          }
          if (inference.contextTier !== undefined
            && (effective.model === 'fusion' || !model.contextTiers.some(tier => tier.id === inference.contextTier))) {
            throw new Error(`Context tier ${inference.contextTier} is not supported by ${model.id}. `
              + `Supported: ${effective.model === 'fusion' ? 'router managed' : model.contextTiers.map(tier => tier.id).join(', ')}.`);
          }
        }
      }
      opts.mainOverrides.replaceAll(req.params.slug, picked);
      if (req.params.slug === 'default') {
        const modelChanged = previous.model !== effective.model;
        const effortChanged = previous.reasoningEffort !== effective.reasoningEffort;
        const tierChanged = previous.contextTier !== effective.contextTier;
        if (modelChanged || effortChanged || tierChanged) {
          if (opts.conversations) {
            for (const row of opts.conversations.list()) {
              const eff = opts.conversations.getEffective(row.id);
              if (!eff || eff.model !== null) continue;
              const inheritsChanged =
                modelChanged
                || (effortChanged && eff.reasoningEffort === null && effective.model !== 'fusion')
                || (tierChanged && eff.contextTier === null && effective.model !== 'fusion');
              if (inheritsChanged) opts.sessions.markConfiguredModelChanged(row.id);
            }
          } else if (modelChanged) {
            opts.sessions.markConfiguredModelChanged();
          }
        }
      }
      res.json({
        slug: def.slug,
        overridableKeys: OVERRIDABLE_MAIN_KEYS,
        defaults: defaults.frontmatter,
        overrides: picked,
        effective,
      });
    } catch (err) {
      res.status(400).json({ error: 'INVALID_OVERRIDES', message: (err as Error).message });
    }
  });

  app.get('/api/twin/agents/parts', (_req, res) => {
    try {
      res.json(listParts().map((p) => ({
        name: p.name,
        title: p.title,
        description: p.description,
        filePath: p.filePath,
      })));
    } catch (err) {
      res.status(500).json({ error: 'LIST_FAILED', message: (err as Error).message });
    }
  });

  app.get('/api/twin/agents/parts/:name', (req, res) => {
    const name = req.params.name;
    if (!PART_REGISTRY[name]) { res.status(404).json({ error: 'UNKNOWN_PART' }); return; }
    try {
      const p = loadPart(name);
      res.json({ name: p.name, title: p.title, description: p.description, filePath: p.filePath, raw: p.raw });
    } catch (err) {
      res.status(500).json({ error: 'LOAD_FAILED', message: (err as Error).message });
    }
  });

  app.put('/api/twin/agents/parts/:name', (req, res) => {
    const name = req.params.name;
    if (!PART_REGISTRY[name]) { res.status(404).json({ error: 'UNKNOWN_PART' }); return; }
    const parse = PromptPutBody.safeParse(req.body);
    if (!parse.success) { res.status(400).json({ error: 'INVALID_BODY', issues: parse.error.issues }); return; }
    try {
      const p = writePart(name, parse.data.raw);
      res.json({ name: p.name, title: p.title, description: p.description, filePath: p.filePath, raw: p.raw });
    } catch (err) {
      res.status(400).json({ error: 'WRITE_FAILED', message: (err as Error).message });
    }
  });

  // ---- custom main-prompt overlay (per-bot, data-dir backed) ----------
  // Plain markdown, no frontmatter. Stored outside the versioned agents/ tree
  // (see ConfigPaths.customMainPromptPath) so it's a personal, per-bot layer.
  app.get('/api/twin/agents/custom-main-prompt', (_req, res) => {
    const filePath = opts.customMainPromptPath;
    if (!filePath) { res.status(404).json({ error: 'NOT_CONFIGURED' }); return; }
    res.json({ filePath, raw: loadCustomMainPrompt(filePath) });
  });

  app.put('/api/twin/agents/custom-main-prompt', (req, res) => {
    const filePath = opts.customMainPromptPath;
    if (!filePath) { res.status(404).json({ error: 'NOT_CONFIGURED' }); return; }
    const parse = PromptPutBody.safeParse(req.body);
    if (!parse.success) { res.status(400).json({ error: 'INVALID_BODY', issues: parse.error.issues }); return; }
    try {
      const raw = writeCustomMainPrompt(filePath, parse.data.raw);
      res.json({ filePath, raw });
    } catch (err) {
      res.status(400).json({ error: 'WRITE_FAILED', message: (err as Error).message });
    }
  });

  app.post('/api/twin/agents/main/:slug/preview', localApiRateLimit, (req, res) => {
    const slug = typeof req.params.slug === 'string' ? req.params.slug : '';
    if (!isSafeSlug(slug)) { res.status(400).json({ error: 'INVALID_SLUG' }); return; }
    try {
      const mainDef = loadMainAgent(slug);
      const twinCtxPart = loadPart('twin-ctx');
      const accessControlPart = loadPart('access-control');
      const riskDetectionPart = opts.orchestrator.getRiskProtectionConfig().enabled
        ? loadPart('risk-detection')
        : undefined;
      const responseFormatPart = loadPart('response-format');
      // Reflect the live message-editing setting in the preview (on → show the
      // edit instructions section; off → hide it, matching runtime).
      const responseFormatEditPart = opts.orchestrator.getMessageEditingEnabled() ? loadPart('response-format-edit') : undefined;
      const scheduleToolsPart = loadPart('schedule-tools');
      const conversationId = req.body?.conversationId;
      if (conversationId !== undefined && (typeof conversationId !== 'string' || !conversationId)) {
        res.status(400).json({ error: 'INVALID_CONVERSATION_ID' });
        return;
      }
      const scenario = req.body?.previewScenario;
      if (scenario !== undefined && !['channel', 'chat', 'sandbox'].includes(scenario)) {
        res.status(400).json({ error: 'INVALID_PREVIEW_SCENARIO' }); return;
      }
      const currentConversation = conversationId === undefined
        ? mockConversationContext(scenario ?? 'channel') : opts.orchestrator.getConversationContext(conversationId);
      if (conversationId !== undefined && !currentConversation) {
        res.status(404).json({ error: 'CONVERSATION_NOT_FOUND' });
        return;
      }
      const result = composeMainPrompt({
        currentConversation,
        consoleSettingsPart: loadPart('console-settings'),
        teamsCommandsPart: loadPart('teams-commands'),
        diagnosePart: currentConversation?.isTestChat ? undefined : loadPart('diagnose'),
        localHistoryPart: opts.orchestrator.getLocalHistoryEnabled() ? loadPart('local-history') : undefined,
        workiqPart: loadPart('workiq'),
        mainDef,
        subRegistry: [],
        botDisplayName: opts.getBotDisplayName?.() ?? opts.botDisplayName,
        ownerUpn: opts.ownerUpn,
        ownerAadId: opts.ownerAadId,
        twinCtxPart,
        peerNetworkPart: opts.orchestrator.getPeerNetworkPromptPart(conversationId, currentConversation?.kind),
        accessControlPart,
        riskDetectionPart,
        authorizationRecordsPart: opts.orchestrator.usesAuthorizationRecordReview?.(conversationId)
          ? loadPart('authorization-records') : undefined,
        responseFormatPart,
        responseFormatEditPart,
        suggestedActionsPart: opts.orchestrator.getSuggestedActionsMode() === 'ai'
          && (currentConversation?.kind === 'personal' || currentConversation?.kind === 'groupChat' || currentConversation?.kind === 'channel')
          ? loadPart('suggested-actions') : undefined,
        scheduleToolsPart,
        chatThreadsPart: conversationId && opts.orchestrator.canCreateChatThread?.(conversationId)
          ? loadPart('chat-threads') : undefined,
        botPersona: { text: loadBotPersona(opts.botPersonaPath), placeholderForPreview: true },
        customPrompt: { text: loadCustomMainPrompt(opts.customMainPromptPath), placeholderForPreview: true },
        // Generic preview: show a placeholder section so users see the slot
        // exists, even though it's empty without a specific conversation.
        conversationContext: { conversationId: '<runtime>', text: null, placeholderForPreview: true },
      });
      res.json(result);
    } catch (err) {
      res.status(400).json({ error: 'PREVIEW_FAILED', message: (err as Error).message });
    }
  });

  const openInEditorRateLimit = rateLimit({
    windowMs: 60_000,
    limit: 30,
    standardHeaders: true,
    legacyHeaders: false,
  });
  app.post('/api/twin/util/open-in-editor', openInEditorRateLimit, (req, res) => {
    const parse = OpenInEditorBody.safeParse(req.body);
    if (!parse.success) { res.status(400).json({ error: 'INVALID_BODY', issues: parse.error.issues }); return; }
    const abs = resolveOpenInEditorPath(parse.data.path, AGENTS_DIR);
    if (!abs) {
      res.status(403).json({ error: 'PATH_OUT_OF_AGENTS', message: `must be under ${AGENTS_DIR}` });
      return;
    }
    try {
      const editor = resolveEditorExecutable(process.env.TWIN_EDITOR);
      spawn(editor, [abs], { detached: true, stdio: 'ignore', shell: false }).unref();
      res.json({ ok: true, editor, path: abs });
    } catch (err) {
      res.status(500).json({ error: 'EDITOR_SPAWN_FAILED', message: (err as Error).message });
    }
  });

  // ---- schedules --------------------------------------------------------

  // Enrich a schedule row for the UI: `firesAsNewPost` is true when the
  // effective fire target (post_mode-resolved) is a channel ROOT, i.e. each
  // fire starts a brand-new channel post. Derived here so the client badge
  // reflects the ACTUAL target rather than the raw post_mode (a root-bound
  // 'default' schedule also posts anew).
  const serializeSchedule = (row: ReturnType<typeof opts.schedules.get>) => {
    if (!row) return row;
    const targetId = scheduleFireTarget(row, opts.conversations.get(row.conversationId)?.kind);
    const target = opts.conversations.get(targetId);
    const firesAsNewPost =
      !isChannelThread(targetId, target?.kind) &&
      (target?.kind === 'channel' || isChannelScopeId(targetId, target?.kind));
    return { ...row, targetConversationId: targetId, firesAsNewPost,
      chatPostMode: row.postMode === 'new_thread' ? 'new_thread' : 'current',
      toolAuthorizationVersion: scheduleContentVersion(row) };
  };

  app.get('/api/twin/schedules', (_req, res) => {
    res.json(opts.schedules.list().map(serializeSchedule));
  });

  app.post('/api/twin/schedules', (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    const parse = ScheduleCreateBody.safeParse(req.body);
    if (!parse.success) { res.status(400).json({ error: 'INVALID_BODY', issues: parse.error.issues }); return; }
    const body = parse.data;
    let conv = opts.conversations.get(body.conversationId);
    if (body.chatPostMode !== undefined) {
      if (!conv || !['personal', 'groupChat'].includes(conv.kind)) {
        res.status(400).json({ error: 'CHAT_REQUIRED' }); return;
      }
      if (body.chatPostMode !== 'current') body.conversationId = conv.chatParentId ?? conv.id;
      body.postMode = body.chatPostMode === 'new_thread' ? 'new_thread' : 'default';
      conv = opts.conversations.get(body.conversationId);
    }
    if (body.postMode === 'new_thread' && (!conv || !['personal', 'groupChat'].includes(conv.kind) || conv.chatParentId)) {
      res.status(400).json({ error: 'CHAT_MAIN_REQUIRED' }); return;
    }
    if (body.postMode === 'new_post' && conv && conv.kind !== 'channel' && conv.kind !== 'unknown') {
      res.status(400).json({
        error: 'NEW_POST_REQUIRES_CHANNEL',
        message: `postMode 'new_post' only applies to channel conversations (this one is '${conv.kind}').`,
      });
      return;
    }
    if (
      body.coalesceLatest === true
      && !isScheduleConfigCoalesceEligible({
        conversationId: body.conversationId,
        conversationKind: conv?.kind,
        postMode: body.postMode ?? 'default',
        script: body.script,
      })
    ) {
      res.status(400).json({
        error: 'COALESCE_UNSUPPORTED',
        message: 'coalesceLatest only applies to scriptless schedules bound to an existing conversation (not channel roots, new_post, or new_thread).',
      });
      return;
    }
    let nextFireAt: number;
    try {
      nextFireAt = computeNext(body.cron, Date.now());
    } catch (err) {
      res.status(400).json({ error: 'INVALID_CRON', message: (err as Error).message });
      return;
    }
    if (body.scriptRunner !== 'local') {
      res.status(400).json({ error: 'UNSUPPORTED_RUNNER', message: `scriptRunner '${body.scriptRunner}' not implemented yet` });
      return;
    }
    if (body.serviceUrl && body.tenantId) {
      opts.conversations.initializeUnknown(body.conversationId, body.serviceUrl, body.tenantId);
    }
    const { serviceUrl: _serviceUrl, tenantId: _tenantId, chatPostMode: _chatPostMode, ...scheduleBody } = body;
    const row = opts.schedules.insert({
      ...scheduleBody, nextFireAt,
      toolCaller: opts.ownerAadId ? { source: 'web-ui', actorAadId: opts.ownerAadId } : null,
    });
    log(`[web] schedule created id=${row.id} cron="${row.cron}" next=${new Date(nextFireAt).toISOString()}`);
    res.json(serializeSchedule(row));
  });

  app.patch('/api/twin/schedules/:id', (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    const id = req.params.id;
    const existing = opts.schedules.get(id);
    if (!existing) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    const parse = SchedulePatchBody.safeParse(req.body);
    if (!parse.success) { res.status(400).json({ error: 'INVALID_BODY', issues: parse.error.issues }); return; }
    const patch = parse.data;
    if (patch.chatPostMode !== undefined) {
      const target = opts.conversations.get(patch.conversationId ?? existing.conversationId);
      if (!target || !['personal', 'groupChat'].includes(target.kind)) {
        res.status(400).json({ error: 'CHAT_REQUIRED' }); return;
      }
      if (patch.chatPostMode !== 'current') patch.conversationId = target.chatParentId ?? target.id;
      patch.postMode = patch.chatPostMode === 'new_thread' ? 'new_thread' : 'default';
    }
    if (patch.toolAuthorizationVersion !== undefined
      && patch.toolAuthorizationVersion !== scheduleContentVersion(existing)) {
      res.status(409).json({ error: 'SCHEDULE_CONTENT_CHANGED', message: 'Reload and review the current schedule before authorizing its content.' });
      return;
    }
    const targetConvId = patch.conversationId ?? existing.conversationId;
    const effectivePostMode = patch.postMode ?? existing.postMode;
    if (effectivePostMode === 'new_thread') {
      const target = opts.conversations.get(targetConvId);
      if (!target || !['personal', 'groupChat'].includes(target.kind) || target.chatParentId) {
        res.status(400).json({ error: 'CHAT_MAIN_REQUIRED' }); return;
      }
    }
    if (effectivePostMode === 'new_post') {
      const conv = opts.conversations.get(targetConvId);
      if (conv && conv.kind !== 'channel' && conv.kind !== 'unknown') {
        res.status(400).json({
          error: 'NEW_POST_REQUIRES_CHANNEL',
          message: `postMode 'new_post' only applies to channel conversations.`,
        });
        return;
      }
    }
    const effectiveCoalesceLatest = patch.coalesceLatest !== undefined
      ? patch.coalesceLatest
      : existing.coalesceLatest === 1;
    if (
      effectiveCoalesceLatest
      && (patch.coalesceLatest === true
        || patch.script !== undefined
        || patch.postMode !== undefined
        || patch.conversationId !== undefined)
    ) {
      const conv = opts.conversations.get(targetConvId);
      if (!isScheduleConfigCoalesceEligible({
        conversationId: targetConvId,
        conversationKind: conv?.kind,
        postMode: effectivePostMode,
        script: patch.script !== undefined ? patch.script : existing.script,
      })) {
        res.status(400).json({
          error: 'COALESCE_UNSUPPORTED',
          message: 'coalesceLatest only applies to scriptless schedules bound to an existing conversation (not channel roots, new_post, or new_thread).',
        });
        return;
      }
    }
    if (patch.cron !== undefined) {
      try {
        patch.cron = patch.cron.trim();
        const next = computeNext(patch.cron, Date.now());
        (patch as { nextFireAt?: number }).nextFireAt = next;
      } catch (err) {
        res.status(400).json({ error: 'INVALID_CRON', message: (err as Error).message });
        return;
      }
    }
    if (patch.serviceUrl && patch.tenantId) {
      opts.conversations.initializeUnknown(targetConvId, patch.serviceUrl, patch.tenantId);
    }
    const { serviceUrl: _serviceUrl, tenantId: _tenantId, chatPostMode: _chatPostMode, toolAuthorizationVersion, ...schedulePatch } = patch;
    const ownerCaller = opts.ownerAadId ? { source: 'web-ui', actorAadId: opts.ownerAadId } : undefined;
    const row = opts.schedules.update(id, {
      ...schedulePatch,
      toolCaller: toolAuthorizationVersion !== undefined ? ownerCaller ?? null
        : scheduleMutationCaller(existing.toolCaller, ownerCaller, schedulePatch),
    });
    res.json(serializeSchedule(row));
  });

  app.delete('/api/twin/schedules/:id', (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    if (!opts.schedules.get(req.params.id)) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    opts.schedules.delete(req.params.id);
    res.json({ ok: true });
  });

  app.post('/api/twin/schedules/:id/test', async (req, res) => {
    const id = req.params.id;
    const row = opts.schedules.get(id);
    if (!row) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    // Optional: fire the schedule into a test branch instead of the bound
    // conversation. The test chat must belong to the schedule's conv so we
    // don't leak schedule prompts across conversations.
    const targetTestChatId = typeof req.body?.targetTestChatId === 'string' && req.body.targetTestChatId.length > 0
      ? req.body.targetTestChatId
      : undefined;
    if (targetTestChatId) {
      const tc = opts.testChats.get(targetTestChatId);
      if (!tc) { res.status(404).json({ error: 'TEST_CHAT_NOT_FOUND' }); return; }
      if (tc.baseConversationId !== row.conversationId) {
        res.status(400).json({
          error: 'TEST_CHAT_CONV_MISMATCH',
          message: 'test chat does not belong to this schedule\'s base conversation',
        });
        return;
      }
    }
    try {
      const result = await opts.scheduleScanner.fireNow(id, { targetTestChatId });
      res.json({
        ok: true,
        status: result.status,
        target: targetTestChatId
          ? { kind: 'test-chat', id: targetTestChatId }
          : (() => {
              const t = scheduleFireTarget(row, opts.conversations.get(row.conversationId)?.kind);
              const tconv = opts.conversations.get(t);
              return {
                kind: 'conversation',
                id: t,
                firesAsNewPost:
                  !isChannelThread(t, tconv?.kind) &&
                  (tconv?.kind === 'channel' || isChannelScopeId(t, tconv?.kind)),
              };
            })(),
        script: result.result
          ? {
              exitCode: result.result.exitCode,
              durationMs: result.result.durationMs,
              stdout: result.result.stdout,
              stderr: result.result.stderr,
              timedOut: result.result.timedOut,
            }
          : null,
      });
    } catch (err) {
      res.status(500).json({ error: 'TEST_FAILED', message: (err as Error).message });
    }
  });

  // ---- SSE streams -----------------------------------------------------

  app.get('/api/twin/stream/events', (req, res) => {
    const conv = typeof req.query.conv === 'string' && req.query.conv.length > 0 ? req.query.conv : null;
    const teardown = opts.sseBroker.subscribe(res, 'events', conv);
    req.on('close', teardown);
  });

  app.get('/api/twin/stream/sdk', (req, res) => {
    const conv = typeof req.query.conv === 'string' && req.query.conv.length > 0 ? req.query.conv : null;
    const teardown = opts.sseBroker.subscribe(res, 'sdk', conv);
    req.on('close', teardown);
  });

  app.get('/api/twin/stream/pending-permissions', (req, res) => {
    const conv = typeof req.query.conv === 'string' && req.query.conv.length > 0 ? req.query.conv : null;
    const teardown = opts.sseBroker.subscribe(res, 'pending-permissions', conv);
    req.on('close', teardown);
  });

  app.get('/api/twin/stream/pending-elicitations', (req, res) => {
    const conv = typeof req.query.conv === 'string' && req.query.conv.length > 0 ? req.query.conv : null;
    const teardown = opts.sseBroker.subscribe(res, 'pending-elicitations', conv);
    req.on('close', teardown);
  });

  app.get('/api/twin/stream/test-chat-events', (req, res) => {
    const id = typeof req.query.conv === 'string' && req.query.conv.length > 0 ? req.query.conv : null;
    const teardown = opts.sseBroker.subscribe(res, 'test-chat-events', id);
    req.on('close', teardown);
  });

  app.get('/api/twin/stream/test-chat-sdk', (req, res) => {
    const id = typeof req.query.conv === 'string' && req.query.conv.length > 0 ? req.query.conv : null;
    const teardown = opts.sseBroker.subscribe(res, 'test-chat-sdk', id);
    req.on('close', teardown);
  });

  const CreateTestChatBody = z.object({
    baseConversationId: z.string().min(1),
    displayName: z.string().min(1).optional(),
  });
  const RenameTestChatBody = z.object({
    displayName: z.string().trim().min(1).max(120),
  });
  const TurnTestChatBody = z.object({ text: z.string().min(1) });

  app.post('/api/twin/test-chats', (req, res) => {
    const parse = CreateTestChatBody.safeParse(req.body);
    if (!parse.success) { res.status(400).json({ error: 'INVALID_BODY', issues: parse.error.issues }); return; }
    const base = opts.conversations.get(parse.data.baseConversationId);
    if (!base) { res.status(404).json({ error: 'UNKNOWN_BASE_CONVERSATION' }); return; }
    const displayName =
      parse.data.displayName?.trim() ||
      `Test of ${base.displayName ?? base.kind} — ${new Date().toLocaleString()}`;
    const row = opts.testChats.insert({ baseConversationId: base.id, displayName });
    log(`[web] test-chat created id=${row.id} base=${shortId(base.id)} name="${displayName}"`);
    res.json(row);
  });

  app.get('/api/twin/test-chats', (_req, res) => {
    const rows = opts.testChats.listAll().map((r) => ({
      ...r,
      eventCount: opts.testChatEvents.countByTestChat(r.id),
    }));
    res.json(rows);
  });

  app.get('/api/twin/conversations/:id/test-chats', (req, res) => {
    if (!opts.conversations.get(req.params.id)) {
      res.status(404).json({ error: 'NOT_FOUND' });
      return;
    }
    const testChats = isPersonalChatScopeId(req.params.id)
      ? opts.testChats.listAll().filter(tc => opts.conversations.configScopeId(tc.baseConversationId) === req.params.id)
      : opts.testChats.listByBaseConversation(req.params.id);
    const latestByTestChat = new Map(
      (opts.testChatEvents.latestMessages?.(testChats.map((row) => row.id)) ?? [])
        .map((message) => [message.testChatId, message]),
    );
    const rows = testChats.map((r) => ({
      ...r,
      eventCount: opts.testChatEvents.countByTestChat(r.id),
      pendingDepth: 0,
      hasSession: !!r.sdkSessionId,
      latestMessage: messagePreview(latestByTestChat.get(r.id)),
    }));
    res.json(rows);
  });

  app.get('/api/twin/test-chats/:id', (req, res) => {
    const row = opts.testChats.get(req.params.id);
    if (!row) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    const base = opts.conversations.getEffective(row.baseConversationId);
    const baseModelConfig = base ? resolveConversationModelConfig(botMainFrontmatter(), base) : null;
    res.json({
      ...row,
      eventCount: opts.testChatEvents.countByTestChat(row.id),
      base: base ? {
        id: base.id,
        displayName: base.displayName,
        kind: base.kind,
        contextPrompt: base.contextPrompt,
        workspaceDir: base.workspaceDir,
        model: base.model,
        reasoningEffort: base.reasoningEffort,
        contextTier: base.contextTier,
        agentMode: base.agentMode,
        effectiveModel: baseModelConfig?.model ?? null,
        effectiveReasoningEffort: baseModelConfig?.reasoningEffort ?? null,
        effectiveContextTier: baseModelConfig?.contextTier ?? null,
        effectiveAgentMode: base.agentMode ?? botMainFrontmatter().agentMode,
        agentName: base.agentName,
        allowedSubAgents: base.allowedSubAgents,
        enabledBuiltinMcp: base.enabledBuiltinMcp,
        enabledBuiltinMcpTools: base.enabledBuiltinMcpTools,
        copilotConnectorsEnabled: base.copilotConnectorsEnabled,
        channelWorkspaceEnabled: base.channelWorkspaceEnabled,
        channelWorkspaceOverride: base.channelWorkspaceOverride,
        workspaceMasterEnabled: base.workspaceMasterEnabled,
        channelMemoryEnabled: base.channelMemoryEnabled,
        channelMemoryOverride: base.channelMemoryOverride,
        messageProcessingMode: base.messageProcessingMode,
        steeringProfile: base.steeringProfile,
        mainAgentTrackerEnabled: base.mainAgentTrackerEnabled,
        mainAgentTrackerVisibility: base.mainAgentTrackerVisibility,
        mainAgentTrackerOwnEnabled: base.mainAgentTrackerOwnEnabled ?? null,
        mainAgentTrackerOwnVisibility: base.mainAgentTrackerOwnVisibility ?? null,
        mainAgentTrackerInheritedEnabled: base.mainAgentTrackerInheritedEnabled ?? null,
        mainAgentTrackerInheritedVisibility: base.mainAgentTrackerInheritedVisibility ?? null,
        isOwnerPersonal: opts.conversations.isOwnerPersonalChat?.(base.id, {
          tenantId: base.tenantId ?? undefined,
          botAppId: opts.botAppId,
          ownerAadId: opts.ownerAadId,
        }) === true,
        botMainAgentTrackerEnabled: opts.orchestrator?.getMainAgentTrackerEnabled?.() ?? false,
        botMainAgentTrackerVisibility: opts.orchestrator?.getProgressVisibility?.('main-agent-tracker') ?? 'owner',
        effectiveMainAgentTrackerEnabled: opts.orchestrator?.getMainAgentTrackerEnabled?.(base.id) ?? false,
        effectiveMainAgentTrackerVisibility: opts.orchestrator?.getProgressVisibility?.('main-agent-tracker', base.id) ?? 'owner',
      } : null,
    });
  });

  app.patch('/api/twin/test-chats/:id', (req, res) => {
    const row = opts.testChats.get(req.params.id);
    if (!row) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    const parse = RenameTestChatBody.safeParse(req.body);
    if (!parse.success) {
      res.status(400).json({ error: 'INVALID_BODY', issues: parse.error.issues });
      return;
    }
    opts.testChats.setDisplayName(row.id, parse.data.displayName);
    res.json(opts.testChats.get(row.id));
  });

  app.get('/api/twin/test-chats/:id/events', (req, res) => {
    if (!opts.testChats.get(req.params.id)) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    const day = typeof req.query.day === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(req.query.day)
      ? req.query.day
      : null;
    if (day) {
      res.json(opts.testChatEvents.byDay(req.params.id, day));
      return;
    }
    const limit = Math.min(Math.max(parseInt(String(req.query.limit ?? '200'), 10) || 200, 1), 1000);
    const rows = opts.testChatEvents.recent(req.params.id, limit).reverse();
    res.json(rows);
  });

  app.get('/api/twin/test-chats/:id/event-days', (req, res) => {
    if (!opts.testChats.get(req.params.id)) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    res.json(opts.testChatEvents.daysWithEvents(req.params.id));
  });

  app.post('/api/twin/test-chats/:id/turn', (req, res) => {
    const tc = opts.testChats.get(req.params.id);
    if (!tc) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    const parse = TurnTestChatBody.safeParse(req.body);
    if (!parse.success) { res.status(400).json({ error: 'INVALID_BODY', issues: parse.error.issues }); return; }
    try {
      const row = opts.testChatRegistry.pushUserTurn(tc.id, parse.data.text);
      res.json({ ok: true, eventId: row.id });
    } catch (err) {
      if (sendTestChatLifecycleError(res, err)) return;
      res.status(500).json({ error: 'PUSH_FAILED', message: (err as Error).message });
    }
  });

  app.post('/api/twin/test-chats/:id/restart', async (req, res) => {
    const tc = opts.testChats.get(req.params.id);
    if (!tc) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    try {
      const killed = await opts.testChatRegistry.restart(tc.id);
      res.json({ ok: true, hadRunningWorker: killed });
    } catch (err) {
      if (sendTestChatLifecycleError(res, err)) return;
      webRouteLog.error('test-chat restart failed', {
        testChatId: tc.id,
        err: (err as Error).message,
        stack: (err as Error).stack,
      });
      res.status(500).json({ error: 'RESTART_FAILED', message: (err as Error).message });
    }
  });

  app.post('/api/twin/test-chats/:id/new-session', async (req, res) => {
    const tc = opts.testChats.get(req.params.id);
    if (!tc) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    try {
      const result = await opts.testChatRegistry.startNewSession(tc.id);
      res.json({ ok: true, ...result });
    } catch (err) {
      if (sendTestChatLifecycleError(res, err)) return;
      webRouteLog.error('test-chat new-session failed', {
        testChatId: tc.id,
        err: (err as Error).message,
        stack: (err as Error).stack,
      });
      res.status(500).json({ error: 'NEW_SESSION_FAILED', message: (err as Error).message });
    }
  });

  app.post('/api/twin/test-chats/:id/compact', async (req, res) => {
    const tc = opts.testChats.get(req.params.id);
    if (!tc) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    try {
      const result = await opts.testChatRegistry.compact(tc.id);
      if (!result) { res.status(409).json({ error: 'NO_WORKER' }); return; }
      res.json({ ok: true, ...result });
    } catch (err) {
      if (sendTestChatLifecycleError(res, err)) return;
      res.status(500).json({ error: 'COMPACT_FAILED', message: (err as Error).message });
    }
  });

  app.post('/api/twin/test-chats/:id/abort-turn', async (req, res) => {
    const tc = opts.testChats.get(req.params.id);
    if (!tc) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    try {
      const aborted = await opts.testChatRegistry.abortTurn(tc.id);
      res.json({ ok: true, aborted });
    } catch (err) {
      if (sendTestChatLifecycleError(res, err)) return;
      res.status(500).json({ error: 'ABORT_FAILED', message: (err as Error).message });
    }
  });

  app.get('/api/twin/test-chats/:id/pending-permissions', (req, res) => {
    const tc = opts.testChats.get(req.params.id);
    if (!tc) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    res.json({ items: opts.orchestrator.nativePermissions.listForConversation(testChatConversationId(tc.id)) });
  });

  app.post('/api/twin/test-chats/:id/pending-permissions/:requestId/decide', async (req, res) => {
    const tc = opts.testChats.get(req.params.id);
    if (!tc) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    await handleConsolePermissionDecision(req, res, testChatConversationId(tc.id));
  });

  app.get('/api/twin/test-chats/:id/pending-elicitations', (req, res) => {
    const tc = opts.testChats.get(req.params.id);
    if (!tc) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    res.json({ items: opts.orchestrator.nativeElicitations.listForConversation(testChatConversationId(tc.id)) });
  });

  app.post('/api/twin/test-chats/:id/pending-elicitations/:requestId/decide', async (req, res) => {
    const tc = opts.testChats.get(req.params.id);
    if (!tc) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    await handleConsoleElicitationDecision(req, res, testChatConversationId(tc.id));
  });

  app.delete('/api/twin/test-chats/:id', (req, res) => {
    const tc = opts.testChats.get(req.params.id);
    if (!tc) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    if (opts.testChatRegistry.isLifecycleOperationInProgress(tc.id)) {
      res.status(409).json({ error: 'TEST_CHAT_BUSY', message: 'Test chat session maintenance is already in progress.' });
      return;
    }
    opts.testChatRegistry.shutdown(tc.id);
    opts.testChats.delete(tc.id);
    log(`[web] test-chat deleted id=${tc.id}`);
    res.json({ ok: true });
  });

  app.get('/api/twin/workload', (req, res) => {
    const result = buildWorkload({
      now: Date.now(),
      turns: opts.orchestrator.workloadSnapshot(),
      heldRunning: [],
      remoteActive: [],
      schedules: opts.schedules.list(),
      maxLastEventAt: opts.conversations.maxLastEventAt(),
      excludeConversations: queryList(req.query.excludeConversation),
      excludeSessions: queryList(req.query.excludeSession),
      scheduleWindowSec: queryInt(req.query.scheduleWindowSec, 600),
      idleThresholdSec: queryInt(req.query.idleThresholdSec, 0),
    });
    const maintenance = {
      conversations: opts.orchestrator.maintenanceSnapshot(),
      testChats: opts.testChatRegistry?.maintenanceSnapshot(),
    };
    const maintaining = Object.values(maintenance).some(state => state && (state.global || state.restoring.length > 0));
    const stalledTurns = opts.orchestrator.stalledTurnsSnapshot?.() ?? { count: 0, crossSession: false, items: [] };
    const sessionInitTimeouts = opts.orchestrator.sessionInitTimeoutsSnapshot?.()
      ?? { count: 0, distinctWorkers: 0, crossSession: false, windowMs: 10 * 60_000, items: [] };
    const evictionStatus = opts.orchestrator.idleWorkerEvictionStatus?.();
    const sharedCliWedge = opts.orchestrator.sharedCliWedgeSnapshot?.() ?? {
      suspected: stalledTurns.crossSession || sessionInitTimeouts.crossSession,
      reasons: [
        ...(stalledTurns.crossSession ? ['opener-stall' as const] : []),
        ...(sessionInitTimeouts.crossSession ? ['create-session-timeout-storm' as const] : []),
      ],
      stalledTurnCount: stalledTurns.count,
      timedOutInitWorkers: sessionInitTimeouts.distinctWorkers,
      timedOutInitCount: sessionInitTimeouts.count,
      loadedWorkers: evictionStatus?.loadedWorkers ?? 0,
      maxLoadedWorkers: evictionStatus?.maxLoadedWorkers ?? 20,
      globalStdioMcpServers: null,
      recommendation: (stalledTurns.crossSession || sessionInitTimeouts.crossSession)
        ? 'Use /restart-copilot to recover the shared Copilot CLI.'
        : null,
    };
    res.json({ ...result, idle: result.idle && !maintaining, maintenance, stalledTurns, sessionInitTimeouts, sharedCliWedge });
  });

  // Cleanly close every held LOCAL sub-agent session BEFORE a stop/restart.
  // beginDrain first blocks new local dispatches and waits for ones already
  // opening, so the snapshot cannot miss a newly published hold. Attended close
  // physically terminates the exact validated ui-server and frees its lock while
  // preserving resumable on-disk state; headless close disconnects. A failed
  // drain re-enables dispatching and reports every per-session error.
  app.post('/api/twin/drain', async (_req, res) => {
    res.json({ ok: true, closedCount: 0, closed: [], errors: [] });
  });

  app.get('/api/twin/copilot-subagent-tracker/status', (_req, res) => {
    res.set('Cache-Control', 'no-store');
    res.json({ mode: opts.orchestrator.getCopilotSubagentTrackerMode(),
      visibility: opts.orchestrator.getProgressVisibility('copilot-subagent-tracker') });
  });
  app.put('/api/twin/copilot-subagent-tracker/config', async (req, res) => {
    if (!requireOwnerConsoleMutation(req, res)) return;
    const parsed = ConsoleUpdateSchema.safeParse({ ...req.body, setting: 'copilot-subagent-tracker' });
    if (!parsed.success) {
      res.status(400).json({ error: 'INVALID_COPILOT_SUBAGENT_TRACKER_CONFIG', issues: parsed.error.issues });
      return;
    }
    try {
      await consoleSettings.update(parsed.data);
      res.json({ mode: opts.orchestrator.getCopilotSubagentTrackerMode(),
        visibility: opts.orchestrator.getProgressVisibility('copilot-subagent-tracker') });
    } catch (err) {
      webRouteLog.error('copilot subagent tracker update failed', { err: (err as Error).message,
        stack: (err as Error).stack });
      res.status(500).json({ error: 'COPILOT_SUBAGENT_TRACKER_FAILED', message: (err as Error).message });
    }
  });

  app.get('/api/twin/inactive-conversations/status', (_req, res) => {
    res.json(opts.inactiveConversations.getConfig());
  });

  app.get('/api/twin/idle-worker-eviction/status', (req, res) => {
    res.set('Cache-Control', 'no-store');
    if (!requireOwnerConsoleRequest(req, res)) return;
    res.json(opts.orchestrator.idleWorkerEvictionStatus());
  });

  app.put('/api/twin/idle-worker-eviction/config', async (req, res) => {
    res.set('Cache-Control', 'no-store');
    if (!requireOwnerConsoleRequest(req, res)) return;
    const site = req.get('sec-fetch-site');
    if (site && site !== 'same-origin' && site !== 'none') {
      res.status(403).json({ error: 'OWNER_CONSOLE_ONLY' });
      return;
    }
    const parsed = z.object({
      enabled: idleWorkerEvictionConfigSchema.shape.enabled.optional(),
      maxLoadedWorkers: idleWorkerEvictionConfigSchema.shape.maxLoadedWorkers.optional(),
    }).strict().refine(
      data => data.enabled !== undefined || data.maxLoadedWorkers !== undefined,
      { message: 'At least one field (enabled or maxLoadedWorkers) must be provided.' },
    ).safeParse(req.body);
    if (!parsed.success) {
      res.status(400).json({ error: 'INVALID_CONFIG', issues: parsed.error.issues });
      return;
    }
    try {
      const saved = await patchLocalOverridesIdleWorkerEviction(opts.configPaths, parsed.data);
      opts.orchestrator.setIdleWorkerEvictionConfig(saved);
      res.json(opts.orchestrator.idleWorkerEvictionStatus());
    } catch (err) {
      webRouteLog.error('idle worker eviction config update failed', {
        route: 'PUT /api/twin/idle-worker-eviction/config', botAppId: opts.botAppId,
        err: err instanceof Error ? err.stack : String(err),
      });
      res.status(500).json({ error: 'IDLE_WORKER_EVICTION_CONFIG_FAILED', message: (err as Error).message });
    }
  });

  // ---- Working hours with 24/7 exceptions (#552) ---------------------------
  const workingHoursStatusPayload = () => {
    const resolved = opts.orchestrator.getWorkingHoursConfig();
    return {
      config: resolved.config,
      invalidError: resolved.invalidError ?? null,
      windowOpen: isWithinWorkingHours(resolved),
      queue: opts.workingHoursQueue?.summary() ?? {
        queued: 0, queuedInbound: 0, queuedOutbound: 0, claimed: 0, needsOwner: 0, expired: 0, dropped: 0,
      },
    };
  };

  app.get('/api/twin/working-hours/status', (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    res.json(workingHoursStatusPayload());
  });

  app.get('/api/twin/working-hours/people', (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    res.set('Cache-Control', 'no-store');
    try {
      res.json({ people: opts.users.listHumanIdentities() });
    } catch (err) {
      webRouteLog.error('working hours people list failed', { error: (err as Error).stack });
      res.status(500).json({ error: 'WORKING_HOURS_PEOPLE_FAILED', message: 'Could not load existing people.' });
    }
  });

  app.get('/api/twin/working-hours/bots', (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    res.set('Cache-Control', 'no-store');
    try {
      res.json({ bots: opts.users.listBotIdentities() });
    } catch (err) {
      webRouteLog.error('working hours bots list failed', { error: (err as Error).stack });
      res.status(500).json({ error: 'WORKING_HOURS_BOTS_FAILED', message: 'Could not load existing bots.' });
    }
  });

  app.put('/api/twin/working-hours/config', async (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    const site = req.get('sec-fetch-site');
    if (site && site !== 'same-origin' && site !== 'none') {
      res.status(403).json({ error: 'OWNER_CONSOLE_ONLY', message: 'Edit working hours in the owner console.' });
      return;
    }
    if (!req.is('application/json')) { res.status(415).json({ error: 'JSON_REQUIRED' }); return; }
    let validated;
    try {
      validated = validateWorkingHoursConfig(req.body);
    } catch (err) {
      res.status(400).json({ error: 'INVALID_WORKING_HOURS', message: (err as Error).message });
      return;
    }
    try {
      const saved = await patchLocalOverridesWorkingHours(opts.configPaths, validated);
      opts.orchestrator.setWorkingHoursConfig(saved);
      void opts.workingHoursScanner?.triggerScan('config-change');
      res.json(workingHoursStatusPayload());
    } catch (err) {
      webRouteLog.error('working hours config update failed', {
        route: 'PUT /api/twin/working-hours/config', botAppId: opts.botAppId,
        err: err instanceof Error ? err.stack : String(err),
      });
      res.status(500).json({ error: 'WORKING_HOURS_CONFIG_FAILED', message: (err as Error).message });
    }
  });

  app.get('/api/twin/working-hours/queue', (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    const rows = opts.workingHoursQueue?.list({ statuses: ['queued', 'claimed', 'needs_owner'], limit: 100 }) ?? [];
    res.json({
      items: rows.map(r => ({
        id: r.id,
        direction: r.direction,
        sourceType: r.sourceType,
        conversationId: r.conversationId,
        senderKey: r.senderKey,
        actorName: r.actorName,
        status: r.status,
        createdAt: r.createdAt,
        expiresAt: r.expiresAt,
        claimedAt: r.claimedAt,
        completedAt: r.completedAt,
        errorText: r.errorText,
      })),
    });
  });

  app.post('/api/twin/working-hours/queue/:id/dismiss', (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    const site = req.get('sec-fetch-site');
    if (site && site !== 'same-origin' && site !== 'none') {
      res.status(403).json({ error: 'OWNER_CONSOLE_ONLY', message: 'Manage working-hours queue in the owner console.' });
      return;
    }
    const id = String(req.params.id ?? '').trim();
    if (!id || !opts.workingHoursQueue) {
      res.status(404).json({ error: 'NOT_FOUND' });
      return;
    }
    const dismissed = opts.workingHoursQueue.dismissNeedsOwner(id);
    if (!dismissed) {
      res.status(404).json({ error: 'NOT_FOUND', message: 'Item not found or not flagged for owner.' });
      return;
    }
    res.json({ ok: true, id, queue: opts.workingHoursQueue.summary() });
  });
  app.put('/api/twin/inactive-conversations/config', async (req, res) => {
    const parsed = inactiveConversationsConfigSchema.partial()
      .refine(value => Object.values(value).some(v => v !== undefined), 'Provide enabled or idleDays')
      .safeParse(req.body);
    if (!parsed.success) {
      res.status(400).json({ error: 'INVALID_CONFIG', issues: parsed.error.issues });
      return;
    }
    try {
      const saved = await consoleSettings.update({ setting: 'inactive-conversations', ...parsed.data });
      res.json(saved.configured);
    } catch (err) {
      webRouteLog.error('inactivity config update failed', {
        route: 'PUT /api/twin/inactive-conversations/config', botAppId: opts.botAppId,
        err: err instanceof Error ? err.stack : String(err),
      });
      res.status(500).json({ error: 'INACTIVITY_CONFIG_FAILED', message: (err as Error).message });
    }
  });

  const mainAgentTrackerStatus = async () => ({
    ...await consoleSettings.read({ setting: 'main-agent-tracker' }),
    updateChannel: await readAutoUpdateChannel(opts.configPaths),
  });
  app.get('/api/twin/main-agent-tracker/status', async (req, res) => {
    res.set('Cache-Control', 'no-store');
    if (!requireOwnerConsoleRequest(req, res)) return;
    try { res.json(await mainAgentTrackerStatus()); }
    catch (error) {
      webRouteLog.error('main agent tracker settings read failed', { error: String(error) });
      res.status(500).json({ error: 'MAIN_AGENT_TRACKER_SETTINGS_FAILED', message: (error as Error).message });
    }
  });
  app.put('/api/twin/main-agent-tracker/config', async (req, res) => {
    if (!requireOwnerConsoleMutation(req, res)) return;
    const parsed = ConsoleUpdateSchema.safeParse({ ...req.body, setting: 'main-agent-tracker' });
    if (!parsed.success) {
      res.status(400).json({ error: 'INVALID_MAIN_AGENT_TRACKER_CONFIG', issues: parsed.error.issues });
      return;
    }
    try {
      await consoleSettings.update(parsed.data);
      res.json(await mainAgentTrackerStatus());
    } catch (error) {
      webRouteLog.error('main agent tracker settings failed', { error: String(error) });
      res.status(500).json({ error: 'MAIN_AGENT_TRACKER_SETTINGS_FAILED', message: (error as Error).message });
    }
  });

  app.get('/api/twin/message-checks/status', (req, res) => {
    res.set('Cache-Control', 'no-store');
    if (!requireOwnerConsoleRequest(req, res)) return;
    res.json(opts.orchestrator.getMessageCheckStatus());
  });
  const auditLimit = z.string().regex(/^[1-9]\d*$/).transform(Number).pipe(z.number().int().positive()).optional();
  const historyQuery = z.object({
    status: z.enum(['all', 'needs_review', 'check_unknown']).optional(),
    since: z.string().regex(/^\d+$/).transform(Number).pipe(z.number().int().nonnegative()).optional(),
    limit: auditLimit,
  });
  app.get('/api/twin/message-checks/history', (req, res) => {
    if (!requireOwnerConsoleMutation(req, res)) return;
    const query = historyQuery.safeParse(req.query);
    if (!query.success) { res.status(400).json({ error: 'INVALID_HISTORY_QUERY' }); return; }
    try {
      res.json(queryRaiFailureHistory(opts.events, opts.conversations, { ...query.data, botAppId: opts.botAppId }));
    } catch (error) {
      webRouteLog.error('message check history read failed', { error: String(error) });
      res.status(500).json({ error: 'RAI_HISTORY_READ_FAILED', message: 'Flagged reply history could not be read.' });
    }
  });
  app.get('/api/twin/message-checks/audit-reports', (req, res) => {
    if (!requireOwnerConsoleMutation(req, res)) return;
    const limit = auditLimit.safeParse(req.query.limit);
    if (!limit.success) { res.status(400).json({ error: 'INVALID_LIMIT' }); return; }
    if (!opts.raiDailyDigest) { res.status(503).json({ error: 'ACTIVITY_AUDIT_UNAVAILABLE' }); return; }
    try {
      res.json({ reports: opts.raiDailyDigest.listReports(limit.data) });
    } catch (error) {
      webRouteLog.error('activity audit reports read failed', { error: String(error) });
      res.status(500).json({ error: 'AUDIT_REPORTS_READ_FAILED', message: 'Saved reports could not be read.' });
    }
  });
  app.post('/api/twin/message-checks/audit-reports/run', async (req, res) => {
    if (!requireOwnerConsoleMutation(req, res)) return;
    if (!opts.raiDailyDigest) { res.status(503).json({ error: 'ACTIVITY_AUDIT_UNAVAILABLE' }); return; }
    try {
      res.json({ report: await opts.raiDailyDigest.runManual() });
    } catch (error) {
      webRouteLog.warn('manual activity audit failed', { errorType: error instanceof Error ? error.name : 'unknown' });
      res.status(500).json({ error: 'ACTIVITY_AUDIT_RUN_FAILED', message: 'Check saved audit consent and model availability, then retry.' });
    }
  });
  app.get('/api/twin/conversations/:id/message-checks/:checkId', (req, res) => {
    res.set('Cache-Control', 'no-store');
    const site = req.get('sec-fetch-site');
    if (!isOwnerConsoleAddress(req.socket.remoteAddress)
      || site && site !== 'same-origin' && site !== 'none') {
      res.status(403).json({ error: 'OWNER_CONSOLE_ONLY', message: 'Open RAI details in the owner console.' });
      return;
    }
    const audit = opts.events.get(req.params.checkId);
    if (!opts.conversations.get(req.params.id) || !audit || audit.conversationId !== req.params.id
      || audit.kind !== 'messageCheck' || audit.source !== 'system' || audit.actorKind !== 'system') {
      res.status(404).json({ error: 'RAI_AUDIT_NOT_FOUND', message: 'The saved review record is unavailable.' });
      return;
    }
    try {
      const check = JSON.parse(audit.rawJson).messageCheck;
      const candidate = typeof check?.eventId === 'string' ? opts.events.get(check.eventId) : undefined;
      if (!candidate || candidate.conversationId !== audit.conversationId
        || candidate.source !== 'bot' || candidate.actorKind !== 'bot') {
        res.status(404).json({ error: 'RAI_CANDIDATE_NOT_FOUND', message: 'The original reviewed message is unavailable.' });
        return;
      }
      const raw = JSON.parse(candidate.rawJson);
      const current = raw.rai?.checkId === audit.id;
      res.json({
        check: { id: audit.id, startedAt: audit.ts, verdict: check.verdict, code: check.code,
          model: check.model, businessModel: check.businessModel,
          attemptId: check.attemptId, billingAttemptId: check.billingAttemptId,
          publicFailure: check.publicFailure, reason: check.reason, credits: check.credits,
          cache: check.cache, recheckOf: check.recheckOf },
        candidate: { id: candidate.id, text: candidate.text, delivery: current ? raw.delivery : null,
          rai: current ? { state: raw.rai.state, code: raw.rai.code } : null },
        current,
      });
    } catch (error) {
      webRouteLog.error('message check audit read failed', { conversationId: req.params.id,
        checkId: req.params.checkId, error: error instanceof Error ? error.stack : String(error) });
      res.status(500).json({ error: 'RAI_AUDIT_READ_FAILED', message: 'The saved review record could not be read.' });
    }
  });
  app.put('/api/twin/message-checks/config', async (req, res) => {
    if (!requireOwnerConsoleMutation(req, res)) return;
    try {
      await opts.orchestrator.configureMessageChecks(req.body?.config, req.body?.acknowledgeProcessingAndCost === true,
        req.body?.acknowledgeDailyAuditCost === true);
      res.json(opts.orchestrator.getMessageCheckStatus());
    } catch (error) {
      webRouteLog.warn('message check settings not saved', { error: (error as Error).message });
      res.status(400).json({ error: 'MESSAGE_CHECK_SETTINGS_NOT_SAVED', message: (error as Error).message });
    }
  });

  // ---- GLOBAL message-processing mode -----------------------------------
  //
  // Explicit global steering overrides both the mode and profile for each chat;
  // the legacy `steering` value keeps each chat's profile.
  app.get('/api/twin/message-processing/status', (_req, res) => {
    res.json({ mode: opts.orchestrator.getGlobalMessageProcessingMode() });
  });
  app.put('/api/twin/message-processing/config', async (req, res) => {
    const parsed = MessageProcessingSettingModes.safeParse(req.body?.mode);
    if (!parsed.success) {
      res.status(400).json({
        error: 'INVALID_MODE',
        message: "mode must be 'sequential' | 'steering-open' | 'steering-guarded' | 'per-conv' (or legacy 'steering')",
      });
      return;
    }
    try {
      const mode = parsed.data;
      await consoleSettings.update({ setting: 'message-processing', mode });
      res.json({ mode });
    } catch (err) {
      res.status(500).json({ error: (err as Error).message });
    }
  });

  const localHistoryStatus = async () => {
    const res = opts.consoleSettings
      ? await opts.consoleSettings.read({ setting: 'local-history' })
      : { configured: { enabled: opts.orchestrator.getLocalHistoryEnabled() }, stored: null };
    return { enabled: Boolean(res.configured.enabled), stored: res.stored };
  };
  app.get('/api/twin/local-history/status', async (req, res) => {
    res.set('Cache-Control', 'no-store');
    if (!requireOwnerConsoleRequest(req, res)) return;
    try { res.json(await localHistoryStatus()); }
    catch (error) {
      res.status(500).json({ error: 'LOCAL_HISTORY_SETTINGS_FAILED', message: (error as Error).message });
    }
  });
  app.put('/api/twin/local-history/config', async (req, res) => {
    res.set('Cache-Control', 'no-store');
    if (!requireOwnerConsoleRequest(req, res)) return;
    const site = req.get('sec-fetch-site');
    if (site && site !== 'same-origin' && site !== 'none') {
      res.status(403).json({ error: 'OWNER_CONSOLE_ONLY' });
      return;
    }
    const parsed = z.object({ enabled: z.boolean().nullable() }).strict().safeParse(req.body);
    if (!parsed.success) {
      res.status(400).json({ error: 'INVALID_LOCAL_HISTORY_CONFIG', issues: parsed.error.issues });
      return;
    }
    try {
      await consoleSettings.update({ setting: 'local-history', enabled: parsed.data.enabled });
      res.json(await localHistoryStatus());
    } catch (error) {
      webRouteLog.error('local history settings failed', { error: String(error) });
      res.status(500).json({ error: 'LOCAL_HISTORY_SETTINGS_FAILED', message: (error as Error).message });
    }
  });
  app.get('/api/twin/message-editing/status', (_req, res) => {
    res.json({ enabled: opts.orchestrator.getMessageEditingEnabled() });
  });
  app.put('/api/twin/message-editing/config', async (req, res) => {
    const enabled = (req.body as { enabled?: unknown })?.enabled;
    if (typeof enabled !== 'boolean') {
      res.status(400).json({ error: 'INVALID_ENABLED', message: 'enabled must be a boolean' });
      return;
    }
    try {
      await consoleSettings.update({ setting: 'message-editing', enabled });
      res.json({ enabled });
    } catch (err) {
      res.status(500).json({ error: (err as Error).message });
    }
  });

  app.get('/api/twin/personal-threads/status', (_req, res) => {
    res.json({ enabled: opts.orchestrator.getPersonalThreadsEnabled() });
  });
  app.put('/api/twin/personal-threads/config', async (req, res) => {
    const enabled = (req.body as { enabled?: unknown })?.enabled;
    if (typeof enabled !== 'boolean') {
      res.status(400).json({ error: 'INVALID_ENABLED', message: 'enabled must be a boolean' });
      return;
    }
    try {
      await patchLocalOverridesPersonalThreads(opts.configPaths, { enabled });
      opts.orchestrator.setPersonalThreadsEnabled(enabled);
      res.json({ enabled: opts.orchestrator.getPersonalThreadsEnabled() });
    } catch (err) {
      res.status(500).json({ error: (err as Error).message });
    }
  });

  app.get('/api/twin/peer-network/status', (_req, res) => {
    res.json({
      eligible: opts.orchestrator.getTwinPeerNetworkEligible(),
      enabled: opts.orchestrator.getTwinPeerNetworkEnabled(),
    });
  });
  app.put('/api/twin/peer-network/config', async (req, res) => {
    if (!opts.orchestrator.getTwinPeerNetworkEligible()) {
      res.status(403).json({ error: 'PEER_NETWORK_NOT_ELIGIBLE', message: 'Peer Network is not enabled for this account' });
      return;
    }
    const enabled = (req.body as { enabled?: unknown })?.enabled;
    if (typeof enabled !== 'boolean') {
      res.status(400).json({ error: 'INVALID_ENABLED', message: 'enabled must be a boolean' });
      return;
    }
    try {
      await patchLocalOverridesTwinPeerNetwork(opts.configPaths, enabled);
      const { restartedWorkers } = await opts.orchestrator.setTwinPeerNetworkEnabled(enabled);
      res.json({ eligible: true, enabled, restartedWorkers });
    } catch (err) {
      webRouteLog.error('Twin Peer Network update failed', {
        err: err instanceof Error ? err.stack : String(err),
      });
      res.status(500).json({ error: 'PEER_NETWORK_UPDATE_FAILED', message: (err as Error).message });
    }
  });

  async function peerV2Status() {
    const eligible = opts.orchestrator.getTwinPeerNetworkEligible();
    const enabled = await readTwinPeerV2Enabled(opts.configPaths);
    const runningEnabled = opts.orchestrator.getTwinPeerV2Enabled();
    const peerNetworkEnabled = opts.orchestrator.getTwinPeerNetworkEnabled();
    return { eligible, enabled, runningEnabled, peerNetworkEnabled,
      active: runningEnabled && peerNetworkEnabled, restartRequired: enabled !== runningEnabled };
  }
  app.get('/api/twin/peer-v2/status', async (_req, res) => {
    try {
      res.json(await peerV2Status());
    } catch (err) {
      webRouteLog.error('Twin Peer 2.0 status failed', { err: err instanceof Error ? err.stack : String(err) });
      res.status(500).json({ error: 'PEER_V2_STATUS_FAILED', message: (err as Error).message });
    }
  });
  app.put('/api/twin/peer-v2/config', async (req, res) => {
    const enabled: unknown = req.body?.enabled;
    if (typeof enabled !== 'boolean') {
      res.status(400).json({ error: 'INVALID_ENABLED', message: 'enabled must be a boolean' });
      return;
    }
    try {
      await consoleSettings.update({ setting: 'peer-v2', enabled });
      res.json(await peerV2Status());
    } catch (err) {
      webRouteLog.error('Twin Peer 2.0 update failed', { err: err instanceof Error ? err.stack : String(err) });
      res.status(500).json({ error: 'PEER_V2_UPDATE_FAILED', message: (err as Error).message });
    }
  });

  app.get('/api/twin/suggested-actions/status', (_req, res) => {
    res.json({ mode: opts.orchestrator.getSuggestedActionsMode() });
  });
  app.put('/api/twin/suggested-actions/config', async (req, res) => {
    const mode: unknown = req.body?.mode;
    if (mode !== 'off' && mode !== 'at' && mode !== 'ai') {
      res.status(400).json({ error: 'INVALID_MODE', message: "mode must be 'off', 'at', or 'ai'" });
      return;
    }
    try {
      await consoleSettings.update({ setting: 'suggested-actions', mode });
      res.json({ mode });
    } catch (err) {
      res.status(500).json({ error: (err as Error).message });
    }
  });

  // ---- GLOBAL monologue mode (tri-state) ----------------------------
  //
  // The main agent's raw output sometimes carries monologue / process
  // narration as plain prose instead of a validated JSON response envelope.
  // Tri-state (legacy on/off boolean still accepted + mapped):
  //   - `on` (DEFAULT) — an assistant reply with NO valid JSON envelope
  //     anywhere in it (pure monologue / process prose) is filtered out (never
  //     delivered), recorded as an auditable botFiltered event; only the turn's
  //     final block is delivered.
  //   - `off` — legacy prose-fallback: every bare-prose block is posted as-is
  //     and kept.
  //   - `auto-delete` — interim bare-prose monologue is POSTED live (so the user
  //     sees the progress trail) then best-effort DELETED once the turn's real
  //     reply lands (or at turn end if none did). The real reply is delivered by
  //     the exact same path as on/off — never edited, held, or consumed.
  // Replies that DO contain one or more valid JSON envelopes are always
  // delivered regardless of the mode. Persisted to local-overrides.json
  // (API-injectable) + applied live on the very next assistant message (no
  // restart needed).
  app.get('/api/twin/monologue-filter/status', (_req, res) => {
    res.json({ mode: opts.orchestrator.getMonologueFilterMode() });
  });
  app.put('/api/twin/monologue-filter/config', async (req, res) => {
    const body = (req.body ?? {}) as { mode?: unknown; enabled?: unknown };
    // Accept the tri-state `mode`, or a legacy boolean `enabled` (true→on,
    // false→off) for backward compatibility with older callers.
    const parsed = MonologueSettingModes.safeParse(body.mode);
    const mode = parsed.success ? parsed.data : typeof body.enabled === 'boolean' ? (body.enabled ? 'on' : 'off') : undefined;
    if (!mode) {
      res.status(400).json({ error: 'INVALID_MODE', message: "mode must be one of 'on' | 'off' | 'auto-delete'" });
      return;
    }
    try {
      await consoleSettings.update({ setting: 'monologue-filter', mode });
      res.json({ mode });
    } catch (err) {
      res.status(500).json({ error: (err as Error).message });
    }
  });

  // ---- GLOBAL reaction-ack (auto-react to inbound messages) ----------------
  //
  // twin-main auto-adds an emoji reaction to each genuine new inbound Teams
  // message as a pure-code receipt, fired BEFORE and independent of the LLM
  // turn. Two knobs, mirroring the monologue-filter global default:
  //   - `mode`  : where to ack — `always` (DEFAULT) both chats+channels, `off`
  //               never, `chat` only 1:1/group chats, `channel` only channels.
  //   - `emoji` : which reaction — a REACTION_CATALOG connector type, or
  //               `random` (DEFAULT) to pick uniformly across the whole catalog
  //               on each ack.
  // Persisted to local-overrides.json (`reactionAck`) + applied live via the
  // orchestrator (no restart). The GET also returns the catalog so the console
  // can build the emoji picker from the single source of truth. The connector
  // PUT itself runs on the relay (only it holds the bot identity); this config
  // just decides whether/what op twin-main emits.
  app.get('/api/twin/reaction-ack/status', (_req, res) => {
    const cfg = opts.orchestrator.getReactionAckConfig();
    res.json({
      mode: cfg.mode,
      emoji: cfg.emoji,
      randomValue: RANDOM_EMOJI,
      catalog: REACTION_CATALOG,
    });
  });
  app.put('/api/twin/reaction-ack/config', async (req, res) => {
    const body = (req.body ?? {}) as { mode?: unknown; emoji?: unknown };
    // Validate mode if present: must be one of the four documented values.
    if (body.mode !== undefined) {
      if (!ReactionAckSettingModes.safeParse(body.mode).success) {
        res.status(400).json({ error: 'INVALID_MODE', message: "mode must be one of 'always' | 'off' | 'chat' | 'channel'" });
        return;
      }
    }
    // Validate emoji if present: `random` or a known catalog type — never let a
    // typo persist a value the connector would reject.
    if (body.emoji !== undefined) {
      if (!ReactionAckSettingEmoji.safeParse(body.emoji).success) {
        res.status(400).json({ error: 'INVALID_EMOJI', message: `emoji must be 'random' or a known catalog type (${REACTION_CATALOG.map((c) => c.type).join(', ')})` });
        return;
      }
    }
    if (body.mode === undefined && body.emoji === undefined) {
      res.status(400).json({ error: 'EMPTY', message: 'provide at least one of mode | emoji' });
      return;
    }
    try {
      const saved = await consoleSettings.update({ setting: 'reaction-ack', mode: body.mode, emoji: body.emoji });
      res.json(saved.configured);
    } catch (err) {
      res.status(500).json({ error: (err as Error).message });
    }
  });

  // ---- 3-tier Console Settings Presets -----------------------------------
  const buildSettingsPresetsHost = (): SettingsPresetsHost => {
    const readDefaultFrontmatter = () => {
      const def = loadMainAgent('default');
      const overrides = typeof opts.mainOverrides.getEffective === 'function'
        ? opts.mainOverrides.getEffective(def.slug)
        : opts.mainOverrides.getAll(def.slug);
      return applyMainOverrides(def, overrides).frontmatter;
    };
    const findOwnerPersonalScopes = () => {
      const topLevel = opts.conversations.listTopLevel()
        .filter((row) => !isPersonalTaskConversationId(row.id));
      return topLevel.filter((row) => (
        opts.conversations.isOwnerPersonalChat?.(row.id, {
          tenantId: row.tenantId ?? undefined,
          botAppId: opts.botAppId,
          ownerAadId: opts.ownerAadId,
        }) === true
      ));
    };
    const findOwnerPersonalScope = () => findOwnerPersonalScopes()[0] ?? null;
    const host: SettingsPresetsHost = {
      getDefaultAgentMode: () => readDefaultFrontmatter().agentMode,
      setDefaultAgentMode: async (mode) => {
        await consoleSettings.update({ setting: 'agent-mode', mode });
      },
      getConfigDiscoveryEnabled: () => readDefaultFrontmatter().enableConfigDiscovery === true,
      setConfigDiscoveryEnabled: async (enabled) => {
        const current = opts.mainOverrides.getAll('default');
        opts.mainOverrides.replaceAll('default', { ...current, enableConfigDiscovery: enabled });
      },
      getWorkiqState: () => {
        const defaultEnabled = opts.conversations.getAutoEnabledBuiltinMcp().includes(WORKIQ_MCP_ID);
        const topLevel = opts.conversations.listTopLevel()
          .filter((row) => !isPersonalTaskConversationId(row.id));
        const ownerIds = new Set(findOwnerPersonalScopes().map((row) => row.id));
        const sharedExplicitCount = topLevel.filter((row) => !ownerIds.has(row.id) && row.enabledBuiltinMcp !== null).length;
        return {
          defaultEnabled,
          sharedExplicitCount,
        };
      },
      setWorkiqDefaultForNewShared: async (enabled) => {
        await consoleSettings.update({ setting: 'workiq-default', enabled });
      },
      getOwnerPersonalState: () => {
        const ownerRow = findOwnerPersonalScope();
        if (!ownerRow) return null;
        return {
          scopeId: opts.conversations.configScopeId(ownerRow.id),
          workiqEnabled: (ownerRow.enabledBuiltinMcp ?? []).includes(WORKIQ_MCP_ID),
          connectorsEnabled: ownerRow.copilotConnectorsEnabled === true,
          agentModeOverride: ownerRow.agentMode,
        };
      },
      setOwnerPersonalWorkiq: async (scopeId, enabled) => {
        const owners = findOwnerPersonalScopes();
        if (owners.length === 0) {
          opts.conversations.setConversationWorkiqEnabled(scopeId, enabled);
          return;
        }
        for (const ownerRow of owners) {
          opts.conversations.setConversationWorkiqEnabled(ownerRow.id, enabled);
        }
      },
      setOwnerPersonalConnectors: async (scopeId, enabled) => {
        opts.conversations.setCopilotConnectorsEnabled(scopeId, enabled);
      },
      clearOwnerPersonalAgentModeOverride: async (scopeId) => {
        opts.conversations.setAgentMode(scopeId, null);
      },
      getMessageChecksStatus: () => opts.orchestrator.getMessageCheckStatus().config,
      setMessageChecks: async (config, acknowledgeCost) => {
        await opts.orchestrator.configureMessageChecks(config, acknowledgeCost);
      },
      getMessageProcessingMode: () => opts.orchestrator.getGlobalMessageProcessingMode(),
      setMessageProcessingMode: async (mode) => {
        await consoleSettings.update({ setting: 'message-processing', mode });
      },
      getUserAccessMode: () => opts.users.getAccessMode(),
      setUserAccessMode: async (mode) => {
        opts.users.setAccessMode(mode);
      },
      getExternalToolConfig: () => opts.orchestrator.getExternalToolConfig(),
      setExternalToolConfig: async (mode, tools, enabled, lockOpts) => (
        opts.orchestrator.setExternalToolMode(mode, tools, enabled, lockOpts)
      ),
      getSuggestedActionsMode: () => opts.orchestrator.getSuggestedActionsMode(),
      setSuggestedActionsMode: async (mode) => {
        await consoleSettings.update({ setting: 'suggested-actions', mode });
      },
      getMessageEditingEnabled: () => opts.orchestrator.getMessageEditingEnabled(),
      setMessageEditingEnabled: async (enabled) => {
        await consoleSettings.update({ setting: 'message-editing', enabled });
      },
      getMainAgentTrackerEnabled: () => opts.orchestrator.getMainAgentTrackerEnabled(),
      setMainAgentTrackerEnabled: async (enabled) => {
        await consoleSettings.update({ setting: 'main-agent-tracker', enabled });
      },
      getActiveWorkersCount: () => opts.orchestrator.loadedWorkerIds?.().length ?? 0,
      hasBusyOrQueuedWorkers: () => opts.orchestrator.hasBusyOrQueuedWorkers(),
      ...(typeof opts.orchestrator.runWhileIdleForToolGate === 'function' ? {
        runWhileIdleForToolGate: <T>(action: () => Promise<T>, onBusy: () => Error) => (
          opts.orchestrator.runWhileIdleForToolGate(action, onBusy)
        ),
      } : {}),
      reloadIdleWorkers: (reloadOpts) => opts.orchestrator.reloadIdleWorkers(reloadOpts),
    };

    if (typeof opts.orchestrator.getLocalHistoryEnabled === 'function') {
      host.getLocalHistoryEnabled = () => opts.orchestrator.getLocalHistoryEnabled();
      host.setLocalHistoryEnabled = async (enabled) => {
        await consoleSettings.update({ setting: 'local-history', enabled });
      };
    }
    return host;
  };

  app.get('/api/twin/settings/presets', localApiRateLimit, (req, res) => {
    res.set('Cache-Control', 'no-store');
    if (!requireOwnerConsoleRequest(req, res)) return;
    try {
      res.json(computeSettingsPresetsStatus(buildSettingsPresetsHost()));
    } catch (err) {
      webRouteLog.error('settings presets status failed', { err: err instanceof Error ? err.stack : String(err) });
      res.status(500).json({ error: 'SETTINGS_PRESETS_STATUS_FAILED', message: (err as Error).message });
    }
  });

  app.post('/api/twin/settings/presets/apply', localApiRateLimit, async (req, res) => {
    res.set('Cache-Control', 'no-store');
    if (!requireOwnerConsoleRequest(req, res)) return;
    const site = req.get('sec-fetch-site');
    if (site && site !== 'same-origin' && site !== 'none') {
      res.status(403).json({ error: 'OWNER_CONSOLE_ONLY' });
      return;
    }
    const parsed = SettingsPresetApplySchema.safeParse(req.body);
    if (!parsed.success) {
      res.status(400).json({ error: 'INVALID_PRESET_REQUEST', issues: parsed.error.issues });
      return;
    }
    try {
      const result = await applySettingsPreset(buildSettingsPresetsHost(), parsed.data);
      webRouteLog.info('settings preset applied', {
        presetId: result.presetId,
        appliedCount: result.appliedCount,
        reloadedIdleWorkers: result.reloadedIdleWorkers,
        deferredBusyWorkers: result.deferredBusyWorkers,
        restartedForToolGate: result.restartedForToolGate,
      });
      res.json(result);
    } catch (err) {
      if (err instanceof SettingsPresetConsentError) {
        res.status(400).json({ error: err.code, message: err.message });
        return;
      }
      if (err instanceof SettingsPresetConflictError) {
        res.status(409).json({
          error: err.code,
          message: err.message,
          ...(err.status ? { status: err.status } : {}),
        });
        return;
      }
      webRouteLog.error('settings preset apply failed', { err: err instanceof Error ? err.stack : String(err) });
      res.status(500).json({ error: 'SETTINGS_PRESET_APPLY_FAILED', message: (err as Error).message });
    }
  });

  // ---- GLOBAL stale local ui-server reaper --------------------------------
  //
  // Attended sub-agent `copilot --ui-server` windows are tracked in
  // `local_ui_servers` and are NOT auto-closed by the dispatch path, so they
  // accumulate. A GLOBAL (default-ON) periodic reaper closes ones idle >
  // maxIdleHours. These endpoints expose the tracked set + age/stale/held flags,
  // a manual reap (with a `dryRun` preview), and the live config toggle. Config
  // persists to local-overrides.json + applies on the reaper's next tick.
  // ---- SDK debug panel: snapshot + raw event log ----------------------
  //
  // These power the conversation detail page's SDK tab. Every SessionEvent
  // the worker emits is mirrored to disk by SdkEventLog (see
  // ./sdk-event-log.ts) so the UI can show the full frame later without
  // truncation, even if the browser tab missed the live SSE.

  function handleSdkSnapshot(
    conversationId: string,
    res: express.Response,
    sessionLifecycle: ReturnType<Orchestrator['sessionLifecycle']>,
  ): void {
    const snap = opts.sdkEventLog.getSnapshot(conversationId);
    res.json({ ...snap, sessionLifecycle });
  }

  function sdkAgentStatus(configuredAgent: string | null, agent: Awaited<ReturnType<Orchestrator['activeAgent']>>) {
    return {
      configuredAgent,
      reported: agent !== undefined,
      activeAgent: agent ? {
        id: agent.id,
        name: agent.name,
        displayName: agent.displayName,
        description: agent.description,
        source: agent.source,
        path: agent.path,
        model: agent.model,
        toolCount: agent.tools?.length ?? null,
      } : null,
    };
  }

  async function handleSdkEvents(conversationId: string, req: express.Request, res: express.Response): Promise<void> {
    const day = typeof req.query.day === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(req.query.day)
      ? req.query.day
      : undefined;
    const limit = Math.min(Math.max(parseInt(String(req.query.limit ?? '200'), 10) || 200, 1), 2000);
    const offset = Math.max(parseInt(String(req.query.offset ?? '0'), 10) || 0, 0);
    const after = typeof req.query.after === 'string' ? req.query.after : undefined;
    try {
      res.json(await opts.sdkEventLog.readEventPage(conversationId, { day, limit, offset, after }));
    } catch (err) {
      if ((err as Error).message === 'INVALID_SDK_CURSOR') {
        res.status(400).json({ error: 'INVALID_SDK_CURSOR', message: 'The SDK event cursor is invalid.' });
      } else {
        getLogger('sdk-event-log').error('history read failed', { conversationId, err: (err as Error).stack });
        res.status(500).json({ error: 'SDK_EVENTS_READ_FAILED', message: (err as Error).message });
      }
    }
  }

  function handleSdkDownload(conversationId: string, req: express.Request, res: express.Response): void {
    const day = typeof req.query.day === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(req.query.day)
      ? req.query.day
      : null;
    if (!day) { res.status(400).json({ error: 'BAD_DAY', message: 'expected ?day=YYYY-MM-DD' }); return; }
    const root = resolvePath(REPO_DATA_DIR, 'sdk-events');
    const path = resolvePath(opts.sdkEventLog.filePath(conversationId, day));
    if (!path.startsWith(root + sep)) { res.status(400).json({ error: 'INVALID_DIAGNOSTIC_PATH' }); return; }
    if (!existsSync(path)) { res.status(404).json({ error: 'NOT_FOUND', day }); return; }
    res.setHeader('Content-Type', 'application/x-ndjson');
    res.setHeader('Content-Disposition', `attachment; filename="sdk-${shortId(conversationId)}-${day}.jsonl"`);
    void pipeline(createReadStream(path), diagnosticJsonlStream(), res).catch(() => {
      getLogger('sdk-event-log').error('diagnostic download stream failed', { conversationId, day });
      if (!res.destroyed) res.destroy();
    });
  }

  app.get('/api/twin/conversations/:id/sdk-snapshot', (req, res) => {
    handleSdkSnapshot(
      req.params.id,
      res,
      opts.orchestrator.sessionLifecycle(req.params.id),
    );
  });
  app.get('/api/twin/conversations/:id/sdk-peer-probe', async (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    const conv = opts.conversations.getEffective(req.params.id);
    if (!conv) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    try {
      res.json(await withTimeout(opts.orchestrator.probePeerDirectory(conv.id), 15000, 'Live Peer tool probe timed out'));
    } catch (error) {
      getLogger('sdk-tool-inventory').warn('peer probe failed', {
        conversationId: conv.id, error: error instanceof Error ? error.message : String(error),
      });
      res.status(502).json({ error: 'SDK_PEER_PROBE_FAILED', message: (error as Error).message });
    }
  });
  app.get('/api/twin/conversations/:id/sdk-tools', async (req, res) => {
    if (!requireOwnerConsoleRequest(req, res)) return;
    const conv = opts.conversations.getEffective(req.params.id);
    if (!conv) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    try {
      const inventory = await withTimeout(
        opts.orchestrator.toolInventory(conv.id), 5000, 'Live SDK tool metadata timed out');
      getLogger('sdk-tool-inventory').info('live tool inventory', { conversationId: conv.id, ...inventory });
      res.json(inventory);
    } catch (error) {
      getLogger('sdk-tool-inventory').warn('tool inspection failed', {
        conversationId: conv.id, error: error instanceof Error ? error.message : String(error),
      });
      res.status(502).json({ error: 'SDK_TOOL_INSPECTION_FAILED', message: (error as Error).message });
    }
  });
  app.get('/api/twin/conversations/:id/sdk-agent', async (req, res) => {
    const conv = opts.conversations.getEffective(req.params.id);
    if (!conv) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    try {
      res.json(sdkAgentStatus(opts.conversations.effectiveAgentName(conv), await withTimeout(
        opts.orchestrator.activeAgent(conv.id), 3000, 'Copilot SDK agent query timed out')));
    } catch (err) {
      res.status(502).json({ error: 'SDK_AGENT_STATUS_FAILED', message: (err as Error).message });
    }
  });
  const diagnosticDownloadLimit = rateLimit({
    windowMs: 60_000,
    limit: 30,
    standardHeaders: true,
    legacyHeaders: false,
  });
  app.get('/api/twin/conversations/:id/sdk-events', (req, res) => {
    void handleSdkEvents(req.params.id, req, res);
  });
  app.get<{ id: string }>('/api/twin/conversations/:id/sdk-events/download', diagnosticDownloadLimit, (req, res) => {
    handleSdkDownload(req.params.id, req, res);
  });

  app.get('/api/twin/test-chats/:id/sdk-snapshot', (req, res) => {
    handleSdkSnapshot(
      req.params.id,
      res,
      opts.testChatRegistry.sessionLifecycle(req.params.id),
    );
  });
  app.get('/api/twin/test-chats/:id/sdk-agent', async (req, res) => {
    const testChat = opts.testChats.get(req.params.id);
    const base = testChat && opts.conversations.getEffective(testChat.baseConversationId);
    if (!base) { res.status(404).json({ error: 'NOT_FOUND' }); return; }
    try {
      res.json(sdkAgentStatus(base.agentName, await withTimeout(
        opts.testChatRegistry.activeAgent(req.params.id), 3000, 'Copilot SDK agent query timed out')));
    } catch (err) {
      res.status(502).json({ error: 'SDK_AGENT_STATUS_FAILED', message: (err as Error).message });
    }
  });
  app.get('/api/twin/test-chats/:id/sdk-events', (req, res) => {
    void handleSdkEvents(req.params.id, req, res);
  });
  app.get<{ id: string }>('/api/twin/test-chats/:id/sdk-events/download', diagnosticDownloadLimit, (req, res) => {
    handleSdkDownload(req.params.id, req, res);
  });

  // ---- Native Copilot session transcript -------------------------------
  // Distinct from the SDK debug stream above: this resolves the server-owned
  // conversation/test-chat mapping and reads only that session's canonical
  // configDirectory/session-state/<sessionId>/events.jsonl.
  async function handleNativeTranscript(
    sessionId: string | null | undefined,
    req: express.Request,
    res: express.Response,
    savedConfigDirectory?: string | null,
  ): Promise<void> {
    res.setHeader('Cache-Control', 'private, no-store');
    if (!sessionId) {
      res.json({
        availability: 'waiting_for_session',
        sessionId: null,
        source: 'events.jsonl',
        totalEvents: 0,
        lastUpdated: null,
        blocks: [],
        beforeCursor: null,
        endCursor: null,
        hasMore: false,
        parseErrors: 0,
      });
      return;
    }
    try {
      const effectiveMain = applyMainOverrides(loadMainAgent('default'), opts.mainOverrides.getAll('default'));
      const configDir = savedConfigDirectory ?? effectiveMain.frontmatter.configDir;
      const filePath = resolveNativeTranscriptPath(sessionId, configDir);
      const cursor = typeof req.query.cursor === 'string' ? req.query.cursor : undefined;
      const after = typeof req.query.after === 'string' ? req.query.after : undefined;
      const turns = Math.min(Math.max(parseInt(String(req.query.turns ?? '6'), 10) || 6, 1), 20);
      const page = await nativeTranscriptReader.read(sessionId, filePath, { cursor, after, turns });
      res.json(page);
    } catch (err) {
      const code = (err as NodeJS.ErrnoException).code;
      const message = (err as Error).message;
      if (code === 'ENOENT') {
        res.json({
          availability: 'waiting_for_events',
          sessionId,
          source: 'events.jsonl',
          totalEvents: 0,
          lastUpdated: null,
          blocks: [],
          beforeCursor: null,
          endCursor: null,
          hasMore: false,
          parseErrors: 0,
        });
      } else if (message === 'INVALID_CURSOR') {
        res.status(400).json({ error: 'INVALID_CURSOR', message: 'The transcript cursor is invalid.' });
      } else if (message === 'STALE_CURSOR') {
        res.status(409).json({ error: 'STALE_CURSOR', resetRequired: true });
      } else {
        getLogger('native-transcript').error('read failed', { sessionId, err: (err as Error).stack ?? message });
        res.status(500).json({ error: 'TRANSCRIPT_READ_FAILED', message });
      }
    }
  }

  app.get('/api/twin/conversations/:id/transcript', (req, res) => {
    const conversation = opts.conversations.getEffective(req.params.id);
    if (!conversation) {
      res.status(404).json({ error: 'NOT_FOUND' });
      return;
    }
    const session = opts.sessions.get(req.params.id);
    void handleNativeTranscript(session?.mainSessionId, req, res, conversation.sessionConfigDirectory);
  });

  app.get('/api/twin/test-chats/:id/transcript', (req, res) => {
    const testChat = opts.testChats.get(req.params.id);
    if (!testChat) {
      res.status(404).json({ error: 'NOT_FOUND' });
      return;
    }
    void handleNativeTranscript(testChat.sdkSessionId, req, res);
  });

  app.get('/api/twin/copilot-models', (_req, res) => {
    void (async () => {
      try {
        const models = await loadCopilotModels();
        res.json({ models });
      } catch (err) {
        webRouteLog.error('Copilot model discovery failed', {
          err: (err as Error).message,
          stack: (err as Error).stack,
        });
        res.status(503).json({
          error: 'COPILOT_MODELS_UNAVAILABLE',
          message: (err as Error).message,
        });
      }
    })();
  });

  // Process-wide Copilot CLI status. Powers the SDK debug panel's CLI
  // card (connection state, CLI version, auth user, node version, last
  // start() error). Cheap to call — the underlying status/auth queries
  // are cached for ~5s inside copilot-client.
  app.get('/api/twin/sdk-cli-status', (_req, res) => {
    void (async () => {
      try {
        const status = await getCopilotCliStatus();
        res.json(status);
      } catch (err) {
        res.status(500).json({ error: 'CLI_STATUS_FAILED', message: (err as Error).message });
      }
    })();
  });

  // Process-wide Copilot CLI restart. Tears down the shared `copilot` CLI
  // subprocess (and every conv + test-chat worker that multiplexed over it),
  // then eagerly respawns it so the new subprocess re-reads ~/.copilot
  // settings.json (enabledPlugins, global skills, MCP discovery). This is the
  // only lever that picks up a newly-installed GLOBAL Copilot plugin/skill
  // WITHOUT a full twin-main restart. ALL in-flight turns are aborted, so the
  // UI guards this behind an explicit confirmation.
  app.post('/api/twin/sdk-cli-restart', (_req, res) => {
    void (async () => {
      try {
        if (!opts.restartCopilot) throw new Error('Copilot runtime restart is unavailable.');
        const result = await opts.restartCopilot();
        log(`[web] Copilot CLI restarted (convWorkers=${result.convWorkers} testChatWorkers=${result.testChatWorkers})`);
        res.json({ ok: true, ...result });
      } catch (err) {
        webRouteLog.error('Copilot restart failed', { error: err instanceof Error ? err.stack : String(err) });
        res.status(500).json({ error: 'CLI_RESTART_FAILED', message: (err as Error).message });
      }
    })();
  });

  // ---- 404 for any other /api/twin path --------------------------------

  app.use('/api/twin', (_req, res) => {
    res.status(404).json({ error: 'NOT_FOUND' });
  });

  app.get('/api/health', (_req, res) => {
    res.json({ name: 'twin-main', status: 'ok', uptime: process.uptime() });
  });

  log(`[web] routes mounted on shared app (port ${opts.port})`);
}

function shortId(id: string): string {
  return id.length <= 12 ? id : `${id.slice(0, 6)}..${id.slice(-4)}`;
}

function truncate(s: string, n: number): string {
  return s.length <= n ? s : `${s.slice(0, n)}...`;
}

function isSafeSlug(slug: string): boolean {
  return /^[a-zA-Z0-9._-]+$/.test(slug);
}
