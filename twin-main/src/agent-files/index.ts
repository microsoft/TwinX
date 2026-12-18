// File-system-backed agent store. Source of truth for all agent prompts.
//
// Layout (under tools/twin-main/agents/):
//   main/<slug>.md              ← main agent (frontmatter: model/workspaceDir/displayName)
//   sub-contract.md             ← shared sub-agent contract (Tier 0, no frontmatter)
//   sub/<slug>.md               ← deprecated legacy file-backed sub-agent
//   parts/<name>.md             ← shared prompt parts injected into the composed prompt
//                                 (twin-ctx, sub-agent-tools — see PART_REGISTRY)
//
// One file = one agent (or one part). No db for prompt content. Git is
// diff/commit/push.
//
// The per-conversation sub-agent allowlist lives in the db (see schema
// migration v7 + `conversations.allowed_sub_agents_json`) — NOT in the
// main agent's frontmatter. Edit it via the chat detail page's Context
// tab.

import { existsSync, mkdirSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { dirname, join, resolve, sep } from 'node:path';
import { fileURLToPath } from 'node:url';
import yaml from 'js-yaml';
import { z } from 'zod';
import { resolveSafeChild } from '../safe-path.js';

const here = dirname(fileURLToPath(import.meta.url));
// Works for both src/agent-files/index.ts (tsx) and dist/agent-files/index.js:
// parent-of-parent is the package root, sibling `agents/`.
export const AGENTS_DIR = resolve(here, '..', '..', 'agents');

// ---- schemas ----------------------------------------------------------
//
// Twin's saved/frontmatter shape stays flat. ConversationWorker maps it into
// @microsoft/copilot-sdk's nested CreateSessionOptions. There is no
// "preset" knob (built-in Copilot tools are always on; restrict via
// availableTools / excludedTools) and no settingSources knob (the CLI
// reads ~/.copilot/settings.json plus discovers project-scope configs
// when `enableConfigDiscovery: true`).

const AgentModeSchema = z.enum(['interactive', 'plan', 'autopilot', 'shell']);

// Reasoning effort values are advertised by client.listModels() and evolve
// independently of Twin. Keep only identifier-shape validation here; the SDK
// validates whether the selected model supports the chosen value.
export const ReasoningEffortSchema = z.string().trim().min(1).max(32).regex(/^[a-z][a-z0-9_-]*$/);

// SDK `ContextTier` (copilot-sdk types.d.ts). 'long_context' pins the session
// to the 1M-token tier on tiered-pricing models (e.g. claude-opus-4.8);
// 'default' is the 200k tier. Models without a long-context tier ignore it.
export const ContextTierSchema = z.enum(['default', 'long_context']);

// Sub-agent execution backend. 'remote' (default) = dispatch over terminus to
// the bound machine (today's path). 'local' = run in a separate in-process
// Copilot SDK session on the twin host (the sub keeps its OWN cwd/skills/mcp).
const RuntimeSchema = z.enum(['local', 'remote']);

// Mirrors SDK `InfiniteSessionConfig`. We only surface `enabled` (the
// auto-compaction on/off switch) on the main-agent frontmatter; the threshold
// knobs stay at SDK defaults unless an author hand-edits the YAML.
const InfiniteSessionsSchema = z
  .object({
    enabled: z.boolean().optional(),
    backgroundCompactionThreshold: z.number().min(0).max(1).optional(),
    bufferExhaustionThreshold: z.number().min(0).max(1).optional(),
  })
  .passthrough();

const MainFmSchema = z.object({
  displayName: z.string().min(1),
  // Optional — when omitted, the Copilot CLI picks the model from
  // ~/.copilot/settings.json. Pass through verbatim; don't default.
  model: z.string().optional(),
  workspaceDir: z.string().min(1),
  // DEPRECATED (since schema v7). The runtime sub-agent allowlist now
  // lives per-conversation in `conversations.allowed_sub_agents_json`
  // (set via the chat detail page's Sub-agents tab). The field is kept on
  // the schema (optional) so existing main-agent .md files still parse;
  // it is NOT read by the orchestrator or test-chat registry. Migration
  // v7 backfilled this list onto every existing conversation as a
  // one-time seed.
  allowedSubAgents: z.array(z.string()).default([]),
  // Allow / deny lists forwarded to CreateSessionOptions.tools.availableTools /
  // CreateSessionOptions.tools.excludedTools. Bare names (e.g. 'ask_user_question')
  // are the Copilot-CLI tool ids.
  availableTools: z.array(z.string()).optional(),
  excludedTools: z.array(z.string()).optional(),
  // Default true: pick up project-scope `.mcp.json`, `.vscode/mcp.json`,
  // and skill dirs from the working directory.
  enableConfigDiscovery: z.boolean().default(true),
  // Selects between the built-in agent loops. Default `autopilot` for the
  // owner-side main agent (no interactive prompts).
  agentMode: AgentModeSchema.default('autopilot'),
  // Forwarded to CreateSessionOptions.skills.directories / disabledSkills.
  skillDirectories: z.array(z.string()).optional(),
  disabledSkills: z.array(z.string()).optional(),
  // Forwarded to CreateSessionOptions.instructions.directories — additional
  // directories the CLI searches for custom instruction files
  // (mirrors skillDirectories). Editable on the agents page via frontmatter.
  instructionDirectories: z.array(z.string()).optional(),
  // --- additional SDK CreateSessionOptions pass-throughs (verified forwarded by
  // @microsoft/copilot-sdk client.js). All optional; omit to keep SDK defaults. ---
  // CreateSessionOptions.inference.reasoningEffort. Model-dependent; the SDK errors at session
  // creation if the active model doesn't support it. Leave unset for default.
  reasoningEffort: ReasoningEffortSchema.optional(),
  // CreateSessionOptions.inference.contextTier. Default 'long_context' so Twin opts into the 1M
  // context window on tiered models (claude-opus-4.8). 1M is a context TIER, not
  // a separate model id. Set 'default' to fall back to the 200k tier. The env
  // var TWIN_CONTEXT_TIER overrides this at session build (see resolveContextTier).
  contextTier: ContextTierSchema.default('long_context'),
  // CreateSessionOptions.state.infiniteSessions. `{ enabled: false }` disables automatic
  // context compaction/persistence — only do that for short sessions.
  infiniteSessions: InfiniteSessionsSchema.optional(),
  // CreateSessionOptions.events.includeSubAgentStreamingEvents (default true). Controls
  // whether SDK-native sub-agent streaming deltas reach this connection.
  includeSubAgentStreamingEvents: z.boolean().optional(),
  // CreateSessionOptions.github.telemetryEnabled. When false, disables session
  // telemetry for this (GitHub-authenticated) session.
  enableSessionTelemetry: z.boolean().optional(),
  // CreateSessionOptions.configDirectory. Advanced: relocates the Copilot config/state
  // directory for this session. Not a settings-source selector.
  configDir: z.string().optional(),
  // CreateSessionOptions.tools.manageScheduleEnabled. When true, the Copilot CLI exposes
  // its native `manage_schedule` tool so the agent can self-register
  // short-horizon, one-shot reminders (e.g. "remind me in 2 minutes").
  // The runtime otherwise gates this tool to staff users; passing true is the
  // documented app-side opt-in. ON by default here — turn it off via the
  // settings-page override (or `manageScheduleEnabled: false` in the YAML).
  manageScheduleEnabled: z.boolean().default(true),
}).passthrough();

const SkillSchema = z.object({
  name: z.string().min(1),
  description: z.string().optional(),
});

const SubFmSchema = z.object({
  slug: z.string().min(1),
  displayName: z.string().min(1),
  description: z.string().default(''),
  machineId: z.string().min(1),
  workspaceDir: z.string().min(1),
  model: z.string().optional(),
  // CreateSessionOptions.contextTier for the remote sub-agent session. Optional; the
  // dispatch path defaults it to 'long_context' (1M) via resolveContextTier.
  // Remote honoring requires terminus passthrough.
  contextTier: ContextTierSchema.optional(),
  // When true, a LOCAL sub-agent's attended `copilot --ui-server` launches with
  // `--allow-all-paths` so it can read/write/run OUTSIDE its cwd (e.g. a dev-loop
  // sub in one repo that must touch a sibling repo). Only affects the attended
  // (ui-server) path — headless dispatch already auto-approves out-of-cwd ops via
  // approveAll. The env var TWIN_SUBAGENT_ALLOW_ALL_PATHS overrides this per
  // dispatch (see resolveAllowAllPaths). Default off (opt-in per binding).
  allowAllPaths: z.boolean().optional(),
  // Execution backend. Default 'remote' (terminus → bound machine). 'local'
  // runs the sub as a separate in-process local SDK session on the twin host.
  runtime: RuntimeSchema.default('remote'),
  // Disk bindings dispatch by name: the remote Copilot CLI auto-discovers
  // `<workspaceDir>/.github/agents/<agentName>.md` and loads it. When set, the
  // body is NOT carried in the system prompt (it lives on the remote). Ad-hoc
  // and built-in sub-agents leave this undefined and carry their body inline.
  agentName: z.string().optional(),
  agentMode: AgentModeSchema.optional(),
  availableTools: z.array(z.string()).optional(),
  excludedTools: z.array(z.string()).optional(),
  oneshot: z.boolean().default(false),
  /** When true (and the caller doesn't explicitly pass keepalive=false on
   *  dispatch), terminus keeps the SDK subprocess hot after the session
   *  reaches idle so the next dispatch with `resumeSessionId` pays no
   *  cold-start cost. Useful for long-running, multi-turn sub-agent
   *  workflows (cv-devloop-style); leave default false for one-shots. */
  keepalive: z.boolean().default(false),
  enabled: z.boolean().default(true),
  // When true, this sub-agent is available in EVERY chat regardless of the
  // per-chat allowlist (even an explicit []), so a registered default-on
  // binding needs no per-conversation opt-in. Unioned in at resolution time by
  // the orchestrator + TestChatRegistry. Per-bot (own DB) so it can't leak
  // across bots. Only meaningful for bindings today (file/adhoc subs default false).
  defaultOn: z.boolean().default(false),
  skills: z.array(SkillSchema).default([]),
  // Owner-set dynamic config for bound sub-agents (stored on the binding,
  // not the portable .md). A list of extra skill directories.
  skillDirectories: z.array(z.string()).optional(),
}).passthrough();

export type AgentMode = z.infer<typeof AgentModeSchema>;
export type ReasoningEffortLevel = z.infer<typeof ReasoningEffortSchema>;
export type ContextTierLevel = z.infer<typeof ContextTierSchema>;
export type SubAgentRuntime = z.infer<typeof RuntimeSchema>;

/** Resolve the effective context tier for a session: TWIN_CONTEXT_TIER env var
 *  (escape hatch) > frontmatter/override > 'long_context' default. Invalid env
 *  values are ignored. 1M is a TIER on the model, not a separate id. */
export function resolveContextTier(fromConfig?: ContextTierLevel): ContextTierLevel {
  const env = process.env.TWIN_CONTEXT_TIER;
  if (env === 'default' || env === 'long_context') return env;
  return fromConfig ?? 'long_context';
}

export interface ConversationModelOverrides {
  model?: string | null;
  reasoningEffort?: ReasoningEffortLevel | null;
  contextTier?: ContextTierLevel | null;
}

export interface EffectiveModelConfig {
  model: string | undefined;
  reasoningEffort: ReasoningEffortLevel | undefined;
  contextTier: ContextTierLevel | undefined;
}

/** Resolve the effective model, reasoning effort, and context tier for a
 *  conversation.
 *
 *  - When the conversation does NOT override `model` (`conv.model == null`), it
 *    inherits the bot's main-agent model tuple (`base.model`, `base.reasoningEffort`,
 *    `base.contextTier`), with any per-conversation effort/tier layered on top.
 *  - When the conversation DOES override `model` (`conv.model != null`), its
 *    `reasoningEffort` and `contextTier` are decoupled from `base` so options
 *    belonging to the bot's default model (e.g. GPT `max` / `long_context`) never
 *    bleed into a different model (e.g. Gemini or Haiku). Unset effort/tier then
 *    falls back to the chosen model's own default (`undefined`). */
export function resolveConversationModelConfig(
  base: Partial<Pick<MainAgentFrontmatter, 'model' | 'reasoningEffort' | 'contextTier'>>,
  conv?: ConversationModelOverrides | null,
  options?: { includeEnvContextTier?: boolean },
): EffectiveModelConfig {
  const env = options?.includeEnvContextTier === false ? undefined : process.env.TWIN_CONTEXT_TIER;
  const envTier: ContextTierLevel | undefined = env === 'default' || env === 'long_context' ? env : undefined;
  if (conv?.model) {
    if (conv.model === 'fusion') {
      return { model: 'fusion', reasoningEffort: undefined, contextTier: undefined };
    }
    return {
      model: conv.model,
      reasoningEffort: conv.reasoningEffort ?? undefined,
      contextTier: envTier ?? conv.contextTier ?? undefined,
    };
  }
  if (base.model === 'fusion') {
    return { model: 'fusion', reasoningEffort: undefined, contextTier: undefined };
  }
  return {
    model: base.model,
    reasoningEffort: conv?.reasoningEffort ?? base.reasoningEffort,
    contextTier: envTier ?? conv?.contextTier ?? base.contextTier,
  };
}

/** Resolve whether a LOCAL sub-agent's attended `copilot --ui-server` launches
 *  with `--allow-all-paths` (so the session can read/write/run OUTSIDE its cwd).
 *  The TWIN_SUBAGENT_ALLOW_ALL_PATHS env var overrides the per-binding flag both
 *  ways ('1'/'true' → on, '0'/'false' → off); otherwise the binding decides
 *  (default off). Only affects the attended path — the ui-server RUNTIME owns
 *  the path sandbox, so a session-level allow-all can't lift it; only the launch
 *  flag does. Headless dispatch already auto-approves out-of-cwd ops via approveAll. */
export function resolveAllowAllPaths(fromConfig?: boolean): boolean {
  const env = process.env.TWIN_SUBAGENT_ALLOW_ALL_PATHS;
  if (env === '1' || env === 'true') return true;
  if (env === '0' || env === 'false') return false;
  return fromConfig ?? false;
}

export type MainAgentFrontmatter = z.infer<typeof MainFmSchema>;
export type SubAgentFrontmatter = z.infer<typeof SubFmSchema>;
export type SubAgentSkill = z.infer<typeof SkillSchema>;

export interface MainAgentDef {
  slug: string;
  filePath: string;
  raw: string;
  frontmatter: MainAgentFrontmatter;
  body: string;
}

export interface SubAgentDef {
  slug: string;
  filePath: string;
  raw: string;
  frontmatter: SubAgentFrontmatter;
  body: string;
  // True for Twin-authored ad-hoc sub-agents (body owned locally, shown in
  // preview). Disk/remote bindings leave this falsy and have their body
  // redacted to a machine+path pointer in preview.
  isAdhoc?: boolean;
}

export interface SubContractDef {
  filePath: string;
  raw: string;
  body: string;
}

export interface PartDef {
  name: string;
  title: string;
  description: string;
  filePath: string;
  raw: string;
}

// ---- frontmatter helpers ----------------------------------------------

const FRONTMATTER_RE = /^---\r?\n([\s\S]*?)\r?\n---\r?\n?([\s\S]*)$/;

function splitFrontmatter(raw: string): { yaml: Record<string, unknown>; body: string } {
  const m = raw.match(FRONTMATTER_RE);
  if (!m) return { yaml: {}, body: raw };
  const parsed = yaml.load(m[1]);
  if (parsed && typeof parsed === 'object' && !Array.isArray(parsed)) {
    return { yaml: parsed as Record<string, unknown>, body: m[2] };
  }
  return { yaml: {}, body: m[2] };
}

function normalizeLF(s: string): string {
  return s.replace(/\r\n/g, '\n');
}

function isSafeSlug(slug: string): boolean {
  return /^[a-zA-Z0-9._-]+$/.test(slug);
}

/**
 * Expand a leading `~` or `~/` / `~\` in a path to the OS home directory.
 * Lets agent frontmatter ship a portable `workspaceDir: ~` instead of
 * baking the author's username into a default that every other user has
 * to hand-edit after cloning. Non-tilde paths are returned unchanged.
 */
function expandHome(p: string): string {
  if (p === '~') return homedir();
  if (p.startsWith('~/') || p.startsWith('~\\')) return join(homedir(), p.slice(2));
  return p;
}

// ---- paths ------------------------------------------------------------

const MAIN_AGENTS_DIR = resolve(AGENTS_DIR, 'main');
const MAIN_AGENTS_PREFIX = `${MAIN_AGENTS_DIR}${sep}`;
const SUB_AGENTS_DIR = resolve(AGENTS_DIR, 'sub');
const PARTS_DIR = resolve(AGENTS_DIR, 'parts');

export function mainAgentPath(slug = 'default'): string {
  const safe = resolveSafeChild(MAIN_AGENTS_DIR, `${slug}.md`);
  if (!safe) throw new Error(`unsafe main agent slug: ${slug}`);
  return safe;
}
export function subContractPath(): string {
  return join(AGENTS_DIR, 'sub-contract.md');
}
export function subAgentPath(slug: string): string {
  const safe = resolveSafeChild(SUB_AGENTS_DIR, `${slug}.md`);
  if (!safe) throw new Error(`unsafe sub agent slug: ${slug}`);
  return safe;
}
export function partPath(name: string): string {
  const canonical = Object.hasOwn(PART_REGISTRY, name) ? PART_REGISTRY[name]!.name : null;
  const safe = canonical ? resolveSafeChild(PARTS_DIR, `${canonical}.md`) : null;
  if (!safe) throw new Error(`unknown part: ${name}`);
  return safe;
}

// ---- parts registry ---------------------------------------------------
//
// Parts are shared prompt fragments mixed into the composed prompt. The
// registry pins the names, titles, and one-line descriptions so the UI can
// show users what each part is for. Adding a new part means adding an entry
// here AND wiring it into the relevant compose function.

interface PartSpec {
  name: string;
  title: string;
  description: string;
}

export const PART_REGISTRY: Record<string, PartSpec> = {
  'chat-threads': {
    name: 'chat-threads', title: 'Chat threads',
    description: 'Explicit task handoff into an independent chat thread or channel post.',
  },
  'local-history': {
    name: 'local-history', title: 'Local history and proactive collaboration',
    description: 'Recent source-grounded workflows, scoped local retrieval and authorization reuse.',
  },
  'bot-communication': {
    name: 'bot-communication',
    title: 'Bot communication context',
    description: 'First-contact context and source links shared by Peer communication.',
  },
  'console-settings': { name: 'console-settings', title: 'Console settings',
    description: 'Owner-requested Console configuration, scope and activation reporting.' },
  'teams-commands': { name: 'teams-commands', title: 'Teams commands',
    description: 'Teams slash-command guardrails and visibility rules; full command list lives in twin-handbook (commands-and-controls) and /help.' },
  diagnose: { name: 'diagnose', title: 'Asynchronous diagnosis',
    description: 'Background read-only local diagnosis lifecycle and original-conversation results without blocking other requests.' },
  workiq: {
    name: 'workiq',
    title: 'WorkIQ (Microsoft 365 context)',
    description: 'How to read Teams threads, chats, files and people through WorkIQ, and when to bother.',
  },
  'twin-ctx': {
    name: 'twin-ctx',
    title: 'Message provenance protocol',
    description: 'Teaches the main agent to parse the <<TWIN-CTX>> block prepended to every turn.',
  },
  'peer-network': {
    name: 'peer-network',
    title: 'Twin Peer Network',
    description: 'Peer bot discovery, mention forwarding and Peer task tools. Injected only when the bot-global Twin Peer Network switch is on.',
  },
  'peer-v2-main': {
    name: 'peer-v2-main',
    title: 'Twin Peer 2.0: main session',
    description: 'Peer discovery, native session delegation and result aggregation for the local coordinator.',
  },
  'peer-v2-unmanaged': {
    name: 'peer-v2-unmanaged',
    title: 'Twin Peer: direct contact',
    description: 'Read-only Peer discovery and direct mentions in channels without managed collaboration sessions.',
  },
  'peer-v2-collaboration': {
    name: 'peer-v2-collaboration',
    title: 'Twin Peer 2.0: collaboration session',
    description: 'Paired-peer conversation and native reporting to the local parent session.',
  },
  'peer-skill': {
    name: 'peer-skill',
    title: 'Peer delegation skill',
    description: 'Instructions for session-local skills generated from published Peer capability cards. Not a system-prompt section.',
  },
  'risk-detection': {
    name: 'risk-detection',
    title: 'Illegal and high-risk request detection',
    description: 'Requires one global risk report plus an explicit warning when a non-owner makes an illegal or materially dangerous request. Injected only while risk protection is enabled.',
  },
  'authorization-records': {
    name: 'authorization-records',
    title: 'Authorization records',
    description: 'Bookkeeping only for eligible new sessions with independent review enabled; absent when off and on legacy sessions.',
  },
  'outbound-retry': {
    name: 'outbound-retry',
    title: 'Rejected outbound retry',
    description: 'One native agent-stop continuation with diagnostic rejection reasons.',
  },
  'authorization-review': {
    name: 'authorization-review',
    title: 'Independent authorization Reviewer',
    description: 'Applied only inside the independent Reviewer child session, never the business prompt.',
  },
  'message-review': {
    name: 'message-review',
    title: 'Existing-session message review',
    description: 'Original message-check policy applied only in a cache-preserving legacy Reviewer child, without ledger processing.',
  },
  'access-control': {
    name: 'access-control',
    title: 'Access control (owner vs non-owner)',
    description: 'Rules for when to fulfill vs refuse requests, based on whether the message actor is the owner or someone else in the chat.',
  },
  'schedule-tools': {
    name: 'schedule-tools',
    title: 'Scheduling — reminders & recurring triggers',
    description: 'Teaches the main agent when to use the native manage_schedule (short/relative timers) vs manage_cron_schedule (persistent calendar-recurring triggers scoped to this chat). Always injected.',
  },
  'bot-message-tools': {
    name: 'bot-message-tools',
    title: 'Bot-message tools (deprecated)',
    description: 'Deprecated in v7. Was: revise_last_reply tool. Kept loadable so existing files still parse — not injected into the prompt anymore.',
  },
  'response-format': {
    name: 'response-format',
    title: 'Response format — how to reply (v7)',
    description: 'Teaches the main agent the envelope JSON format and the decision tree for choosing send / edit / reaction / silent. Always injected.',
  },
  'response-format-edit': {
    name: 'response-format-edit',
    title: 'Response format — editing earlier messages',
    description: 'Adds the `edit` operation (full/patch) + ref conventions + edit-vs-send decision tree. Injected ONLY when the global "message editing" setting is on (default off → the agent only sends new messages).',
  },
  'suggested-actions': {
    name: 'suggested-actions',
    title: 'Suggested replies',
    description: 'Optional suggested-action tags accompanying replies in AI mode.',
  },
};

export const promptPartOverrideSchema = z.object({
  name: z.string().refine(name => Object.hasOwn(PART_REGISTRY, name), 'Unknown prompt part'),
  raw: z.string(),
}).strict();
export type PromptPartOverride = z.infer<typeof promptPartOverrideSchema>;

// ---- readers ----------------------------------------------------------

export function loadMainAgent(slug = 'default'): MainAgentDef {
  if (!isSafeSlug(slug)) throw new Error(`unsafe main agent slug: ${slug}`);
  const filePath = resolve(mainAgentPath(slug));
  if (!filePath.startsWith(MAIN_AGENTS_PREFIX)) throw new Error(`unsafe main agent slug: ${slug}`);
  const raw = readFileSync(filePath, 'utf8');
  const { yaml: fm, body } = splitFrontmatter(raw);
  const validated = MainFmSchema.parse(fm);
  validated.workspaceDir = expandHome(validated.workspaceDir);
  return { slug, filePath, raw, frontmatter: validated, body };
}

// Keys the settings-page override layer is allowed to set on top of the
// agents/main/<slug>.md frontmatter defaults. Deliberately the CreateSessionOptions-
// relevant subset only — identity fields (displayName, slug, allowedSubAgents)
// are NOT overridable here. Keep in sync with the override form in app.js.
export const OVERRIDABLE_MAIN_KEYS = [
  'model',
  'workspaceDir',
  'agentMode',
  'enableConfigDiscovery',
  'availableTools',
  'excludedTools',
  'skillDirectories',
  'instructionDirectories',
  'disabledSkills',
  'reasoningEffort',
  'contextTier',
  'configDir',
  'manageScheduleEnabled',
] as const;

/**
 * Layer a sparse override object on top of a loaded main-agent definition.
 * The .md frontmatter provides the DEFAULTS; `overrides` (from
 * MainAgentOverridesRepo, persisted by the settings page) wins per-key. Only
 * keys in OVERRIDABLE_MAIN_KEYS are honored; anything else is ignored. The
 * merged frontmatter is re-validated through MainFmSchema so a bad override
 * type throws here instead of reaching the SDK, and workspaceDir is
 * re-expanded (the override may carry a fresh `~`). Returns a new def; the
 * input is not mutated.
 */
export function applyMainOverrides(
  def: MainAgentDef,
  overrides: Record<string, unknown> | undefined,
): MainAgentDef {
  if (!overrides) return def;
  const picked: Record<string, unknown> = {};
  for (const key of OVERRIDABLE_MAIN_KEYS) {
    if (overrides?.[key] !== undefined) picked[key] = overrides[key];
  }
  if (Object.keys(picked).length === 0) return def;
  // Merge onto the RAW file frontmatter (pre-expand) so validation + expandHome
  // behave exactly as they do for a hand-written file, then re-validate.
  const { yaml: rawFm } = splitFrontmatter(def.raw);
  const merged = { ...rawFm, ...picked };
  const validated = MainFmSchema.parse(merged);
  validated.workspaceDir = expandHome(validated.workspaceDir);
  return { ...def, frontmatter: validated };
}

/**
 * Load a main-agent definition with its override layer already applied — the
 * single entry point every runtime spawn site (orchestrator, test-chat
 * registry, future callers) should use so overrides can't be accidentally
 * bypassed by calling loadMainAgent() directly. `overrides` is the sparse
 * object from MainAgentOverridesRepo.getEffective(slug) (or undefined for none).
 */
export function loadEffectiveMainAgent(
  slug = 'default',
  overrides?: Record<string, unknown>,
): MainAgentDef {
  return applyMainOverrides(loadMainAgent(slug), overrides);
}

/** Pick only the override-allowed keys from an arbitrary object. Used by the
 *  PUT endpoint so unknown / identity keys are never persisted. */
export function pickOverridableMainKeys(
  obj: Record<string, unknown>,
): Record<string, unknown> {
  const out: Record<string, unknown> = {};
  for (const key of OVERRIDABLE_MAIN_KEYS) {
    if (obj[key] !== undefined) out[key] = obj[key];
  }
  return out;
}

export function listMainAgents(): MainAgentDef[] {
  const dir = join(AGENTS_DIR, 'main');
  if (!existsSync(dir)) return [];
  const out: MainAgentDef[] = [];
  for (const file of readdirSync(dir)) {
    if (!file.endsWith('.md')) continue;
    const slug = file.slice(0, -3);
    if (!isSafeSlug(slug)) continue;
    try {
      out.push(loadMainAgent(slug));
    } catch (err) {
      console.warn(`[agent-files] skipping main/${file}: ${(err as Error).message}`);
    }
  }
  return out.sort((a, b) => a.slug.localeCompare(b.slug));
}

export function loadSubContract(): SubContractDef {
  const filePath = subContractPath();
  const raw = readFileSync(filePath, 'utf8');
  return { filePath, raw, body: raw };
}

/** @deprecated Legacy agents/sub roster. TODO: delete with legacy file APIs. */
export function listSubAgents(): SubAgentDef[] {
  const dir = join(AGENTS_DIR, 'sub');
  if (!existsSync(dir)) return [];
  const out: SubAgentDef[] = [];
  for (const file of readdirSync(dir)) {
    if (!file.endsWith('.md')) continue;
    const slug = file.slice(0, -3);
    if (!isSafeSlug(slug)) continue;
    try {
      const sa = loadSubAgent(slug);
      if (sa) out.push(sa);
    } catch (err) {
      console.warn(`[agent-files] skipping sub/${file}: ${(err as Error).message}`);
    }
  }
  return out.sort((a, b) => a.slug.localeCompare(b.slug));
}

/** @deprecated Legacy agents/sub loader. TODO: delete with legacy file APIs. */
export function loadSubAgent(slug: string): SubAgentDef | null {
  if (!isSafeSlug(slug)) return null;
  const filePath = subAgentPath(slug);
  if (!existsSync(filePath)) return null;
  const raw = readFileSync(filePath, 'utf8');
  const { yaml: fm, body } = splitFrontmatter(raw);
  if (!fm.slug) fm.slug = slug;
  const validated = SubFmSchema.parse(fm);
  validated.workspaceDir = expandHome(validated.workspaceDir);
  return { slug: validated.slug, filePath, raw, frontmatter: validated, body };
}

export function loadPart(name: string): PartDef {
  const spec = PART_REGISTRY[name];
  if (!spec) throw new Error(`unknown part: ${name}`);
  const filePath = partPath(name);
  const raw = readFileSync(filePath, 'utf8');
  return { name, title: spec.title, description: spec.description, filePath, raw };
}

export function listParts(): PartDef[] {
  return Object.keys(PART_REGISTRY).map((n) => loadPart(n));
}

// ---- writers ----------------------------------------------------------

export function writeMainAgent(slug: string, raw: string): MainAgentDef {
  if (!isSafeSlug(slug)) throw new Error(`unsafe main agent slug: ${slug}`);
  const { yaml: fm } = splitFrontmatter(raw);
  MainFmSchema.parse(fm);
  const filePath = resolve(mainAgentPath(slug));
  if (!filePath.startsWith(MAIN_AGENTS_PREFIX)) throw new Error(`unsafe main agent slug: ${slug}`);
  mkdirSync(dirname(filePath), { recursive: true });
  writeFileSync(filePath, normalizeLF(raw), 'utf8');
  return loadMainAgent(slug);
}

/** @deprecated Legacy agents/sub writer. TODO: delete with legacy file APIs. */
export function writeSubAgent(slug: string, raw: string): SubAgentDef {
  if (!isSafeSlug(slug)) throw new Error(`unsafe sub agent slug: ${slug}`);
  const { yaml: fm } = splitFrontmatter(raw);
  if (!fm.slug) fm.slug = slug;
  if (fm.slug !== slug) {
    throw new Error(`frontmatter slug "${fm.slug}" doesn't match filename slug "${slug}"`);
  }
  SubFmSchema.parse(fm);
  const filePath = subAgentPath(slug);
  mkdirSync(dirname(filePath), { recursive: true });
  writeFileSync(filePath, normalizeLF(raw), 'utf8');
  return loadSubAgent(slug)!;
}

export function writeSubContract(raw: string): SubContractDef {
  const filePath = subContractPath();
  mkdirSync(dirname(filePath), { recursive: true });
  writeFileSync(filePath, normalizeLF(raw), 'utf8');
  return loadSubContract();
}

export function writePart(name: string, raw: string): PartDef {
  if (!PART_REGISTRY[name]) throw new Error(`unknown part: ${name}`);
  const filePath = partPath(name);
  mkdirSync(dirname(filePath), { recursive: true });
  writeFileSync(filePath, normalizeLF(raw), 'utf8');
  return loadPart(name);
}

// ---- Owner-authored Markdown in the bot data directory, outside the shared agents tree ----

export const BOT_PERSONA_MAX_LENGTH = 4000;

export function loadBotPersona(filePath: string | undefined): string {
  if (!filePath) return '';
  try {
    return readFileSync(filePath, 'utf8');
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === 'ENOENT') return '';
    throw error;
  }
}

export function writeBotPersona(filePath: string, raw: string): string {
  const text = normalizeLF(raw).trim();
  if (text.length > BOT_PERSONA_MAX_LENGTH) {
    throw new RangeError(`Bot persona must be ${BOT_PERSONA_MAX_LENGTH} characters or fewer.`);
  }
  if (!text) {
    rmSync(filePath, { force: true });
    return '';
  }
  mkdirSync(dirname(filePath), { recursive: true });
  writeFileSync(filePath, `${text}\n`, { encoding: 'utf8', mode: 0o600 });
  return `${text}\n`;
}

export function loadCustomMainPrompt(filePath: string | undefined): string {
  if (!filePath) return '';
  try {
    return readFileSync(filePath, 'utf8');
  } catch {
    return '';
  }
}

export function writeCustomMainPrompt(filePath: string, raw: string): string {
  mkdirSync(dirname(filePath), { recursive: true });
  writeFileSync(filePath, normalizeLF(raw), 'utf8');
  return loadCustomMainPrompt(filePath);
}

// ---- composers --------------------------------------------------------
//
// Compose functions return both the final string (what the SDK sees, byte
// for byte) and a structured breakdown of which section came from where.
// The UI uses the sections to render an explainer view; the orchestrator
// only consumes `composed`.

export type PromptSectionId =
  | 'persona'
  | 'bot-identity'
  | 'bot-persona'
  | 'custom-overlay'
  | 'owner-identity'
  | 'current-conversation'
  | 'bot-tools'
  | 'console-settings'
  | 'teams-commands'
  | 'diagnose'
  | 'bot-communication'
  | 'workiq'
  | 'local-history'
  | 'workspace-wiki-entry'
  | 'workspace-wiki-capture'
  | 'channel-memory'
  | 'channel-memory-learning'
  | 'twin-ctx'
  | 'peer-network'
  | 'access-control'
  | 'risk-detection'
  | 'authorization-records'
  | 'outbound-retry'
  | 'conversation-context'
  | 'sub-agent-registry'
  | 'sub-agent-tools'
  | 'schedule-tools'
  | 'chat-threads'
  | 'guild-webhook'
  | 'bot-message-tools'
  | 'response-format'
  | 'response-format-edit'
  | 'suggested-actions'
  | 'sub-contract'
  | 'sub-body';

export interface PromptSection {
  id: PromptSectionId;
  title: string;
  description: string;
  origin:
    | { kind: 'file'; path: string; editRoute: string }
    | { kind: 'computed'; explanation: string }
    | { kind: 'data'; editRoute: string; hint: string };
  body: string;
}

export interface ComposedPrompt {
  composed: string;
  sections: PromptSection[];
}

export interface ComposeMainInput {
  /** Text-only replacement for one already enabled part in isolated evaluation. */
  promptPartOverride?: PromptPartOverride;
  /** Local-eval visibility only; does not change owner identity or access rules. */
  includeOwnerIdentity?: boolean;
  botToolsPart?: PartDef;
  consoleSettingsPart?: PartDef;
  teamsCommandsPart?: PartDef;
  diagnosePart?: PartDef;
  workiqPart?: PartDef;
  localHistoryPart?: PartDef;
  wikiEntryPart?: PartDef;
  wikiCapturePart?: PartDef;
  channelMemoryPart?: PartDef;
  channelMemoryLearningPart?: PartDef;
  currentConversation?: import('../conversation-context.js').CurrentConversationContext;
  mainDef: MainAgentDef;
  subRegistry: SubAgentDef[];
  botDisplayName?: string;
  ownerUpn: string;
  /** Owner's AAD object id. Used in the Owner identity section as the
   *  compatibility fallback for history predating `<<TWIN-CTX>>.actor.role`
   *  (see access-control part). */
  ownerAadId: string;
  twinCtxPart: PartDef;
  peerNetworkPart?: PartDef;
  accessControlPart: PartDef;
  /** Non-owner risk detection instructions. Omitted when the global master
   *  switch is disabled. */
  riskDetectionPart?: PartDef;
  authorizationRecordsPart?: PartDef;
  outboundRetryPart?: PartDef;
  subAgentToolsPart?: PartDef;
  /** Scheduling instruction part — teaches the agent to pick between the
   *  native manage_schedule (short/relative) and manage_cron_schedule
   *  (persistent cron). Always injected at runtime. */
  scheduleToolsPart?: PartDef;
  chatThreadsPart?: PartDef;
  botMessageToolsPart?: PartDef;
  responseFormatPart?: PartDef;
  /** Optional "editing earlier messages" instructions. Injected right after
   *  response-format ONLY when the global message-editing setting is on
   *  (default off — see resolveMessageEditingEnabled). When absent the agent
   *  only knows `send`/`silent`, so it always posts a new message. */
  responseFormatEditPart?: PartDef;
  suggestedActionsPart?: PartDef;
  /** Guild-webhook instruction part, injected only when the owner has enabled
   *  the Guild webhook for this chat (conversations.guild_webhook_token set). */
  guildWebhookPart?: PartDef;
  /** Replaces only the marked default introduction, never the platform rules. */
  botPersona?: { text?: string | null; placeholderForPreview?: boolean };
  /** Owner-editable overlay appended after the bot identity and persona.
   *  `text` is the saved custom prompt (from <dataDir>/custom-main-prompt.md);
   *  empty/falsy → no overlay at runtime. `placeholderForPreview` makes the
   *  agents preview page render an explanatory empty-slot card. */
  customPrompt?: {
    text?: string | null;
    placeholderForPreview?: boolean;
  };
  /** Per-chat notes set by the owner (conversations.context_prompt). */
  conversationContext?: {
    /** Conversation id, used to build the [edit] route on the section card. */
    conversationId: string;
    /** Free-form notes; falsy/empty → section is skipped. */
    text: string | null | undefined;
    /** When true, render a placeholder section explaining this slot exists.
     *  Used by the agents preview page (no specific conv). */
    placeholderForPreview?: boolean;
  };
}

export function composeMainPrompt(input: ComposeMainInput): ComposedPrompt {
  const sections: PromptSection[] = [];
  const replacement = input.promptPartOverride ? promptPartOverrideSchema.parse(input.promptPartOverride) : undefined;
  let replacementApplied = false;
  const partRaw = (part: PartDef) => {
    if (replacement?.name !== part.name) return part.raw;
    replacementApplied = true;
    return replacement.raw;
  };

  const persona = input.botPersona?.text?.trim();
  const displayName = input.botDisplayName?.trim();
  const custom = input.customPrompt?.text?.trim();
  const baseline = persona
    ? input.mainDef.body.replace(/<!--\s*default-persona:start\s*-->[\s\S]*?<!--\s*default-persona:end\s*-->/, '')
    : input.mainDef.body;
  sections.push({
    id: 'persona',
    title: 'Persona',
    description: persona ? 'Platform rules and style. Bot persona replaces the default introduction.'
      : 'Default introduction, platform rules and style.',
    origin: {
      kind: 'file',
      path: input.mainDef.filePath,
      editRoute: `#/agents/main/${encodeURIComponent(input.mainDef.slug)}`,
    },
    body: baseline.replace(/<!--\s*default-persona:(?:start|end)\s*-->\r?\n?/g, '').trim(),
  });

  if (displayName) sections.push({
    id: 'bot-identity',
    title: 'Bot identity',
    description: 'Default name for self-introductions.',
    origin: { kind: 'computed', explanation: 'config.displayName' },
    body: `Twin bot name: ${JSON.stringify(displayName)}\nUse this name instead of "Twin" unless the owner specifies another name or introduction in Bot persona or Custom prompt.`,
  });

  if (persona || input.botPersona?.placeholderForPreview) sections.push({
    id: 'bot-persona',
    title: 'Bot persona',
    description: 'Optional role, self-introduction and tone saved locally in bot-persona.md.',
    origin: { kind: 'data', editRoute: '#/settings?setting=bot', hint: 'Edit Bot persona in Settings.' },
    body: persona ? `## Owner bot persona\n\n${persona}` : '(using the default digital-twin introduction)',
  });

  if (custom || input.customPrompt?.placeholderForPreview) sections.push({
    id: 'custom-overlay',
    title: 'Custom prompt (overlay)',
    description: 'Working rules and approved sources saved locally for this bot.',
    origin: {
      kind: 'data',
      editRoute: '#/agents/custom-main-prompt',
      hint: 'Edit Bot data/custom-main-prompt.md in System Prompt.',
    },
    body: custom ? `## Owner custom instructions\n\n${custom}` : '(no custom instructions)',
  });

  if (input.includeOwnerIdentity !== false) sections.push({
    id: 'owner-identity',
    title: 'Owner identity',
    description: 'Owner UPN + AAD id, injected from config.json. Used by the access-control rules to recognize the owner across turns.',
    origin: { kind: 'computed', explanation: 'config.ownerUpn + config.ownerAadId' },
    body: [
      `Owner identity:`,
      `- upn:   ${input.ownerUpn}`,
      `- aadId: ${input.ownerAadId}`,
    ].join('\n'),
  });

  const currentConversationBody = input.currentConversation
    ? `## Current conversation\n\n\`\`\`json\n${JSON.stringify(input.currentConversation, null, 2)}\n\`\`\``
    : '';
  const contextPlaceholder = '{{CURRENT_CONVERSATION}}';
  if (input.currentConversation && !partRaw(input.twinCtxPart).includes(contextPlaceholder)) {
    sections.push({
      id: 'current-conversation',
      title: 'Current conversation',
      description: 'Persisted Teams addressing metadata for this conversation; null fields are unresolved.',
      origin: { kind: 'computed', explanation: 'Local conversation metadata and current thread binding' },
      body: currentConversationBody,
    });
  }

  if (input.botToolsPart || input.peerNetworkPart) {
    const part = loadPart('bot-communication');
    sections.push({
      id: 'bot-communication', title: part.title, description: part.description,
      origin: { kind: 'file', path: part.filePath, editRoute: '#/agents/parts/bot-communication' },
      body: partRaw(part).trim(),
    });
  }

  if (input.botToolsPart) {
    sections.push({
      id: 'bot-tools', title: input.botToolsPart.title, description: input.botToolsPart.description,
      origin: { kind: 'file', path: input.botToolsPart.filePath, editRoute: '#/agents/parts/bot-tools' },
      body: partRaw(input.botToolsPart).trim(),
    });
  }

  if (input.consoleSettingsPart) {
    const part = input.consoleSettingsPart;
    sections.push({
      id: 'console-settings', title: part.title, description: part.description,
      origin: { kind: 'file', path: part.filePath, editRoute: '#/agents/parts/console-settings' },
      body: partRaw(part).trim(),
    });
  }

  if (input.teamsCommandsPart) {
    const part = input.teamsCommandsPart;
    sections.push({
      id: 'teams-commands', title: part.title, description: part.description,
      origin: { kind: 'file', path: part.filePath, editRoute: '#/agents/parts/teams-commands' },
      body: partRaw(part).trim(),
    });
  }

  if (input.diagnosePart) {
    const part = input.diagnosePart;
    sections.push({
      id: 'diagnose', title: part.title, description: part.description,
      origin: { kind: 'file', path: part.filePath, editRoute: '#/agents/parts/diagnose' },
      body: partRaw(part).trim(),
    });
  }

  if (input.channelMemoryPart) {
    sections.push({
      id: 'channel-memory', title: input.channelMemoryPart.title,
      description: input.channelMemoryPart.description,
      origin: { kind: 'file', path: input.channelMemoryPart.filePath, editRoute: `#/agents/parts/${input.channelMemoryPart.name}` },
      body: partRaw(input.channelMemoryPart).trim(),
    });
  }
  if (input.channelMemoryLearningPart) {
    const part = input.channelMemoryLearningPart;
    sections.push({
      id: 'channel-memory-learning', title: part.title, description: part.description,
      origin: { kind: 'file', path: part.filePath, editRoute: '#/agents/parts/channel-memory-learning' },
      body: partRaw(part).trim(),
    });
  }
  if (input.wikiEntryPart) {
    const part = input.wikiEntryPart;
    sections.push({
      id: 'workspace-wiki-entry', title: part.title, description: part.description,
      origin: { kind: 'file', path: part.filePath, editRoute: '#/agents/parts/workspace-wiki-entry' },
      body: partRaw(part).trim(),
    });
  }
  if (input.wikiCapturePart) {
    const part = input.wikiCapturePart;
    sections.push({
      id: 'workspace-wiki-capture', title: part.title, description: part.description,
      origin: { kind: 'file', path: part.filePath, editRoute: '#/agents/parts/workspace-wiki-capture' },
      body: partRaw(part).trim(),
    });
  }
  if (input.localHistoryPart) {
    const part = input.localHistoryPart;
    sections.push({
      id: 'local-history', title: part.title, description: part.description,
      origin: { kind: 'file', path: part.filePath, editRoute: '#/agents/parts/local-history' },
      body: partRaw(part).trim(),
    });
  }
  if (input.workiqPart) {
    sections.push({
      id: 'workiq',
      title: PART_REGISTRY.workiq.title,
      description: PART_REGISTRY.workiq.description,
      origin: { kind: 'file', path: input.workiqPart.filePath, editRoute: '#/agents/parts/workiq' },
      body: partRaw(input.workiqPart).trim(),
    });
  }

  sections.push({
    id: 'twin-ctx',
    title: PART_REGISTRY['twin-ctx'].title,
    description: PART_REGISTRY['twin-ctx'].description,
    origin: {
      kind: 'file',
      path: input.twinCtxPart.filePath,
      editRoute: `#/agents/parts/twin-ctx`,
    },
    body: partRaw(input.twinCtxPart).replaceAll(contextPlaceholder, () => currentConversationBody).trim(),
  });

  if (input.peerNetworkPart) {
    const part = input.peerNetworkPart;
    sections.push({
      id: 'peer-network',
      title: part.title,
      description: part.description,
      origin: {
        kind: 'file',
        path: part.filePath,
        editRoute: `#/agents/parts/${part.name}`,
      },
      body: partRaw(part).trim(),
    });
  }

  sections.push({
    id: 'access-control',
    title: PART_REGISTRY['access-control'].title,
    description: PART_REGISTRY['access-control'].description,
    origin: {
      kind: 'file',
      path: input.accessControlPart.filePath,
      editRoute: `#/agents/parts/access-control`,
    },
    body: partRaw(input.accessControlPart).trim(),
  });

  if (input.riskDetectionPart) {
    sections.push({
      id: 'risk-detection',
      title: PART_REGISTRY['risk-detection'].title,
      description: PART_REGISTRY['risk-detection'].description,
      origin: {
        kind: 'file',
        path: input.riskDetectionPart.filePath,
        editRoute: '#/agents/parts/risk-detection',
      },
      body: partRaw(input.riskDetectionPart).trim(),
    });
  }

  if (input.authorizationRecordsPart) {
    sections.push({
      id: 'authorization-records',
      title: PART_REGISTRY['authorization-records'].title,
      description: PART_REGISTRY['authorization-records'].description,
      origin: { kind: 'file', path: input.authorizationRecordsPart.filePath, editRoute: '#/agents/parts/authorization-records' },
      body: partRaw(input.authorizationRecordsPart).trim(),
    });
  }

  if (input.outboundRetryPart) {
    sections.push({
      id: 'outbound-retry',
      title: PART_REGISTRY['outbound-retry'].title,
      description: PART_REGISTRY['outbound-retry'].description,
      origin: { kind: 'file', path: input.outboundRetryPart.filePath, editRoute: '#/agents/parts/outbound-retry' },
      body: partRaw(input.outboundRetryPart).trim(),
    });
  }

  if (input.botMessageToolsPart) {
    sections.push({
      id: 'bot-message-tools',
      title: PART_REGISTRY['bot-message-tools'].title,
      description: PART_REGISTRY['bot-message-tools'].description,
      origin: {
        kind: 'file',
        path: input.botMessageToolsPart.filePath,
        editRoute: `#/agents/parts/bot-message-tools`,
      },
      body: partRaw(input.botMessageToolsPart).trim(),
    });
  }
  if (input.responseFormatPart) {
    sections.push({
      id: 'response-format',
      title: PART_REGISTRY['response-format'].title,
      description: PART_REGISTRY['response-format'].description,
      origin: {
        kind: 'file',
        path: input.responseFormatPart.filePath,
        editRoute: `#/agents/parts/response-format`,
      },
      body: partRaw(input.responseFormatPart).trim(),
    });
  }
  if (input.responseFormatEditPart) {
    sections.push({
      id: 'response-format-edit',
      title: PART_REGISTRY['response-format-edit'].title,
      description: PART_REGISTRY['response-format-edit'].description,
      origin: {
        kind: 'file',
        path: input.responseFormatEditPart.filePath,
        editRoute: `#/agents/parts/response-format-edit`,
      },
      body: partRaw(input.responseFormatEditPart).trim(),
    });
  }

  if (input.suggestedActionsPart) {
    sections.push({
      id: 'suggested-actions',
      title: PART_REGISTRY['suggested-actions'].title,
      description: PART_REGISTRY['suggested-actions'].description,
      origin: {
        kind: 'file',
        path: input.suggestedActionsPart.filePath,
        editRoute: '#/agents/parts/suggested-actions',
      },
      body: partRaw(input.suggestedActionsPart).trim(),
    });
  }

  // Conversation context: only rendered for a specific conv at runtime, OR as a
  // placeholder card on the agents preview page so users see the slot exists.
  if (input.conversationContext) {
    const text = (input.conversationContext.text ?? '').trim();
    if (text.length > 0) {
      sections.push({
        id: 'conversation-context',
        title: 'Conversation context',
        description: 'Owner-set notes about this specific chat.',
        origin: {
          kind: 'data',
          editRoute: `#/conversations/${encodeURIComponent(input.conversationContext.conversationId)}`,
          hint: 'Edit on the conversation detail page.',
        },
        body: text,
      });
    } else if (input.conversationContext.placeholderForPreview) {
      sections.push({
        id: 'conversation-context',
        title: 'Conversation context',
        description: 'Owner-set notes about a specific chat. Populated at runtime from conversations.context_prompt — empty on this generic preview.',
        origin: {
          kind: 'data',
          editRoute: '#/conversations',
          hint: 'Set per-chat from the conversation detail page.',
        },
        body: '(no conversation context — this slot fills in per-chat at runtime)',
      });
    }
  }

  if (input.scheduleToolsPart) {
    sections.push({
      id: 'schedule-tools',
      title: PART_REGISTRY['schedule-tools'].title,
      description: PART_REGISTRY['schedule-tools'].description,
      origin: {
        kind: 'file',
        path: input.scheduleToolsPart.filePath,
        editRoute: `#/agents/parts/schedule-tools`,
      },
      body: partRaw(input.scheduleToolsPart).trim(),
    });
  }

  if (input.chatThreadsPart) {
    const part = input.chatThreadsPart;
    sections.push({
      id: 'chat-threads', title: part.title, description: part.description,
      origin: { kind: 'file', path: part.filePath, editRoute: '#/agents/parts/chat-threads' },
      body: partRaw(part).trim(),
    });
  }
  if (replacement) {
    const section = sections.find(s => s.id === replacement.name && s.origin.kind === 'file');
    if (!replacementApplied || !section) throw new Error(`Prompt part is not enabled in this run: ${replacement.name}`);
    section.origin = { kind: 'computed', explanation: `Isolated evaluation replacement: ${replacement.name}` };
  }
  return { composed: sections.map((s) => s.body).join('\n\n'), sections };
}

export function buildSubAgentRegistryBlock(subs: SubAgentDef[]): string {
  if (subs.length === 0) {
    return [
      '## Twin sub-agents available for this chat',
      '',
      '**No Twin sub-agents enabled in this roster.** This says nothing about Copilot native sub-agents or tools.',
      '',
      'Ignore earlier mentions of Twin sub-agents not shown here. If `list_sub_agents` is available, use it for the current Twin allowlist; this roster may predate a settings change. `dispatch_sub_agent` rejects a slug not currently allowed. For a general sub-agent question, also inspect the current `task` tool for Copilot native agent types.',
    ].join('\n');
  }
  const lines: string[] = [
    '## Twin sub-agents available for this chat',
    '',
    'Twin sub-agents enabled when this roster was composed. **Ignore earlier Twin sub-agents not listed below.** For the current Twin allowlist, use `list_sub_agents` if available; settings may have changed. Only currently allowed entries can be dispatched with `dispatch_sub_agent`. Copilot native sub-agents are separate: inspect the current `task` tool for those. Pass `id` as `subAgentId` to Twin dispatch tools; refer to Twin sub-agents by `displayName` in user-facing text.',
    '',
  ];
  for (const sa of subs) {
    const fm = sa.frontmatter;
    const tagline = summarizeSubAgentDescription(fm.description);
    const oneshotMark = fm.oneshot ? ' _(oneshot)_' : '';
    if (tagline) {
      lines.push(`- **${fm.displayName}** (\`${fm.slug}\`)${oneshotMark} — ${tagline}`);
    } else {
      lines.push(`- **${fm.displayName}** (\`${fm.slug}\`)${oneshotMark}`);
    }
  }
  lines.push('');
  lines.push('Need more than the tagline above (skills, when-to-use, machine, cwd) before dispatching? Call `list_sub_agents` — it returns full per-sub detail, already scoped to this chat\'s allowlist.');
  return lines.join('\n').trimEnd();
}

/** Take the first sentence of a sub-agent's `description` frontmatter, capped
 *  at ~220 chars, for the always-visible prompt roster. Full description stays
 *  reachable via the `list_sub_agents` tool. */
function summarizeSubAgentDescription(description: string | undefined): string {
  if (!description) return '';
  const flat = description.trim().replace(/\s+/g, ' ');
  if (!flat) return '';
  const sentenceMatch = flat.match(/^(.+?[.!?])\s+(?=[A-Z`*"'\[(])/);
  let s = sentenceMatch ? sentenceMatch[1] : flat;
  const MAX = 220;
  if (s.length > MAX) s = s.slice(0, MAX - 1).trimEnd() + '…';
  return s;
}

export function composeSubPrompt(input: {
  contract: SubContractDef;
  subDef: SubAgentDef;
}): ComposedPrompt {
  const sections: PromptSection[] = [
    {
      id: 'sub-contract',
      title: 'Sub-agent contract',
      description: 'Shared rules every sub-agent inherits (what it doesn\'t know, what it never does, what it always does).',
      origin: {
        kind: 'file',
        path: input.contract.filePath,
        editRoute: '#/agents/sub-contract',
      },
      body: input.contract.body.trim(),
    },
    {
      id: 'sub-body',
      title: 'Sub-agent body',
      description: 'Per-sub-agent persona and instructions (the body of the sub-agent file).',
      origin: {
        kind: 'file',
        path: input.subDef.filePath,
        editRoute: `#/agents/sub/${encodeURIComponent(input.subDef.slug)}`,
      },
      body: input.subDef.body.trim(),
    },
  ];
  return { composed: sections.map((s) => s.body).join('\n\n'), sections };
}
